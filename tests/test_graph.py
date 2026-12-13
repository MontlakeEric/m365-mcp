import logging

import httpx
import pytest
import respx

from m365_mcp.graph import GRAPH_BASE_URL, GraphClient, GraphError

TOKEN = "fake-token-value"
EVENTS = f"{GRAPH_BASE_URL}/me/events"


class FakeSleep:
    """Fake time: sleeping advances the clock, and so can a slow fake request."""

    def __init__(self) -> None:
        self.waits: list[float] = []
        self.now = 1000.0

    def __call__(self, seconds: float) -> None:
        self.waits.append(seconds)
        self.now += seconds

    def clock(self) -> float:
        return self.now

    def time_out(self, request: httpx.Request) -> httpx.Response:
        """A request that hangs for its whole read timeout, then fails."""
        self.now += request.extensions["timeout"]["read"]
        raise httpx.ReadTimeout("The read operation timed out", request=request)


@pytest.fixture
def sleep() -> FakeSleep:
    return FakeSleep()


@pytest.fixture
def client(sleep: FakeSleep) -> GraphClient:
    return GraphClient(lambda: TOKEN, sleep=sleep, clock=sleep.clock)


def graph_error(status: int, code: str, message: str, **headers: str) -> httpx.Response:
    body = {"error": {"code": code, "message": message, "innerError": {"request-id": "req-1"}}}
    return httpx.Response(status, json=body, headers=headers)


# -- requests ---------------------------------------------------------------


@respx.mock
def test_get_sends_token_and_prefers_immutable_ids(client: GraphClient) -> None:
    route = respx.get(EVENTS).respond(json={"id": "abc"})
    assert client.get("/me/events") == {"id": "abc"}
    headers = route.calls.last.request.headers
    assert headers["Authorization"] == f"Bearer {TOKEN}"
    assert headers["Prefer"] == 'IdType="ImmutableId"'
    assert headers["User-Agent"].startswith("m365-mcp/")


@respx.mock
def test_prefer_time_zone_added(sleep: FakeSleep) -> None:
    client = GraphClient(lambda: TOKEN, prefer_time_zone="Pacific Standard Time", sleep=sleep)
    route = respx.get(EVENTS).respond(json={})
    client.get("/me/events")
    assert route.calls.last.request.headers["Prefer"] == (
        'IdType="ImmutableId", outlook.timezone="Pacific Standard Time"'
    )


@respx.mock
def test_token_fetched_per_request(sleep: FakeSleep) -> None:
    tokens = iter(["first", "second"])
    client = GraphClient(lambda: next(tokens), sleep=sleep)
    route = respx.get(EVENTS).respond(json={})
    client.get("/me/events")
    client.get("/me/events")
    assert [c.request.headers["Authorization"] for c in route.calls] == [
        "Bearer first",
        "Bearer second",
    ]


@respx.mock
def test_get_passes_params(client: GraphClient) -> None:
    route = respx.get(EVENTS).respond(json={})
    client.get("/me/events", params={"$select": "subject"})
    assert route.calls.last.request.url.params["$select"] == "subject"


@respx.mock
def test_post_and_patch_send_json(client: GraphClient) -> None:
    post = respx.post(EVENTS).respond(201, json={"id": "new"})
    patch = respx.patch(f"{EVENTS}/new").respond(json={"id": "new", "subject": "B"})
    assert client.post("/me/events", {"subject": "A"}) == {"id": "new"}
    assert client.patch("/me/events/new", {"subject": "B"})["subject"] == "B"
    assert post.calls.last.request.content == b'{"subject":"A"}'
    assert patch.calls.last.request.method == "PATCH"


@respx.mock
def test_no_content_returns_empty_dict(client: GraphClient) -> None:
    respx.delete(f"{EVENTS}/x").respond(204)
    respx.patch(f"{EVENTS}/y").respond(204)
    client.delete("/me/events/x")
    assert client.patch("/me/events/y", {}) == {}


def test_path_must_be_absolute(client: GraphClient) -> None:
    with pytest.raises(ValueError, match="must start with '/'"):
        client.get("me/events")


# -- paging -----------------------------------------------------------------


def page(ids: list[str], next_link: str | None = None) -> dict:
    body: dict = {"value": [{"id": i} for i in ids]}
    if next_link:
        body["@odata.nextLink"] = next_link
    return body


@respx.mock
def test_get_all_follows_next_links(client: GraphClient) -> None:
    next_url = f"{EVENTS}?$skip=2"
    first = respx.get(EVENTS, params={"$top": "2"}).respond(json=page(["a", "b"], next_url))
    second = respx.get(EVENTS, params={"$skip": "2"}).respond(json=page(["c"]))
    result = client.get_all("/me/events", params={"$top": "2"})
    assert [e["id"] for e in result.items] == ["a", "b", "c"]
    assert result.truncated is False
    assert first.call_count == 1
    # The next link carries its own query; the original params aren't re-sent.
    assert "$top" not in second.calls.last.request.url.params


@respx.mock
def test_get_all_max_items(client: GraphClient) -> None:
    respx.get(EVENTS).respond(json=page(["a", "b", "c"], f"{EVENTS}?$skip=3"))
    result = client.get_all("/me/events", max_items=2)
    assert [e["id"] for e in result.items] == ["a", "b"]
    assert result.truncated is True


@respx.mock
def test_get_all_exactly_max_items_is_not_truncated(client: GraphClient) -> None:
    respx.get(EVENTS).respond(json=page(["a", "b"]))
    assert client.get_all("/me/events", max_items=2).truncated is False


@respx.mock
def test_get_all_max_pages(client: GraphClient) -> None:
    respx.get(EVENTS).respond(json=page(["a"], f"{EVENTS}?$skip=1"))
    result = client.get_all("/me/events", max_pages=3)
    assert len(result.items) == 3
    assert result.truncated is True


@respx.mock
def test_get_all_refuses_foreign_next_link(client: GraphClient) -> None:
    respx.get(EVENTS).respond(json=page(["a"], "https://evil.example/steal"))
    with pytest.raises(GraphError, match="unexpected nextLink"):
        client.get_all("/me/events")


# -- retries ----------------------------------------------------------------


@respx.mock
def test_429_honours_retry_after(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS)
    route.side_effect = [
        graph_error(429, "TooManyRequests", "slow down", **{"Retry-After": "7"}),
        httpx.Response(200, json={"ok": True}),
    ]
    assert client.get("/me/events") == {"ok": True}
    assert sleep.waits == [7.0]


@respx.mock
def test_503_without_retry_after_backs_off(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS)
    route.side_effect = [httpx.Response(503), httpx.Response(504), httpx.Response(200, json={})]
    client.get("/me/events")
    assert sleep.waits == [1.0, 2.0]


@respx.mock
def test_retry_after_http_date(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS)
    route.side_effect = [
        httpx.Response(429, headers={"Retry-After": "Wed, 21 Oct 2015 07:28:00 GMT"}),
        httpx.Response(200, json={}),
    ]
    client.get("/me/events")
    assert sleep.waits == [0.0]  # a date in the past means "now"


@respx.mock
def test_gives_up_after_max_attempts(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS).mock(
        return_value=graph_error(429, "TooManyRequests", "slow down", **{"Retry-After": "1"})
    )
    with pytest.raises(GraphError) as info:
        client.get("/me/events")
    assert info.value.status == 429
    assert route.call_count == 4
    assert sleep.waits == [1.0, 1.0, 1.0]
    assert "having trouble right now (gave up after 4 attempt(s) in 3s)" in str(info.value)
    assert "try again shortly" in str(info.value)


@respx.mock
def test_503s_then_a_timeout_then_success(client: GraphClient, sleep: FakeSleep) -> None:
    # What a calendarView call hit live (docs/graph-notes.md): a 4th attempt saves it.
    route = respx.get(EVENTS)
    route.side_effect = [
        httpx.Response(503),
        httpx.Response(503),
        httpx.ReadTimeout("The read operation timed out"),
        httpx.Response(200, json={"ok": True}),
    ]
    assert client.get("/me/events") == {"ok": True}
    assert sleep.waits == [1.0, 2.0, 4.0]


@respx.mock
def test_first_try_errors_are_not_called_retried(client: GraphClient) -> None:
    respx.get(EVENTS).mock(return_value=graph_error(404, "ErrorItemNotFound", "gone"))
    with pytest.raises(GraphError) as info:
        client.get("/me/events")
    assert "attempts" not in str(info.value)


@respx.mock
def test_long_retry_after_fails_fast(client: GraphClient, sleep: FakeSleep) -> None:
    respx.get(EVENTS).mock(
        return_value=graph_error(429, "TooManyRequests", "slow down", **{"Retry-After": "600"})
    )
    with pytest.raises(GraphError, match="429"):
        client.get("/me/events")
    assert sleep.waits == []


@respx.mock
def test_post_is_retried_on_throttling(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.post(EVENTS)
    route.side_effect = [httpx.Response(429), httpx.Response(201, json={"id": "e"})]
    assert client.post("/me/events", {}) == {"id": "e"}


@respx.mock
def test_get_retries_network_errors(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS)
    route.side_effect = [httpx.ConnectTimeout("timed out"), httpx.Response(200, json={})]
    client.get("/me/events")
    assert route.call_count == 2


@respx.mock
@pytest.mark.parametrize("method", ["GET", "PATCH", "DELETE"])
def test_idempotent_methods_retry_network_errors_until_attempts_run_out(
    client: GraphClient, sleep: FakeSleep, method: str
) -> None:
    route = respx.route(method=method, url=EVENTS).mock(
        side_effect=httpx.ReadTimeout("The read operation timed out")
    )
    with pytest.raises(GraphError) as info:
        if method == "PATCH":
            client.patch("/me/events", {})
        elif method == "DELETE":
            client.delete("/me/events")
        else:
            client.get("/me/events")
    assert route.call_count == 4
    assert sleep.waits == [1.0, 2.0, 4.0]
    text = str(info.value)
    assert "network error: ReadTimeout" in text
    assert "gave up after 4 attempt(s)" in text


@respx.mock
def test_retries_are_logged_without_urls(
    client: GraphClient, sleep: FakeSleep, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.INFO, logger="m365_mcp.graph")
    route = respx.get(f"{GRAPH_BASE_URL}/me/calendarView")
    route.side_effect = [
        httpx.Response(503),
        httpx.ConnectError("connect failed to graph.microsoft.com"),
        httpx.Response(200, json={}),
    ]
    client.get("/me/calendarView", {"startDateTime": "2026-03-14", "$select": "subject"})
    retries = [r for r in caplog.records if r.levelno == logging.INFO]
    assert [r.getMessage() for r in retries] == [
        "Graph GET attempt 1 of 4 failed (503); retrying in 1.0s",
        "Graph GET attempt 2 of 4 failed (ConnectError); retrying in 2.0s",
    ]
    for text in ("calendarView", "graph.microsoft.com", "?", "startDateTime", "subject"):
        assert text not in caplog.text


@respx.mock
def test_giving_up_is_a_warning(
    client: GraphClient, sleep: FakeSleep, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.INFO, logger="m365_mcp.graph")
    respx.get(EVENTS).mock(return_value=httpx.Response(503))
    with pytest.raises(GraphError):
        client.get("/me/events")
    (warning,) = [r for r in caplog.records if r.levelno == logging.WARNING]
    assert warning.getMessage() == "Graph GET gave up after 4 attempt(s) in 7s (503)"


# -- the per-call deadline (45 s) ------------------------------------------------------


@respx.mock
def test_slow_attempts_stop_at_the_deadline(client: GraphClient, sleep: FakeSleep) -> None:
    # Like the live case: attempts that hang until they time out.
    start = sleep.now
    route = respx.get(EVENTS).mock(side_effect=sleep.time_out)
    with pytest.raises(GraphError) as info:
        client.get("/me/events")
    # 30 s, wait 1 s, then only the 14 s left; no room for a third attempt.
    assert [call.request.extensions["timeout"]["read"] for call in route.calls] == [30.0, 14.0]
    assert sleep.waits == [1.0]
    assert sleep.now - start == 45.0
    text = str(info.value)
    assert "network error: ReadTimeout" in text
    assert "Microsoft Graph is having trouble right now" in text
    assert "gave up after 2 attempt(s) in 45s" in text
    assert "try again shortly" in text


@respx.mock
def test_no_retry_after_wait_past_the_deadline(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS)
    route.side_effect = [
        graph_error(429, "TooManyRequests", "slow down", **{"Retry-After": "20"}),
        # 20 s in, waiting 25 s more would leave no time for the attempt.
        graph_error(429, "TooManyRequests", "slow down", **{"Retry-After": "25"}),
        httpx.Response(200, json={}),
    ]
    with pytest.raises(GraphError) as info:
        client.get("/me/events")
    assert route.call_count == 2
    assert sleep.waits == [20.0]
    assert info.value.status == 429
    assert "gave up after 2 attempt(s) in 20s" in str(info.value)


@respx.mock
def test_retry_that_fits_the_deadline_goes_ahead(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS)
    route.side_effect = [
        graph_error(503, "ServiceUnavailable", "busy", **{"Retry-After": "25"}),
        httpx.Response(200, json={"ok": True}),
    ]
    assert client.get("/me/events") == {"ok": True}
    assert sleep.waits == [25.0]
    # The attempt after the wait gets only the 20 s left.
    assert route.calls.last.request.extensions["timeout"]["read"] == 20.0


@respx.mock
def test_deadline_is_per_call(client: GraphClient, sleep: FakeSleep) -> None:
    route = respx.get(EVENTS).mock(side_effect=sleep.time_out)
    with pytest.raises(GraphError):
        client.get("/me/events")
    route.mock(side_effect=None, return_value=httpx.Response(200, json={"ok": True}))
    # A new call starts with a full budget.
    assert client.get("/me/events") == {"ok": True}
    assert route.calls.last.request.extensions["timeout"]["read"] == 30.0


@respx.mock
def test_post_network_error_has_no_trouble_note(client: GraphClient) -> None:
    respx.post(EVENTS).mock(side_effect=httpx.ReadTimeout("timed out"))
    with pytest.raises(GraphError) as info:
        client.post("/me/events", {})
    assert "having trouble" not in str(info.value)


@respx.mock
def test_post_does_not_retry_network_errors_by_default(client: GraphClient) -> None:
    # The first POST might have reached Graph; repeating it could duplicate.
    route = respx.post(EVENTS).mock(side_effect=httpx.ReadTimeout("timed out"))
    with pytest.raises(GraphError, match="network error"):
        client.post("/me/events", {})
    assert route.call_count == 1


@respx.mock
def test_idempotent_post_retries_network_errors(client: GraphClient) -> None:
    route = respx.post(EVENTS)
    route.side_effect = [httpx.ReadTimeout("timed out"), httpx.Response(201, json={"id": "e"})]
    body = {"subject": "A", "transactionId": "tx-1"}
    assert client.post("/me/events", body, idempotent=True) == {"id": "e"}
    # The retry sends the same body, transactionId included.
    assert route.calls[0].request.content == route.calls[1].request.content


# -- errors -----------------------------------------------------------------


@respx.mock
def test_graph_error_body_is_surfaced(client: GraphClient) -> None:
    respx.patch(f"{EVENTS}/x").respond(
        400, json={"error": {"code": "ErrorInvalidRequest", "message": "Bad start time."}}
    )
    with pytest.raises(GraphError) as info:
        client.patch("/me/events/x", {})
    error = info.value
    assert (error.status, error.code, error.message) == (
        400,
        "ErrorInvalidRequest",
        "Bad start time.",
    )
    assert str(error) == "Microsoft Graph returned 400 ErrorInvalidRequest: Bad start time."


@respx.mock
def test_request_id_included(client: GraphClient) -> None:
    respx.get(EVENTS).mock(return_value=graph_error(404, "ErrorItemNotFound", "Not found."))
    with pytest.raises(GraphError, match=r"\(request-id req-1\)$"):
        client.get("/me/events")


@respx.mock
def test_non_json_error(client: GraphClient) -> None:
    respx.get(EVENTS).respond(502, text="Bad gateway from proxy")
    with pytest.raises(GraphError, match="502: Bad gateway from proxy"):
        client.get("/me/events")


@respx.mock
def test_token_never_in_errors_or_logs(
    client: GraphClient, sleep: FakeSleep, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.DEBUG)
    route = respx.get(EVENTS)
    route.side_effect = [
        httpx.Response(429),
        graph_error(401, "InvalidAuthenticationToken", "Access token is empty."),
    ]
    with pytest.raises(GraphError) as info:
        client.get("/me/events", params={"$filter": "private text"})
    assert TOKEN not in str(info.value)
    assert TOKEN not in caplog.text
    # Query strings can contain event text, so logs show only the path.
    assert "private text" not in caplog.text


@respx.mock
def test_with_time_zone_shares_the_connection() -> None:
    route = respx.get(f"{GRAPH_BASE_URL}/me/events").mock(
        return_value=httpx.Response(200, json={"value": []})
    )
    base = GraphClient(lambda: "fake-token")
    zoned = base.with_time_zone("America/Los_Angeles")
    zoned.get("/me/events")
    assert route.calls.last.request.headers["Prefer"] == (
        'IdType="ImmutableId", outlook.timezone="America/Los_Angeles"'
    )
    zoned.close()  # doesn't close the shared connection
    base.get("/me/events")
    assert route.calls.last.request.headers["Prefer"] == 'IdType="ImmutableId"'
    base.close()
    assert base._http.is_closed

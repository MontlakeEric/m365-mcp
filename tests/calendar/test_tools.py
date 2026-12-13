"""The search and get tools, called through the SDK's in-memory client.

Made-up events only.
"""

from collections.abc import Iterator
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlsplit

import httpx
import pytest
import respx
from mcp import Client
from mcp.server.mcpserver.exceptions import ToolError

from m365_mcp.graph import GRAPH_BASE_URL, GraphClient
from m365_mcp.modules.calendar.convert import ConversionError
from m365_mcp.modules.calendar.tools import _tool_errors
from m365_mcp.server import build_server
from m365_mcp.settings import Settings, load_settings

LA = "America/Los_Angeles"
VIEW_URL = f"{GRAPH_BASE_URL}/me/calendarView"

SETTINGS = f"""
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[calendar]
time_zone = "{LA}"
"""


@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    path = tmp_path / "settings.local.toml"
    path.write_text(SETTINGS, encoding="utf-8")
    return load_settings(path)


@pytest.fixture
def graph() -> Iterator[GraphClient]:
    with GraphClient(lambda: "fake-token", max_attempts=1) as client:
        yield client


def event(subject: str, start: str, **fields: Any) -> dict[str, Any]:
    return {
        "id": f"id-{subject.replace(' ', '-').lower()}",
        "subject": subject,
        "isAllDay": False,
        "start": {"dateTime": f"{start}:00.0000000", "timeZone": LA},
        "end": {"dateTime": f"{start}:00.0000000", "timeZone": LA},
        "location": {"displayName": "", "address": {}, "coordinates": {}},
        "categories": [],
        "isReminderOn": False,
        "showAs": "busy",
        "type": "singleInstance",
        "attendees": [],
        **fields,
    }


STUDIO = {
    "displayName": "Example Pottery Studio",
    "address": {"street": "123 Example St", "city": "Springfield", "postalCode": "98000"},
    "coordinates": {},
}

EVENTS = [
    event("Pottery Class", "2026-03-14T09:00", location=STUDIO),
    event("Dentist", "2026-03-13T15:00", location={"displayName": "Example Dental"}),
    event(
        "Spring Break",
        "2026-03-14T00:00",
        isAllDay=True,
        end={"dateTime": "2026-03-16T00:00:00.0000000", "timeZone": LA},
    ),
    event("pottery  glaze night", "2026-03-15T18:00"),
]


async def call(settings: Settings, graph: GraphClient, tool: str, args: dict[str, Any]) -> Any:
    async with Client(build_server(settings, graph)) as client:
        return await client.call_tool(tool, args)


# -- calendar_search_events ---------------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_search_request(settings: Settings, graph: GraphClient) -> None:
    route = respx.get(VIEW_URL).mock(return_value=httpx.Response(200, json={"value": []}))
    result = await call(
        settings,
        graph,
        "calendar_search_events",
        {"start_date": "2026-03-08", "end_date": "2026-03-14"},
    )
    assert not result.is_error
    request = route.calls.last.request
    query = parse_qs(urlsplit(str(request.url)).query)
    # Local midnights with the right offset: PST before the 8 March DST change, PDT after.
    assert query["startDateTime"] == ["2026-03-08T00:00:00-08:00"]
    assert query["endDateTime"] == ["2026-03-15T00:00:00-07:00"]
    assert query["$top"] == ["100"]
    assert "reminderMinutesBeforeStart" in query["$select"][0]
    assert "organizer" in query["$select"][0].split(",")
    assert request.headers["Prefer"] == f'IdType="ImmutableId", outlook.timezone="{LA}"'


@pytest.mark.anyio
@respx.mock
async def test_search_sorts_and_converts(settings: Settings, graph: GraphClient) -> None:
    respx.get(VIEW_URL).mock(return_value=httpx.Response(200, json={"value": EVENTS}))
    result = await call(
        settings,
        graph,
        "calendar_search_events",
        {"start_date": "2026-03-13", "end_date": "2026-03-15"},
    )
    out = result.structured_content
    assert [e["subject"] for e in out["events"]] == [
        "Dentist",
        "Spring Break",
        "Pottery Class",
        "pottery  glaze night",
    ]
    spring_break = out["events"][1]
    assert spring_break["is_all_day"]
    assert (spring_break["start"]["date_time"], spring_break["end"]["date_time"]) == (
        "2026-03-14",
        "2026-03-15",
    )
    assert out["truncated"] is False


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    ("args", "subjects"),
    [
        ({"text": "POTTERY"}, ["Pottery Class", "pottery  glaze night"]),
        ({"text": "pottery glaze"}, ["pottery  glaze night"]),  # whitespace-insensitive
        ({"text": "example dental"}, ["Dentist"]),  # location name
        ({"has_structured_location": True}, ["Pottery Class"]),
        ({"has_structured_location": False, "text": "pottery"}, ["pottery  glaze night"]),
        ({"text": "   "}, ["Dentist", "Spring Break", "Pottery Class", "pottery  glaze night"]),
    ],
)
async def test_search_filters(
    settings: Settings, graph: GraphClient, args: dict[str, Any], subjects: list[str]
) -> None:
    respx.get(VIEW_URL).mock(return_value=httpx.Response(200, json={"value": EVENTS}))
    result = await call(
        settings,
        graph,
        "calendar_search_events",
        {"start_date": "2026-03-13", "end_date": "2026-03-15", **args},
    )
    assert [e["subject"] for e in result.structured_content["events"]] == subjects


@pytest.mark.anyio
@respx.mock
async def test_search_limit_sets_truncated(settings: Settings, graph: GraphClient) -> None:
    respx.get(VIEW_URL).mock(return_value=httpx.Response(200, json={"value": EVENTS}))
    result = await call(
        settings,
        graph,
        "calendar_search_events",
        {"start_date": "2026-03-13", "end_date": "2026-03-15", "limit": 2},
    )
    out = result.structured_content
    assert [e["subject"] for e in out["events"]] == ["Dentist", "Spring Break"]
    assert out["truncated"] is True


@pytest.mark.anyio
@pytest.mark.parametrize(
    ("args", "message"),
    [
        ({"start_date": "2026-03-14", "end_date": "2026-03-13"}, "is before start_date"),
        ({"start_date": "2026-01-01", "end_date": "2028-01-02"}, "longer than two years"),
        ({"start_date": "2026-01-01", "end_date": "2026-01-02", "limit": 500}, "200"),
        ({"start_date": "next week", "end_date": "2026-01-02"}, "date"),
    ],
)
async def test_search_rejects(
    settings: Settings, graph: GraphClient, args: dict[str, Any], message: str
) -> None:
    result = await call(settings, graph, "calendar_search_events", args)
    assert result.is_error
    assert message in result.content[0].text  # type: ignore[union-attr]


@pytest.mark.anyio
@respx.mock
async def test_search_two_years_is_allowed(settings: Settings, graph: GraphClient) -> None:
    respx.get(VIEW_URL).mock(return_value=httpx.Response(200, json={"value": []}))
    result = await call(
        settings,
        graph,
        "calendar_search_events",
        {"start_date": "2026-01-01", "end_date": "2027-12-31"},
    )
    assert not result.is_error


# -- calendar_get_event ---------------------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_get_event(settings: Settings, graph: GraphClient) -> None:
    detail = event(
        "Pottery Class",
        "2026-03-14T09:00",
        id="AAkALgAA+abc/def=",
        location=STUDIO,
        body={"contentType": "html", "content": "<div>Bring clay tools</div>"},
        isOrganizer=True,
        attendees=[
            {
                "type": "required",
                "status": {"response": "accepted"},
                "emailAddress": {"name": "Alex Example", "address": "alex@example.com"},
            }
        ],
    )
    route = respx.get(url__startswith=f"{GRAPH_BASE_URL}/me/events/").mock(
        return_value=httpx.Response(200, json=detail)
    )
    result = await call(settings, graph, "calendar_get_event", {"event_id": " AAkALgAA+abc/def= "})
    assert not result.is_error
    out = result.structured_content
    assert out["body_html"] == "<div>Bring clay tools</div>"
    assert out["attendees"][0]["email"] == "alex@example.com"
    assert "organizer" in out  # null here: this fake event has no organizer
    assert out["location"]["is_structured"] is True
    request = route.calls.last.request
    # The id is trimmed and percent-encoded as one path segment.
    assert request.url.raw_path.startswith(b"/v1.0/me/events/AAkALgAA%2Babc%2Fdef%3D?")
    select = parse_qs(urlsplit(str(request.url)).query)["$select"][0].split(",")
    assert "body" in select
    # Needed to leave the organizer out of attendees and attendee_count.
    assert "organizer" in select


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    ("status", "code"),
    [
        (400, "RequestBroker--ParseUri"),
        (404, "ErrorItemNotFound"),
        (400, "ErrorInvalidIdMalformed"),
    ],
)
async def test_get_event_not_found(
    settings: Settings, graph: GraphClient, status: int, code: str
) -> None:
    respx.get(url__startswith=f"{GRAPH_BASE_URL}/me/events/").mock(
        return_value=httpx.Response(status, json={"error": {"code": code, "message": "x"}})
    )
    result = await call(settings, graph, "calendar_get_event", {"event_id": "gone-id"})
    assert result.is_error
    text = result.content[0].text  # type: ignore[union-attr]
    assert "No event with id 'gone-id'" in text
    assert "search again" in text


@pytest.mark.anyio
@respx.mock
async def test_get_event_other_errors_pass_through(settings: Settings, graph: GraphClient) -> None:
    respx.get(url__startswith=f"{GRAPH_BASE_URL}/me/events/").mock(
        return_value=httpx.Response(
            403, json={"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
        )
    )
    result = await call(settings, graph, "calendar_get_event", {"event_id": "some-id"})
    assert result.is_error
    assert "403 ErrorAccessDenied" in result.content[0].text  # type: ignore[union-attr]


@pytest.mark.anyio
async def test_get_event_empty_id(settings: Settings, graph: GraphClient) -> None:
    result = await call(settings, graph, "calendar_get_event", {"event_id": "  "})
    assert result.is_error
    assert "event_id is empty" in result.content[0].text  # type: ignore[union-attr]


# -- error mapping ----------------------------------------------------------------------


def test_conversion_errors_become_tool_errors() -> None:
    @_tool_errors
    def tool() -> None:
        raise ConversionError("end (09:00) must be after start (10:00)")

    with pytest.raises(ToolError, match=r"end \(09:00\) must be after start"):
        tool()


def test_unexpected_errors_are_not_masked() -> None:
    @_tool_errors
    def tool() -> None:
        raise KeyError("bug")

    with pytest.raises(KeyError):
        tool()

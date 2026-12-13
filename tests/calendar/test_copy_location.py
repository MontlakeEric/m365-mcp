"""calendar_copy_location through the SDK's in-memory client. Made-up data only."""

import json
from collections.abc import Iterator
from pathlib import Path
from typing import Any

import httpx
import pytest
import respx
from mcp import Client

from m365_mcp.graph import GRAPH_BASE_URL, GraphClient
from m365_mcp.server import build_server
from m365_mcp.settings import Settings, load_settings

LA = "America/Los_Angeles"
EVENTS_URL = f"{GRAPH_BASE_URL}/me/events"

SETTINGS = f"""
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[calendar]
time_zone = "{LA}"
"""

# A place Outlook resolved, in the shape Graph stores it (docs/graph-notes.md).
RESOLVED = {
    "displayName": "Example Courts",
    "locationType": "default",
    "uniqueId": "Example Courts",
    "uniqueIdType": "private",
    "locationUri": "https://www.bingapis.com/api/v6/localbusinesses/example-123",
    "address": {
        "street": "1 Example Way",
        "city": "Springfield",
        "state": "CA",
        "postalCode": "90000",
        "countryOrRegion": "United States",
    },
    "coordinates": {"latitude": 34.5, "longitude": -116.5},
}
PLAIN = {"displayName": "Somewhere", "locationType": "default", "address": {}, "coordinates": {}}
TYPED = {
    "displayName": "Other Courts",
    "address": {"street": "9 Example Ave", "city": "Springfield"},
    "coordinates": {},
}
NONE = {"displayName": "", "locationType": "default", "address": {}, "coordinates": {}}

ORGANIZER = {"emailAddress": {"name": "Sam Example", "address": "sam@example.com"}}
ALEX = {
    "emailAddress": {"name": "Alex Example", "address": "alex@example.com"},
    "type": "required",
    "status": {"response": "accepted"},
}


@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    path = tmp_path / "settings.local.toml"
    path.write_text(SETTINGS, encoding="utf-8")
    return load_settings(path)


@pytest.fixture
def graph() -> Iterator[GraphClient]:
    with GraphClient(lambda: "fake-token", max_attempts=1) as client:
        yield client


def graph_event(event_id: str, /, **fields: Any) -> dict[str, Any]:
    return {
        "id": event_id,
        "subject": "Pickleball",
        "isAllDay": False,
        "start": {"dateTime": "2026-03-14T09:00:00.0000000", "timeZone": LA},
        "end": {"dateTime": "2026-03-14T11:00:00.0000000", "timeZone": LA},
        "location": NONE,
        "categories": [],
        "isReminderOn": False,
        "showAs": "busy",
        "type": "singleInstance",
        "attendees": [],
        "isOrganizer": True,
        "organizer": ORGANIZER,
        **fields,
    }


class FakeGraph:
    """Source and target events by id; PATCH merges into the target."""

    def __init__(self, source: dict[str, Any], target: dict[str, Any]) -> None:
        self.events = {source["id"]: source, target["id"]: target}
        self.target_id = target["id"]
        self.get = respx.get(url__startswith=f"{EVENTS_URL}/").mock(side_effect=self._get)
        self.patch = respx.patch(url__startswith=f"{EVENTS_URL}/").mock(side_effect=self._patch)

    def _event_id(self, request: httpx.Request) -> str:
        return request.url.path.rsplit("/", 1)[-1]

    def _get(self, request: httpx.Request) -> httpx.Response:
        event = self.events.get(self._event_id(request))
        if event is None:
            return httpx.Response(
                400, json={"error": {"code": "RequestBroker--ParseUri", "message": "bad id"}}
            )
        return httpx.Response(200, json=event)

    def _patch(self, request: httpx.Request) -> httpx.Response:
        event_id = self._event_id(request)
        self.events[event_id] = self.events[event_id] | json.loads(request.content)
        return httpx.Response(200, json=self.events[event_id])

    @property
    def sent(self) -> dict[str, Any]:
        return json.loads(self.patch.calls.last.request.content)


async def copy(settings: Settings, graph: GraphClient, **args: Any) -> Any:
    args.setdefault("source_event_id", "source-id")
    args.setdefault("target_event_id", "target-id")
    async with Client(build_server(settings, graph)) as client:
        return await client.call_tool("calendar_copy_location", args)


def ok(result: Any) -> dict[str, Any]:
    assert not result.is_error, result.content
    return result.structured_content


def error_text(result: Any) -> str:
    assert result.is_error
    return result.content[0].text


@pytest.mark.anyio
@respx.mock
async def test_copies_the_raw_location_unchanged(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event("source-id", location=RESOLVED), graph_event("target-id"))
    out = ok(await copy(settings, graph))
    # Field for field, including what the Location model drops.
    assert fake.sent == {"location": RESOLVED}
    assert str(fake.patch.calls.last.request.url) == f"{EVENTS_URL}/target-id"
    assert out["copied"] is True
    assert out["scope"] == "event"
    assert out["location"]["display_name"] == "Example Courts"
    assert out["location"]["is_structured"] is True
    assert out["target"]["location"]["display_name"] == "Example Courts"
    assert out["warnings"] == []
    # The source is only read.
    assert fake.events["source-id"]["location"] == RESOLVED
    assert fake.get.calls[0].request.url.params["$select"] == "subject,location"
    # Read back in the user's zone.
    assert fake.get.calls.last.request.headers["Prefer"].endswith(f'outlook.timezone="{LA}"')


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    ("kind", "scope"),
    [("occurrence", "occurrence"), ("exception", "occurrence"), ("seriesMaster", "series")],
)
async def test_recurring_targets(
    settings: Settings, graph: GraphClient, kind: str, scope: str
) -> None:
    fake = FakeGraph(
        graph_event("source-id", location=RESOLVED), graph_event("target-id", type=kind)
    )
    out = ok(await copy(settings, graph))
    assert fake.sent == {"location": RESOLVED}
    assert out["scope"] == scope


@pytest.mark.anyio
@respx.mock
async def test_replaces_a_plain_location(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(
        graph_event("source-id", location=RESOLVED), graph_event("target-id", location=PLAIN)
    )
    ok(await copy(settings, graph))
    assert fake.sent == {"location": RESOLVED}


@pytest.mark.anyio
@respx.mock
async def test_wont_replace_a_structured_location(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(
        graph_event("source-id", location=RESOLVED), graph_event("target-id", location=TYPED)
    )
    text = error_text(await copy(settings, graph))
    assert "'Other Courts' already has an address" in text
    assert "replace_structured_location: true" in text
    assert not fake.patch.called

    out = ok(await copy(settings, graph, replace_structured_location=True))
    assert fake.sent == {"location": RESOLVED}
    assert out["copied"] is True


@pytest.mark.anyio
@respx.mock
async def test_same_location_is_not_written(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(
        graph_event("source-id", location=RESOLVED), graph_event("target-id", location=RESOLVED)
    )
    out = ok(await copy(settings, graph))
    assert not fake.patch.called
    assert out["copied"] is False
    assert out["warnings"] == ["The target already has exactly this location; nothing was written."]


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize("location", [NONE, None])
async def test_source_without_a_location(
    settings: Settings, graph: GraphClient, location: dict[str, Any] | None
) -> None:
    fake = FakeGraph(graph_event("source-id", location=location), graph_event("target-id"))
    assert "'Pickleball' has no location to copy" in error_text(await copy(settings, graph))
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
async def test_unknown_ids(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event("source-id", location=RESOLVED), graph_event("target-id"))
    text = error_text(await copy(settings, graph, source_event_id="gone-id"))
    assert "No event with id 'gone-id'" in text
    text = error_text(await copy(settings, graph, target_event_id="gone-id"))
    assert "No event with id 'gone-id'" in text
    assert not fake.patch.called


@pytest.mark.anyio
async def test_same_event_is_refused(settings: Settings, graph: GraphClient) -> None:
    text = error_text(await copy(settings, graph, target_event_id="source-id"))
    assert "are the same event" in text


@pytest.mark.anyio
@respx.mock
async def test_attendee_warning_skips_the_organizer(settings: Settings, graph: GraphClient) -> None:
    organizer_as_attendee = {**ALEX, "emailAddress": ORGANIZER["emailAddress"]}
    FakeGraph(
        graph_event("source-id", location=RESOLVED),
        graph_event("target-id", attendees=[organizer_as_attendee, ALEX]),
    )
    out = ok(await copy(settings, graph))
    assert out["warnings"] == [
        "The event has 1 attendee(s) besides you; Outlook emailed them an update."
    ]


CONVENTIONS = "For locations, give the place name and full street address."


@pytest.mark.anyio
async def test_description(tmp_path: Path, graph: GraphClient) -> None:
    path = tmp_path / "with_conventions.toml"
    path.write_text(SETTINGS + f'conventions = """\n{CONVENTIONS}\n"""\n', encoding="utf-8")
    async with Client(build_server(load_settings(path), graph)) as client:
        tools = {tool.name: tool for tool in (await client.list_tools()).tools}
    tool = tools["calendar_copy_location"]
    description = tool.description or ""
    assert "Prefer this over retyping a location" in description
    assert "outlook_update_event" in description
    assert "series_master_id" in description
    assert f"The user's time zone is {LA}." in description
    assert description.endswith(f"Follow the user's calendar conventions:\n{CONVENTIONS}")
    assert tool.annotations is not None
    assert tool.annotations.idempotent_hint is True
    assert tool.annotations.read_only_hint is False

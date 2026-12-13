"""calendar_update_attendees: the merge, the allowlist and the guards. Made-up data only."""

import copy
import json
from collections.abc import Iterator
from pathlib import Path
from typing import Any

import httpx
import pytest
import respx
from mcp import Client

from m365_mcp.graph import GRAPH_BASE_URL, GraphClient
from m365_mcp.modules.calendar.convert import merge_attendees
from m365_mcp.modules.calendar.settings import Invitee
from m365_mcp.server import build_server
from m365_mcp.settings import Settings, load_settings

LA = "America/Los_Angeles"
EVENTS_URL = f"{GRAPH_BASE_URL}/me/events"
CONVENTIONS = "Put pottery classes in [brackets]."

BASE_SETTINGS = f"""
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[calendar]
time_zone = "{LA}"
"""
INVITEES = """
[[calendar.invitees]]
name = "Alex Example"
email = "alex@example.com"

[[calendar.invitees]]
name = "Jordan Example"
email = "Jordan@Example.com"

[[calendar.invitees]]
name = "Pat Example"
email = "pat@example.com"
"""

ALEX = Invitee(name="Alex Example", email="alex@example.com")
JORDAN = Invitee(name="Jordan Example", email="Jordan@Example.com")


def entry(name: str, address: str, response: str = "accepted", kind: str = "required") -> dict:
    return {
        "emailAddress": {"name": name, "address": address},
        "type": kind,
        "status": {"response": response, "time": "2026-03-01T10:00:00Z"},
    }


# The organizer, listed as an attendee the way the connector's create does.
PAT_ENTRY = entry("Pat Example", "pat@example.com", response="organizer")
ORGANIZER = {"emailAddress": {"name": "Pat Example", "address": "pat@example.com"}}
# Someone on the event who isn't on the allowlist: never touched.
RILEY_ENTRY = entry("Riley Example", "riley@example.org", response="tentativelyAccepted")
ALEX_ENTRY = entry("Alex Example", "ALEX@example.com", kind="optional")


# -- the merge (pure) ---------------------------------------------------------------


def test_add_appends_and_keeps_everyone_else_exactly() -> None:
    current = [PAT_ENTRY, RILEY_ENTRY]
    before = copy.deepcopy(current)
    merge = merge_attendees(current, [ALEX], [], "required")
    assert merge.attendees == [
        PAT_ENTRY,
        RILEY_ENTRY,
        {
            "emailAddress": {"address": "alex@example.com", "name": "Alex Example"},
            "type": "required",
        },
    ]
    assert merge.invited == ["Alex Example <alex@example.com>"]
    assert merge.removed == [] and merge.unchanged == []
    assert merge.changed
    assert current == before  # the input isn't modified


def test_add_optional() -> None:
    merge = merge_attendees([], [ALEX], [], "optional")
    assert merge.attendees[0]["type"] == "optional"


def test_add_someone_already_there_is_unchanged_case_insensitively() -> None:
    # Graph has Alex's address in other capitals and as optional: kept as is.
    merge = merge_attendees([PAT_ENTRY, ALEX_ENTRY], [ALEX], [], "required")
    assert merge.attendees == [PAT_ENTRY, ALEX_ENTRY]
    assert merge.unchanged == ["Alex Example <alex@example.com>: already invited"]
    assert not merge.changed


def test_remove_drops_only_that_person() -> None:
    merge = merge_attendees([PAT_ENTRY, ALEX_ENTRY, RILEY_ENTRY], [], [ALEX], "required")
    assert merge.attendees == [PAT_ENTRY, RILEY_ENTRY]
    assert merge.removed == ["Alex Example <alex@example.com>"]
    assert merge.changed


def test_remove_someone_not_there_is_unchanged() -> None:
    merge = merge_attendees([PAT_ENTRY, RILEY_ENTRY], [], [ALEX], "required")
    assert merge.attendees == [PAT_ENTRY, RILEY_ENTRY]
    assert merge.unchanged == ["Alex Example <alex@example.com>: not on the event"]
    assert not merge.changed


def test_remove_drops_every_entry_for_the_address() -> None:
    twice = [ALEX_ENTRY, PAT_ENTRY, entry("Alex", "alex@example.com")]
    merge = merge_attendees(twice, [], [ALEX], "required")
    assert merge.attendees == [PAT_ENTRY]
    assert merge.removed == ["Alex Example <alex@example.com>"]


def test_the_same_person_twice_counts_once() -> None:
    merge = merge_attendees([], [ALEX, ALEX], [], "required")
    assert len(merge.attendees) == 1
    assert merge.invited == ["Alex Example <alex@example.com>"]


def test_add_and_remove_together() -> None:
    merge = merge_attendees([PAT_ENTRY, ALEX_ENTRY], [JORDAN], [ALEX], "required")
    assert [a["emailAddress"]["address"] for a in merge.attendees] == [
        "pat@example.com",
        "Jordan@Example.com",
    ]
    assert merge.invited == ["Jordan Example <Jordan@Example.com>"]
    assert merge.removed == ["Alex Example <alex@example.com>"]


def test_entries_without_an_address_are_kept() -> None:
    odd = {"emailAddress": {"name": "Room"}, "type": "resource"}
    merge = merge_attendees([odd], [ALEX], [], "required")
    assert merge.attendees[0] is odd


# -- the tool -----------------------------------------------------------------------


@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    path = tmp_path / "settings.local.toml"
    path.write_text(BASE_SETTINGS + INVITEES, encoding="utf-8")
    return load_settings(path)


@pytest.fixture
def graph() -> Iterator[GraphClient]:
    with GraphClient(lambda: "fake-token", max_attempts=1) as client:
        yield client


def graph_event(event_id: str = "event-id", /, **fields: Any) -> dict[str, Any]:
    return {
        "id": event_id,
        "subject": "Example Pottery Class",
        "isAllDay": False,
        "start": {"dateTime": "2027-01-20T09:00:00.0000000", "timeZone": LA},
        "end": {"dateTime": "2027-01-20T11:00:00.0000000", "timeZone": LA},
        "location": None,
        "categories": [],
        "isReminderOn": False,
        "showAs": "free",
        "type": "singleInstance",
        "attendees": [PAT_ENTRY, RILEY_ENTRY],
        "isOrganizer": True,
        "organizer": ORGANIZER,
        **fields,
    }


class FakeGraph:
    """One event; PATCH replaces its fields, the way Graph replaces a collection."""

    def __init__(self, event: dict[str, Any]) -> None:
        self.event = event
        self.get = respx.get(url__startswith=f"{EVENTS_URL}/").mock(side_effect=self._get)
        self.patch = respx.patch(url__startswith=f"{EVENTS_URL}/").mock(side_effect=self._patch)

    def _get(self, request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json=self.event)

    def _patch(self, request: httpx.Request) -> httpx.Response:
        self.event = self.event | json.loads(request.content)
        return httpx.Response(200, json=self.event)

    @property
    def sent(self) -> dict[str, Any]:
        return json.loads(self.patch.calls.last.request.content)


async def call(settings: Settings, graph: GraphClient, **args: Any) -> Any:
    args.setdefault("event_id", "event-id")
    async with Client(build_server(settings, graph)) as client:
        return await client.call_tool("calendar_update_attendees", args)


def ok(result: Any) -> dict[str, Any]:
    assert not result.is_error, result.content
    return result.structured_content


def error_text(result: Any) -> str:
    assert result.is_error
    return result.content[0].text


def emails(attendees: list[dict[str, Any]]) -> list[str]:
    return [a["emailAddress"]["address"] for a in attendees]


@pytest.mark.anyio
@respx.mock
async def test_invite_sends_only_attendees_with_everyone_kept(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event())
    data = ok(await call(settings, graph, add=["alex@example.com"]))
    # Only attendees, so Graph emails only the people who changed; the
    # organizer's own entry and Riley (not on the allowlist) go back unchanged.
    assert fake.sent == {
        "attendees": [
            PAT_ENTRY,
            RILEY_ENTRY,
            {
                "emailAddress": {"address": "alex@example.com", "name": "Alex Example"},
                "type": "required",
            },
        ]
    }
    assert data["scope"] == "event"
    assert data["invited"] == ["Alex Example <alex@example.com>"]
    assert data["removed"] == [] and data["unchanged"] == [] and data["warnings"] == []
    # Outputs leave the organizer out.
    assert [a["email"] for a in data["attendees"]] == ["riley@example.org", "alex@example.com"]
    assert data["event"]["attendee_count"] == 2
    # Read back after writing.
    assert fake.get.call_count == 2


@pytest.mark.anyio
@respx.mock
async def test_names_match_case_and_spacing_insensitively(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event())
    data = ok(await call(settings, graph, add=["  jordan   EXAMPLE "], attendee_type="optional"))
    assert fake.sent["attendees"][-1] == {
        "emailAddress": {"address": "Jordan@Example.com", "name": "Jordan Example"},
        "type": "optional",
    }
    assert data["invited"] == ["Jordan Example <Jordan@Example.com>"]


@pytest.mark.anyio
@respx.mock
async def test_remove(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(attendees=[PAT_ENTRY, ALEX_ENTRY, RILEY_ENTRY]))
    data = ok(await call(settings, graph, remove=["Alex Example"]))
    assert fake.sent == {"attendees": [PAT_ENTRY, RILEY_ENTRY]}
    assert data["removed"] == ["Alex Example <alex@example.com>"]
    assert [a["email"] for a in data["attendees"]] == ["riley@example.org"]


@pytest.mark.anyio
@respx.mock
async def test_nothing_to_change_writes_nothing(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(attendees=[PAT_ENTRY, ALEX_ENTRY]))
    data = ok(await call(settings, graph, add=["alex@example.com"], remove=["Jordan Example"]))
    assert not fake.patch.called
    assert data["invited"] == [] and data["removed"] == []
    assert data["unchanged"] == [
        "Jordan Example <Jordan@Example.com>: not on the event",
        "Alex Example <alex@example.com>: already invited",
    ]
    assert "no one was emailed" in data["warnings"][0]


@pytest.mark.anyio
@respx.mock
async def test_partly_unchanged_still_writes(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(attendees=[PAT_ENTRY, ALEX_ENTRY]))
    data = ok(await call(settings, graph, add=["alex@example.com", "Jordan Example"]))
    assert emails(fake.sent["attendees"]) == [
        "pat@example.com",
        "ALEX@example.com",
        "Jordan@Example.com",
    ]
    assert data["invited"] == ["Jordan Example <Jordan@Example.com>"]
    assert data["unchanged"] == ["Alex Example <alex@example.com>: already invited"]


@pytest.mark.anyio
@respx.mock
async def test_series_master_is_accepted(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"))
    data = ok(await call(settings, graph, event_id="master-id", add=["alex@example.com"]))
    assert fake.patch.calls.last.request.url.path.endswith("/master-id")
    assert data["scope"] == "series"
    # No exceptions, so no extra emails to warn about.
    assert data["warnings"] == []


@pytest.mark.anyio
@respx.mock
async def test_series_with_exceptions_warns_about_extra_emails(
    settings: Settings, graph: GraphClient
) -> None:
    # Seen live: each person gets one email for the series plus one per exception.
    exceptions = [{"id": "exc-1"}, {"id": "exc-2"}]
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"))
    fake.get.mock(
        side_effect=lambda request: httpx.Response(
            200,
            json=fake.event
            | (
                {"exceptionOccurrences": exceptions}
                if request.url.params.get("$expand") == "exceptionOccurrences"
                else {}
            ),
        )
    )
    data = ok(await call(settings, graph, event_id="master-id", add=["alex@example.com"]))
    assert data["warnings"] == [
        "This series has 2 occurrence(s) changed on their own, so each person invited or "
        "removed also got 2 extra email(s), one per such occurrence (3 in all)."
    ]
    assert emails(fake.sent["attendees"]) == [
        "pat@example.com",
        "riley@example.org",
        "alex@example.com",
    ]


@pytest.mark.anyio
@respx.mock
async def test_series_no_op_doesnt_look_up_exceptions(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster", attendees=[ALEX_ENTRY]))
    data = ok(await call(settings, graph, event_id="master-id", add=["alex@example.com"]))
    assert fake.get.call_count == 1
    assert "no one was emailed" in data["warnings"][0]


@pytest.mark.anyio
@respx.mock
async def test_read_back_mismatch_is_reported(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    fake.patch.mock(side_effect=lambda request: httpx.Response(200, json=fake.event))
    data = ok(await call(settings, graph, add=["alex@example.com"]))
    assert data["warnings"] == ["Not on the event when read back: Alex Example."]


# -- refusals: nothing is written ----------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_anyone_off_the_allowlist_refuses_the_whole_call(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event())
    text = error_text(
        await call(settings, graph, add=["alex@example.com", "bob@example.com"], remove=["Casey"])
    )
    assert text.endswith(
        "Not on the invite allowlist: bob@example.com, Casey. Only these people can be "
        "invited or removed: Alex Example, Jordan Example, Pat Example. Nothing was changed."
    )
    # Refused before the event is even read.
    assert not fake.get.called and not fake.patch.called


@pytest.mark.anyio
@respx.mock
async def test_empty_allowlist_refuses(tmp_path: Path, graph: GraphClient) -> None:
    path = tmp_path / "no_invitees.toml"
    path.write_text(BASE_SETTINGS, encoding="utf-8")
    fake = FakeGraph(graph_event())
    text = error_text(await call(load_settings(path), graph, add=["alex@example.com"]))
    assert "No one is on the invite allowlist" in text
    assert not fake.get.called


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize("args", [{}, {"add": []}, {"add": ["  "], "remove": []}])
async def test_nobody_given_refuses(
    settings: Settings, graph: GraphClient, args: dict[str, Any]
) -> None:
    fake = FakeGraph(graph_event())
    assert "at least one person" in error_text(await call(settings, graph, **args))
    assert not fake.get.called


@pytest.mark.anyio
@respx.mock
async def test_added_and_removed_at_once_refuses(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    text = error_text(
        await call(settings, graph, add=["Alex Example"], remove=["ALEX@example.com"])
    )
    assert text.endswith("Both added and removed: Alex Example. Nothing was changed.")
    assert not fake.get.called


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize("kind", ["occurrence", "exception"])
async def test_occurrence_ids_are_refused_with_the_master_id(
    settings: Settings, graph: GraphClient, kind: str
) -> None:
    fake = FakeGraph(graph_event("occ-id", type=kind, seriesMasterId="master-id"))
    text = error_text(await call(settings, graph, event_id="occ-id", add=["alex@example.com"]))
    assert "one occurrence of a recurring series" in text
    assert "'master-id'" in text
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
async def test_only_the_organizer_can_invite(settings: Settings, graph: GraphClient) -> None:
    other = {"emailAddress": {"name": "Someone", "address": "someone@example.net"}}
    fake = FakeGraph(graph_event(isOrganizer=False, organizer=other))
    text = error_text(await call(settings, graph, add=["alex@example.com"]))
    assert "isn't the organizer" in text
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize("args", [{"add": ["Pat Example"]}, {"remove": ["PAT@example.com"]}])
async def test_the_organizer_cant_be_added_or_removed(
    settings: Settings, graph: GraphClient, args: dict[str, Any]
) -> None:
    fake = FakeGraph(graph_event())
    text = error_text(await call(settings, graph, **args))
    assert "Pat Example is the event's organizer" in text
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
async def test_deleted_event(settings: Settings, graph: GraphClient) -> None:
    respx.get(url__startswith=f"{EVENTS_URL}/").respond(
        400, json={"error": {"code": "RequestBroker--ParseUri", "message": "bad id"}}
    )
    patch = respx.patch(url__startswith=f"{EVENTS_URL}/")
    text = error_text(await call(settings, graph, event_id="gone-id", add=["alex@example.com"]))
    assert "No event with id 'gone-id'" in text
    assert not patch.called


# -- what Claude sees ---------------------------------------------------------------


@pytest.mark.anyio
async def test_description_and_annotations(tmp_path: Path, graph: GraphClient) -> None:
    path = tmp_path / "with_conventions.toml"
    path.write_text(
        BASE_SETTINGS + f'conventions = """\n{CONVENTIONS}\n"""\n' + INVITEES, encoding="utf-8"
    )
    async with Client(build_server(load_settings(path), graph)) as client:
        tools = {tool.name: tool for tool in (await client.list_tools()).tools}
    tool = tools["calendar_update_attendees"]
    description = tool.description or ""
    assert "Always use this tool for invitations" in description
    assert "outlook_create_event or outlook_update_event" in description
    assert "wait for them to confirm" in description
    assert "series_master_id" in description
    assert "one extra email per occurrence moved or changed on its own" in description
    assert f"The user's time zone is {LA}." in description
    assert description.endswith(f"Follow the user's calendar conventions:\n{CONVENTIONS}")
    # Allowlisted people's names and addresses stay out of the description.
    assert "alex@example.com" not in description and "Alex Example" not in description
    assert tool.annotations is not None
    assert tool.annotations.destructive_hint is True
    assert tool.annotations.read_only_hint is False
    assert tool.annotations.idempotent_hint is True
    properties = tool.input_schema["properties"]
    assert set(properties) == {"event_id", "add", "remove", "attendee_type"}
    assert tool.input_schema["required"] == ["event_id"]

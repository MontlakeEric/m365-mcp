"""calendar_update_event through the SDK's in-memory client. Made-up data only."""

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
NY = "America/New_York"
EVENTS_URL = f"{GRAPH_BASE_URL}/me/events"
CATEGORIES_URL = f"{GRAPH_BASE_URL}/me/outlook/masterCategories"

SETTINGS = f"""
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[calendar]
time_zone = "{LA}"
default_categories = ["My Schedule"]
default_reminder_minutes = 5
"""

MASTER = [
    {"id": "1", "displayName": "My Schedule", "color": "preset1"},
    {"id": "2", "displayName": "Classes", "color": "preset7"},
]

STUDIO = {
    "displayName": "Example Pottery Studio",
    "address": {"street": "123 Example St", "city": "Springfield", "postalCode": "98000"},
    "coordinates": {},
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


def graph_event(event_id: str = "event-id", /, **fields: Any) -> dict[str, Any]:
    return {
        "id": event_id,
        "subject": "Pottery Class",
        "isAllDay": False,
        "start": {"dateTime": "2026-03-14T09:00:00.0000000", "timeZone": LA},
        "end": {"dateTime": "2026-03-14T11:00:00.0000000", "timeZone": LA},
        "location": {"displayName": ""},
        "categories": ["My Schedule"],
        "isReminderOn": True,
        "reminderMinutesBeforeStart": 5,
        "showAs": "busy",
        "type": "singleInstance",
        "attendees": [],
        "isOrganizer": True,
        "body": {"contentType": "html", "content": ""},
        **fields,
    }


ALL_DAY = {
    "isAllDay": True,
    "start": {"dateTime": "2026-03-14T00:00:00.0000000", "timeZone": LA},
    "end": {"dateTime": "2026-03-15T00:00:00.0000000", "timeZone": LA},
}


class FakeGraph:
    """One stored event: GET returns it, PATCH merges into it and records the body."""

    def __init__(
        self,
        event: dict[str, Any],
        patched_id: str | None = None,
        one_offs: dict[str, Any] | None = None,
    ) -> None:
        self.event = event
        self.one_offs = one_offs or {"cancelledOccurrences": []}
        self.patched_id = patched_id
        url = f"{EVENTS_URL}/{event['id']}"
        self.get = respx.get(url__startswith=f"{EVENTS_URL}/").mock(side_effect=self._get)
        self.patch = respx.patch(url).mock(side_effect=self._patch)
        self.categories = respx.get(CATEGORIES_URL).mock(
            return_value=httpx.Response(200, json={"value": MASTER})
        )

    def _get(self, request: httpx.Request) -> httpx.Response:
        if "$expand" in request.url.params:  # the series guard's read
            return httpx.Response(200, json=self.event | self.one_offs)
        return httpx.Response(200, json=self.event)

    def _patch(self, request: httpx.Request) -> httpx.Response:
        self.event = self.event | json.loads(request.content)
        if self.patched_id:
            self.event["id"] = self.patched_id
        return httpx.Response(200, json=self.event)

    @property
    def sent(self) -> dict[str, Any]:
        return json.loads(self.patch.calls.last.request.content)


async def update(settings: Settings, graph: GraphClient, **args: Any) -> Any:
    args.setdefault("event_id", "event-id")
    async with Client(build_server(settings, graph)) as client:
        return await client.call_tool("calendar_update_event", args)


def ok(result: Any) -> dict[str, Any]:
    assert not result.is_error, result.content
    return result.structured_content


def error_text(result: Any) -> str:
    assert result.is_error
    return result.content[0].text


# -- what gets sent -------------------------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_only_the_given_fields_are_sent(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    out = ok(await update(settings, graph, subject="  Pottery   Class 3 ", show_as="free"))
    assert fake.sent == {"subject": "Pottery Class 3", "showAs": "free"}
    assert out["scope"] == "event"
    assert out["changed"] == ["subject", "show_as"]
    assert out["warnings"] == []
    assert out["event"]["subject"] == "Pottery Class 3"
    assert out["event"]["show_as"] == "free"
    # Read before and after, both in the user's zone.
    assert fake.get.call_count == 2
    assert fake.get.calls.last.request.headers["Prefer"].endswith(f'outlook.timezone="{LA}"')


@pytest.mark.anyio
@respx.mock
async def test_all_day_to_timed_sends_all_three(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(**ALL_DAY))
    ok(
        await update(
            settings,
            graph,
            start={"date_time": "2026-03-14T08:30"},
            end={"date_time": "2026-03-14T11:30"},
        )
    )
    assert fake.sent == {
        "isAllDay": False,
        "start": {"dateTime": "2026-03-14T08:30:00", "timeZone": LA},
        "end": {"dateTime": "2026-03-14T11:30:00", "timeZone": LA},
    }


@pytest.mark.anyio
@respx.mock
async def test_timed_to_all_day_sends_all_three(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    out = ok(await update(settings, graph, start_date="2026-03-14", end_date="2026-03-15"))
    assert fake.sent == {
        "isAllDay": True,
        "start": {"dateTime": "2026-03-14T00:00:00", "timeZone": LA},
        "end": {"dateTime": "2026-03-16T00:00:00", "timeZone": LA},
    }
    assert out["changed"] == ["time"]


@pytest.mark.anyio
@respx.mock
async def test_timed_change_keeps_separate_zones(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    ok(
        await update(
            settings,
            graph,
            start={"date_time": "2026-03-14T09:00", "time_zone": NY},
            end={"date_time": "2026-03-14T12:30"},
        )
    )
    assert fake.sent["start"]["timeZone"] == NY
    assert fake.sent["end"]["timeZone"] == LA
    assert fake.sent["isAllDay"] is False


@pytest.mark.anyio
@respx.mock
async def test_reminder_and_body(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    ok(await update(settings, graph, reminder_off=True, body_lines=["Bring apron", "", "A & B"]))
    assert fake.sent == {
        "isReminderOn": False,
        "body": {
            "contentType": "HTML",
            "content": '<div style="font-size:11pt">Bring apron<br>A &amp; B</div>',
        },
    }
    ok(await update(settings, graph, reminder_minutes=0))
    assert fake.sent == {"isReminderOn": True, "reminderMinutesBeforeStart": 0}


@pytest.mark.anyio
@respx.mock
async def test_read_back_uses_the_id_patch_returns(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event("occurrence-id", type="occurrence"), patched_id="exception-id")
    out = ok(await update(settings, graph, event_id="occurrence-id", show_as="free"))
    assert str(fake.get.calls.last.request.url).startswith(f"{EVENTS_URL}/exception-id")
    assert out["event"]["id"] == "exception-id"


@pytest.mark.anyio
@respx.mock
async def test_unknown_id(settings: Settings, graph: GraphClient) -> None:
    respx.get(url__startswith=f"{EVENTS_URL}/").mock(
        return_value=httpx.Response(
            400, json={"error": {"code": "RequestBroker--ParseUri", "message": "bad"}}
        )
    )
    patch = respx.patch(url__startswith=f"{EVENTS_URL}/")
    assert "No event with id 'gone-id'" in error_text(
        await update(settings, graph, event_id="gone-id", subject="X")
    )
    assert not patch.called


# -- occurrences and series (D7, revised) --------------------------------------------


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize("kind", ["occurrence", "exception"])
async def test_occurrence_changes_only_itself(
    settings: Settings, graph: GraphClient, kind: str
) -> None:
    event = graph_event("occurrence-id", type=kind, seriesMasterId="master-id")
    fake = FakeGraph(event)
    out = ok(
        await update(
            settings,
            graph,
            event_id="occurrence-id",
            # Another date is fine for one occurrence.
            start={"date_time": "2026-03-15T10:00"},
            end={"date_time": "2026-03-15T12:00"},
            show_as="free",
        )
    )
    assert fake.patch.called
    assert out["scope"] == "occurrence"
    assert out["changed"] == ["time", "show_as"]
    assert out["event"]["series_master_id"] == "master-id"


SERIES_TIME = {
    "event_id": "master-id",
    "start": {"date_time": "2026-03-14T10:00"},
    "end": {"date_time": "2026-03-14T12:00"},
}

# As Graph returned them live (docs/graph-notes.md): exceptions take the outer
# $select, originalStart has an offset, cancelled dates are OID.<master>.<date>.
ONE_OFFS = {
    "cancelledOccurrences": ["OID.master-id.2026-03-28"],
    "exceptionOccurrences": [
        {
            "id": "exception-1",
            "type": "exception",
            "start": {"dateTime": "2026-03-22T10:00:00.0000000", "timeZone": LA},
            "originalStart": "2026-03-21T09:00:00-07:00",
        },
        {
            "id": "exception-2",
            "type": "exception",
            "start": {"dateTime": "2026-04-04T09:00:00.0000000", "timeZone": LA},
            "originalStart": "2026-04-04T09:00:00-07:00",
        },
    ],
}


def guard_calls(fake: FakeGraph) -> list[httpx.Request]:
    return [call.request for call in fake.get.calls if "$expand" in call.request.url.params]


@pytest.mark.anyio
@respx.mock
async def test_series_time_change_without_one_offs(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"))
    out = ok(await update(settings, graph, **SERIES_TIME))
    assert fake.sent["start"] == {"dateTime": "2026-03-14T10:00:00", "timeZone": LA}
    assert out["scope"] == "series"
    assert out["warnings"] == []
    (request,) = guard_calls(fake)
    assert "cancelledOccurrences" in request.url.params["$select"]
    assert "originalStart" in request.url.params["$select"]
    assert request.url.params["$expand"] == "exceptionOccurrences"


@pytest.mark.anyio
@respx.mock
async def test_series_time_change_refused_over_one_offs(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"), one_offs=ONE_OFFS)
    text = error_text(await update(settings, graph, **SERIES_TIME))
    assert (
        "Would be lost: occurrence of 2026-03-21 09:00 (moved to 2026-03-22 10:00); "
        "deleted occurrence of 2026-03-28; "
        "occurrence of 2026-04-04 09:00 (changed on its own)."
    ) in text
    assert "Nothing was changed" in text
    assert "reset_exceptions: true" in text
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
async def test_series_time_change_with_reset_exceptions(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"), one_offs=ONE_OFFS)
    out = ok(await update(settings, graph, **SERIES_TIME, reset_exceptions=True))
    assert fake.patch.called
    assert "reset_exceptions" not in fake.sent
    (warning,) = out["warnings"]
    assert warning.startswith("Reset the series' one-off changes, as asked: occurrence of ")
    assert "deleted occurrence of 2026-03-28" in warning


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    "args",
    [
        # Seen live: these leave a series' one-off changes alone.
        {"event_id": "master-id", "show_as": "free"},
        {"event_id": "master-id", "location": {"display_name": "Elsewhere"}},
        {"event_id": "master-id", "categories": ["Classes"]},
    ],
)
async def test_other_series_changes_skip_the_guard(
    settings: Settings, graph: GraphClient, args: dict[str, Any]
) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"), one_offs=ONE_OFFS)
    out = ok(await update(settings, graph, **args))
    assert out["scope"] == "series"
    assert fake.patch.called
    assert guard_calls(fake) == []


@pytest.mark.anyio
@respx.mock
async def test_occurrence_time_change_skips_the_guard(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event("occurrence-id", type="occurrence"), one_offs=ONE_OFFS)
    ok(await update(settings, graph, **(SERIES_TIME | {"event_id": "occurrence-id"})))
    assert fake.patch.called
    assert guard_calls(fake) == []


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    "times",
    [
        {"start": {"date_time": "2026-03-15T09:00"}, "end": {"date_time": "2026-03-15T11:00"}},
        # 00:30 in New York is still the 13th in Los Angeles: another date.
        {
            "start": {"date_time": "2026-03-14T00:30", "time_zone": NY},
            "end": {"date_time": "2026-03-14T02:00", "time_zone": NY},
        },
        {"start_date": "2026-03-21"},
    ],
)
async def test_series_cannot_move_to_other_dates(
    settings: Settings, graph: GraphClient, times: dict[str, Any]
) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"))
    text = error_text(await update(settings, graph, event_id="master-id", **times))
    assert "starts on 2026-03-14" in text
    assert "occurrence's own id" in text
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
async def test_series_all_day_on_the_same_date(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event("master-id", type="seriesMaster"))
    ok(await update(settings, graph, event_id="master-id", start_date="2026-03-14"))
    assert fake.sent["isAllDay"] is True


# -- location guard ---------------------------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_name_only_wont_replace_a_structured_location(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph(graph_event(location=STUDIO))
    text = error_text(await update(settings, graph, location={"display_name": "The Studio"}))
    assert "'Example Pottery Studio' has an address" in text
    assert "replace_structured_location: true" in text
    assert not fake.patch.called


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    "args",
    [
        {"location": {"display_name": "The Studio"}, "replace_structured_location": True},
        {
            "location": {
                "display_name": "Other Studio",
                "address": {"street": "9 Example Ave", "city": "Springfield"},
            }
        },
    ],
)
async def test_structured_location_can_be_replaced(
    settings: Settings, graph: GraphClient, args: dict[str, Any]
) -> None:
    fake = FakeGraph(graph_event(location=STUDIO))
    ok(await update(settings, graph, **args))
    assert fake.sent["location"]["displayName"] == args["location"]["display_name"]


@pytest.mark.anyio
@respx.mock
async def test_name_only_over_a_plain_location(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(location={"displayName": "Somewhere"}))
    ok(await update(settings, graph, location={"display_name": "Elsewhere"}))
    assert fake.sent == {"location": {"displayName": "Elsewhere"}}


# -- categories -------------------------------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_add_and_remove_categories(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(categories=["My Schedule", "Errands"]))
    out = ok(
        await update(
            settings,
            graph,
            add_categories=["classes", "Travel"],
            remove_categories=["my schedule", "Nope"],
        )
    )
    assert fake.sent == {"categories": ["Errands", "Classes", "Travel"]}
    assert len(out["warnings"]) == 2
    assert any("not removed: 'Nope'" in w for w in out["warnings"])
    assert any("without a color: 'Travel'" in w for w in out["warnings"])
    # 'Errands' was already there: not reported as unknown.
    assert not any("Errands" in w for w in out["warnings"])


@pytest.mark.anyio
@respx.mock
async def test_replace_categories_with_none(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    ok(await update(settings, graph, categories=[]))
    assert fake.sent == {"categories": []}
    assert not fake.categories.called


@pytest.mark.anyio
@respx.mock
async def test_remove_only_needs_no_lookup(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(categories=["My Schedule", "Classes"]))
    ok(await update(settings, graph, remove_categories=["CLASSES"]))
    assert fake.sent == {"categories": ["My Schedule"]}
    assert not fake.categories.called


@pytest.mark.anyio
@respx.mock
async def test_nothing_to_change_is_not_written(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    out = ok(await update(settings, graph, add_categories=["my schedule"]))
    assert not fake.patch.called
    assert out["changed"] == []
    assert out["warnings"] == ["Nothing needed changing, so the event was not updated."]
    assert out["event"]["categories"] == ["My Schedule"]


# -- attendees --------------------------------------------------------------------------


ATTENDEE = {
    "emailAddress": {"name": "Alex Example", "address": "alex@example.com"},
    "type": "required",
    "status": {"response": "accepted"},
}


ORGANIZER = {"emailAddress": {"name": "Sam Example", "address": "sam@example.com"}}
# The connector's outlook_create_event lists the organizer as an attendee (seen live).
ORGANIZER_AS_ATTENDEE = {
    "emailAddress": {"name": "Sam Example", "address": "Sam@Example.com"},
    "type": "required",
    "status": {"response": "none"},
}


@pytest.mark.anyio
@respx.mock
async def test_attendees_get_an_update_warning(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event(organizer=ORGANIZER, attendees=[ORGANIZER_AS_ATTENDEE, ATTENDEE]))
    out = ok(await update(settings, graph, subject="Pottery Class 4"))
    assert "attendees" not in fake.sent
    assert out["warnings"] == [
        "The event has 1 attendee(s) besides you; Outlook emailed them an update."
    ]


@pytest.mark.anyio
@respx.mock
async def test_no_warning_when_the_only_attendee_is_the_organizer(
    settings: Settings, graph: GraphClient
) -> None:
    FakeGraph(graph_event(organizer=ORGANIZER, attendees=[ORGANIZER_AS_ATTENDEE]))
    out = ok(await update(settings, graph, reminder_minutes=5))
    assert out["warnings"] == []


@pytest.mark.anyio
@respx.mock
async def test_without_an_organizer_address_every_attendee_counts(
    settings: Settings, graph: GraphClient
) -> None:
    FakeGraph(graph_event(attendees=[ORGANIZER_AS_ATTENDEE, ATTENDEE]))
    out = ok(await update(settings, graph, show_as="free"))
    assert out["warnings"] == [
        "The event has 2 attendee(s) besides you; Outlook emailed them an update."
    ]


@pytest.mark.anyio
@respx.mock
async def test_the_organizer_is_read(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(graph_event())
    ok(await update(settings, graph, show_as="free"))
    assert "organizer" in fake.get.calls[0].request.url.params["$select"].split(",")


@pytest.mark.anyio
@respx.mock
async def test_no_warning_when_not_the_organizer(settings: Settings, graph: GraphClient) -> None:
    FakeGraph(graph_event(attendees=[ATTENDEE], isOrganizer=False))
    out = ok(await update(settings, graph, show_as="tentative"))
    assert out["warnings"] == []


# -- input errors ----------------------------------------------------------------------------


@pytest.mark.anyio
@pytest.mark.parametrize(
    ("args", "message"),
    [
        ({}, "nothing to change"),
        ({"end": {"date_time": "2026-03-14T12:00"}}, "give both start and end"),
        ({"is_all_day": False}, "to make it timed give start and end"),
        ({"is_all_day": True}, "to make an event all-day give start_date"),
        ({"end_date": "2026-03-15"}, "give start_date"),
        (
            {
                "start": {"date_time": "2026-03-14T09:00"},
                "end": {"date_time": "2026-03-14T10:00"},
                "start_date": "2026-03-14",
            },
            "not both",
        ),
        (
            {
                "is_all_day": True,
                "start": {"date_time": "2026-03-14T09:00"},
                "end": {"date_time": "2026-03-14T10:00"},
            },
            "takes start_date and end_date",
        ),
        ({"is_all_day": False, "start_date": "2026-03-14"}, "are for all-day events"),
        ({"categories": ["A"], "add_categories": ["B"]}, "not both"),
        ({"reminder_minutes": 10, "reminder_off": True}, "not both"),
        ({"replace_structured_location": True}, "needs a new location"),
        ({"reset_exceptions": True, "show_as": "free"}, "only for changing a series' time"),
        ({"subject": "   "}, "subject is empty"),
        (
            {
                "start": {"date_time": "2026-03-14T09:00"},
                "end": {"date_time": "2026-03-14T08:00"},
            },
            "must be after start",
        ),
        ({"start_date": "2026-03-14", "end_date": "2026-03-13"}, "before start_date"),
    ],
)
@respx.mock
async def test_input_errors(
    settings: Settings, graph: GraphClient, args: dict[str, Any], message: str
) -> None:
    fake = FakeGraph(graph_event())
    text = error_text(await update(settings, graph, **args))
    assert message in text
    assert not fake.patch.called


# -- what Claude sees without server instructions -------------------------------------------

CONVENTIONS = "Add 15 minutes of travel before pottery classes."


@pytest.mark.anyio
async def test_description_carries_preference_and_conventions(
    tmp_path: Path, graph: GraphClient
) -> None:
    path = tmp_path / "with_conventions.toml"
    path.write_text(SETTINGS + f'conventions = """\n{CONVENTIONS}\n"""\n', encoding="utf-8")
    async with Client(build_server(load_settings(path), graph)) as client:
        tools = {tool.name: tool for tool in (await client.list_tools()).tools}
    tool = tools["calendar_update_event"]
    description = tool.description or ""
    assert "Prefer this over the Microsoft 365 connector's outlook_update_event" in description
    assert "outlook_delete_event" in description
    assert "retry with reset_exceptions: true" in description
    assert f"The user's time zone is {LA}." in description
    assert description.endswith(f"Follow the user's calendar conventions:\n{CONVENTIONS}")
    assert tool.annotations is not None
    assert tool.annotations.idempotent_hint is True
    assert tool.annotations.destructive_hint is False
    # No attendee parameters: invitations go only through calendar_update_attendees.
    assert not any("attendee" in name for name in tool.input_schema["properties"])

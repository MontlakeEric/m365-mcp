"""calendar_create_event through the SDK's in-memory client. Made-up data only."""

import json
import uuid
from collections.abc import Iterator
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlsplit

import httpx
import pytest
import respx
from mcp import Client

from m365_mcp.graph import GRAPH_BASE_URL, GraphClient
from m365_mcp.server import build_server
from m365_mcp.settings import Settings, load_settings

LA = "America/Los_Angeles"
NY = "America/New_York"
VIEW_URL = f"{GRAPH_BASE_URL}/me/calendarView"
EVENTS_URL = f"{GRAPH_BASE_URL}/me/events"
CATEGORIES_URL = f"{GRAPH_BASE_URL}/me/outlook/masterCategories"

SETTINGS = f"""
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[calendar]
time_zone = "{LA}"
default_categories = ["my schedule"]
default_reminder_minutes = 5
"""

MASTER = [
    {"id": "1", "displayName": "My Schedule", "color": "preset1"},
    {"id": "2", "displayName": "Classes", "color": "preset7"},
]


@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    path = tmp_path / "settings.local.toml"
    path.write_text(SETTINGS, encoding="utf-8")
    return load_settings(path)


@pytest.fixture
def graph() -> Iterator[GraphClient]:
    with GraphClient(lambda: "fake-token", max_attempts=2, sleep=lambda _: None) as client:
        yield client


def graph_event(subject: str, start: str, end: str, /, **fields: Any) -> dict[str, Any]:
    return {
        "id": "new-event-id",
        "subject": subject,
        "isAllDay": False,
        "start": {"dateTime": f"{start}:00.0000000", "timeZone": LA},
        "end": {"dateTime": f"{end}:00.0000000", "timeZone": LA},
        "location": {"displayName": ""},
        "categories": [],
        "isReminderOn": True,
        "reminderMinutesBeforeStart": 5,
        "showAs": "busy",
        "type": "singleInstance",
        "attendees": [],
        "isOrganizer": True,
        "body": {"contentType": "html", "content": ""},
        **fields,
    }


class FakeGraph:
    """respx routes for one create call, recording what was sent."""

    def __init__(self, existing: list[dict[str, Any]] | None = None) -> None:
        self.view = respx.get(VIEW_URL).mock(
            return_value=httpx.Response(200, json={"value": existing or []})
        )
        self.categories = respx.get(CATEGORIES_URL).mock(
            return_value=httpx.Response(200, json={"value": MASTER})
        )
        self.post = respx.post(EVENTS_URL).mock(
            return_value=httpx.Response(201, json={"id": "new-event-id"})
        )
        self.get = respx.get(url__startswith=f"{EVENTS_URL}/").mock(side_effect=self._get_event)
        self.stored: dict[str, Any] = {}

    def _get_event(self, request: httpx.Request) -> httpx.Response:
        if self.post.called:
            sent = self.sent
            stored = graph_event("x", "2026-03-14T09:00", "2026-03-14T10:00") | {
                key: sent[key] for key in ("subject", "categories", "showAs") if key in sent
            }
            return httpx.Response(200, json=stored | self.stored)
        return httpx.Response(200, json=self.stored)

    @property
    def sent(self) -> dict[str, Any]:
        return json.loads(self.post.calls.last.request.content)

    @property
    def view_query(self) -> dict[str, list[str]]:
        return parse_qs(urlsplit(str(self.view.calls.last.request.url)).query)


async def create(settings: Settings, graph: GraphClient, **args: Any) -> Any:
    async with Client(build_server(settings, graph)) as client:
        return await client.call_tool("calendar_create_event", args)


TIMED = {
    "subject": "Pottery Class",
    "start": {"date_time": "2026-03-14T09:00"},
    "end": {"date_time": "2026-03-14T11:00"},
}


def error_text(result: Any) -> str:
    assert result.is_error
    return result.content[0].text


# -- the request ---------------------------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_timed_event_with_defaults(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph()
    result = await create(settings, graph, **TIMED)
    assert not result.is_error, result.content
    sent = fake.sent
    assert sent["subject"] == "Pottery Class"
    assert sent["start"] == {"dateTime": "2026-03-14T09:00:00", "timeZone": LA}
    assert sent["end"] == {"dateTime": "2026-03-14T11:00:00", "timeZone": LA}
    assert sent["isAllDay"] is False
    assert sent["showAs"] == "busy"
    assert sent["categories"] == ["My Schedule"]  # default, Outlook's spelling
    assert (sent["isReminderOn"], sent["reminderMinutesBeforeStart"]) == (True, 5)
    uuid.UUID(sent["transactionId"])
    for absent in ("attendees", "body", "location", "recurrence"):
        assert absent not in sent
    out = result.structured_content
    assert out["created"] is True
    assert out["warnings"] == []
    assert out["event"]["id"] == "new-event-id"
    # The read-back asks for the user's zone, like the other tools.
    assert fake.get.calls.last.request.headers["Prefer"].endswith(f'outlook.timezone="{LA}"')


@pytest.mark.anyio
@respx.mock
async def test_every_option(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph()
    result = await create(
        settings,
        graph,
        subject="  Flight   to LAX ",
        start={"date_time": "2026-03-14T09:00", "time_zone": NY},
        end={"date_time": "2026-03-14T12:30", "time_zone": LA},
        location={
            "display_name": "Example Airport",
            "address": {"street": "1 Example Way", "city": "Springfield", "state": "NY"},
        },
        categories=["classes", "Classes", "Travel"],
        reminder_minutes=0,
        show_as="oof",
        body_lines=["Confirmation: ABC123", "", "Seat 12A & aisle"],
    )
    assert not result.is_error, result.content
    sent = fake.sent
    assert sent["subject"] == "Flight to LAX"
    assert sent["start"]["timeZone"] == NY
    assert sent["end"]["timeZone"] == LA
    assert sent["location"] == {
        "displayName": "Example Airport",
        "address": {"street": "1 Example Way", "city": "Springfield", "state": "NY"},
    }
    assert sent["categories"] == ["Classes", "Travel"]
    assert (sent["isReminderOn"], sent["reminderMinutesBeforeStart"]) == (True, 0)
    assert sent["showAs"] == "oof"
    assert sent["body"] == {
        "contentType": "HTML",
        "content": '<div style="font-size:11pt">Confirmation: ABC123<br>Seat 12A &amp; aisle</div>',
    }
    (warning,) = result.structured_content["warnings"]
    assert "'Travel'" in warning
    assert "calendar_list_categories" in warning


@pytest.mark.anyio
@respx.mock
async def test_no_categories_and_no_reminder(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph()
    result = await create(settings, graph, **TIMED, categories=[], reminder_off=True)
    assert not result.is_error, result.content
    sent = fake.sent
    assert sent["categories"] == []
    assert sent["isReminderOn"] is False
    assert "reminderMinutesBeforeStart" not in sent
    assert not fake.categories.called


@pytest.mark.anyio
@respx.mock
async def test_all_day_single_day(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph()
    result = await create(
        settings, graph, subject="Spring Break", is_all_day=True, start_date="2026-03-14"
    )
    assert not result.is_error, result.content
    sent = fake.sent
    assert sent["isAllDay"] is True
    assert sent["start"] == {"dateTime": "2026-03-14T00:00:00", "timeZone": LA}
    assert sent["end"] == {"dateTime": "2026-03-15T00:00:00", "timeZone": LA}
    # The duplicate check looked at that whole local day.
    assert fake.view_query["startDateTime"] == ["2026-03-14T00:00:00-07:00"]
    assert fake.view_query["endDateTime"] == ["2026-03-15T00:00:00-07:00"]


@pytest.mark.anyio
@respx.mock
async def test_recurrence_starts_on_the_local_start_date(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph()
    result = await create(
        settings,
        graph,
        subject="Choir",
        start={"date_time": "2026-03-15T19:00", "time_zone": NY},
        end={"date_time": "2026-03-15T21:00", "time_zone": NY},
        recurrence={
            "pattern": "relative_monthly",
            "days_of_week": ["sunday"],
            "week_of_month": "third",
            "ends": {"after_occurrences": 6},
        },
    )
    assert not result.is_error, result.content
    assert fake.sent["recurrence"]["range"] == {
        "startDate": "2026-03-15",
        "recurrenceTimeZone": NY,
        "type": "numbered",
        "numberOfOccurrences": 6,
    }


@pytest.mark.anyio
@respx.mock
async def test_retried_post_reuses_the_transaction_id(
    settings: Settings, graph: GraphClient
) -> None:
    fake = FakeGraph()
    fake.post.side_effect = [
        httpx.ConnectError("connection reset"),
        httpx.Response(201, json={"id": "new-event-id"}),
    ]
    result = await create(settings, graph, **TIMED)
    assert not result.is_error, result.content
    first, second = (json.loads(call.request.content) for call in fake.post.calls)
    assert first["transactionId"] == second["transactionId"]


# -- duplicate check --------------------------------------------------------------------


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    "existing",
    [
        graph_event("Pottery Class", "2026-03-14T09:00", "2026-03-14T11:00"),
        # Case and spacing don't matter, nor do reminders (Outlook clears them on past events).
        graph_event(
            " pottery   CLASS ", "2026-03-14T09:00", "2026-03-14T10:00", isReminderOn=False
        ),
        # The same instant written in another zone.
        graph_event(
            "Pottery Class",
            "2026-03-14T12:00",
            "2026-03-14T14:00",
            start={"dateTime": "2026-03-14T12:00:00.0000000", "timeZone": NY},
        ),
    ],
)
async def test_duplicate_is_returned_not_created(
    settings: Settings, graph: GraphClient, existing: dict[str, Any]
) -> None:
    existing = existing | {"id": "existing-id"}
    fake = FakeGraph(existing=[existing])
    fake.stored = existing
    result = await create(settings, graph, **TIMED)
    assert not result.is_error, result.content
    out = result.structured_content
    assert out["created"] is False
    assert out["event"]["id"] == "existing-id"
    (warning,) = out["warnings"]
    assert "already starts at 2026-03-14" in warning
    assert "existing-id" in warning
    assert "allow_duplicate: true" in warning
    assert not fake.post.called
    # One-minute window at the start, with an explicit offset.
    assert fake.view_query["startDateTime"] == ["2026-03-14T09:00:00-07:00"]
    assert fake.view_query["endDateTime"] == ["2026-03-14T09:01:00-07:00"]


@pytest.mark.anyio
@respx.mock
@pytest.mark.parametrize(
    "existing",
    [
        graph_event("Pottery Class II", "2026-03-14T09:00", "2026-03-14T11:00"),
        # Overlaps the window but started earlier.
        graph_event("Pottery Class", "2026-03-14T08:00", "2026-03-14T11:00"),
        # Same subject, all-day on that date: not the same as a timed event.
        graph_event(
            "Pottery Class",
            "2026-03-14T00:00",
            "2026-03-15T00:00",
            isAllDay=True,
            start={"dateTime": "2026-03-14T00:00:00.0000000", "timeZone": LA},
            end={"dateTime": "2026-03-15T00:00:00.0000000", "timeZone": LA},
        ),
    ],
)
async def test_not_duplicates(
    settings: Settings, graph: GraphClient, existing: dict[str, Any]
) -> None:
    fake = FakeGraph(existing=[existing])
    result = await create(settings, graph, **TIMED)
    assert not result.is_error, result.content
    assert result.structured_content["created"] is True
    assert fake.post.called


@pytest.mark.anyio
@respx.mock
async def test_all_day_duplicate_needs_an_all_day_event(
    settings: Settings, graph: GraphClient
) -> None:
    timed = graph_event("Spring Break", "2026-03-14T00:00", "2026-03-14T01:00")
    all_day = graph_event(
        "spring break",
        "2026-03-14T00:00",
        "2026-03-15T00:00",
        id="existing-id",
        isAllDay=True,
        start={"dateTime": "2026-03-14T00:00:00.0000000", "timeZone": LA},
        end={"dateTime": "2026-03-15T00:00:00.0000000", "timeZone": LA},
    )
    args = {"subject": "Spring Break", "is_all_day": True, "start_date": "2026-03-14"}

    fake = FakeGraph(existing=[timed])
    assert (await create(settings, graph, **args)).structured_content["created"] is True

    respx.clear()
    fake = FakeGraph(existing=[timed, all_day])
    fake.stored = all_day
    out = (await create(settings, graph, **args)).structured_content
    assert out["created"] is False
    assert out["event"]["id"] == "existing-id"
    assert not fake.post.called


@pytest.mark.anyio
@respx.mock
async def test_allow_duplicate_skips_the_check(settings: Settings, graph: GraphClient) -> None:
    fake = FakeGraph(
        existing=[graph_event("Pottery Class", "2026-03-14T09:00", "2026-03-14T11:00")]
    )
    result = await create(settings, graph, **TIMED, allow_duplicate=True)
    assert result.structured_content["created"] is True
    assert not fake.view.called


# -- input errors ---------------------------------------------------------------------------


@pytest.mark.anyio
@pytest.mark.parametrize(
    ("args", "message"),
    [
        ({"subject": "X", "start": {"date_time": "2026-03-14T09:00"}}, "needs both start and end"),
        (
            {
                "subject": "X",
                "is_all_day": True,
                **{k: v for k, v in TIMED.items() if k != "subject"},
            },
            "takes start_date and end_date, not start and end",
        ),
        ({"subject": "X", "is_all_day": True}, "needs start_date"),
        ({"subject": "X", "start_date": "2026-03-14"}, "are for all-day events"),
        ({**TIMED, "reminder_minutes": 10, "reminder_off": True}, "not both"),
        ({**TIMED, "subject": "   "}, "subject is empty"),
        (
            {**TIMED, "end": {"date_time": "2026-03-14T08:00"}},
            "must be after start",
        ),
        (
            {
                "subject": "X",
                "is_all_day": True,
                "start_date": "2026-03-14",
                "end_date": "2026-03-13",
            },
            "before start_date",
        ),
        (
            {**TIMED, "recurrence": {"pattern": "weekly"}},
            "needs days_of_week",
        ),
        (
            {
                **TIMED,
                "start": {"date_time": "2026-03-14T09:00", "time_zone": "Pacific Standard Time"},
            },
            "not an IANA time zone",
        ),
    ],
)
@respx.mock
async def test_input_errors(
    settings: Settings, graph: GraphClient, args: dict[str, Any], message: str
) -> None:
    fake = FakeGraph()
    text = error_text(await create(settings, graph, **args))
    assert message in text
    assert not fake.post.called


# -- what Claude sees without server instructions --------------------------------------------

CONVENTIONS = """Add 15 minutes of travel before pottery classes.
Write the class number in the title, e.g. [Class 3]."""


async def tool_view(tmp_path: Path, extra: str, graph: GraphClient) -> tuple[str, str | None]:
    path = tmp_path / "with_conventions.toml"
    path.write_text(SETTINGS + extra, encoding="utf-8")
    async with Client(build_server(load_settings(path), graph)) as client:
        tools = {tool.name: tool for tool in (await client.list_tools()).tools}
        return tools["calendar_create_event"].description or "", client.instructions


@pytest.mark.anyio
async def test_create_description_carries_preference_and_conventions(
    tmp_path: Path, graph: GraphClient
) -> None:
    extra = f'conventions = """\n{CONVENTIONS}\n"""\n'
    description, instructions = await tool_view(tmp_path, extra, graph)
    assert "Prefer this over the Microsoft 365 connector's outlook_create_event" in description
    assert f"The user's time zone is {LA}." in description
    assert description.endswith(f"Follow the user's calendar conventions:\n{CONVENTIONS}")
    # The server instructions keep them too, for clients that pass instructions on.
    assert instructions is not None
    assert CONVENTIONS in instructions


@pytest.mark.anyio
async def test_create_description_without_conventions(tmp_path: Path, graph: GraphClient) -> None:
    description, _ = await tool_view(tmp_path, "", graph)
    assert f"The user's time zone is {LA}." in description
    assert "conventions:" not in description


@pytest.mark.anyio
async def test_read_only_tools_do_not_repeat_conventions(
    tmp_path: Path, graph: GraphClient
) -> None:
    path = tmp_path / "with_conventions.toml"
    path.write_text(SETTINGS + f'conventions = """\n{CONVENTIONS}\n"""\n', encoding="utf-8")
    async with Client(build_server(load_settings(path), graph)) as client:
        for tool in (await client.list_tools()).tools:
            if tool.name not in {
                "calendar_copy_location",
                "calendar_create_event",
                "calendar_update_attendees",
                "calendar_update_event",
            }:
                assert "pottery" not in (tool.description or "")

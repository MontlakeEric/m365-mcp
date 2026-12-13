"""Live smoke test of the calendar tools. Run by hand, never by pytest.

    uv run python scripts/smoke.py            # run every check, then clean up
    uv run python scripts/smoke.py cleanup    # only delete leftover smoke events

Run it from the project folder, signed in (`m365-mcp login`), with
M365_MCP_SETTINGS set or settings.local.toml in the current directory.

It calls the real tools in-process through the MCP SDK's client, the way
Claude does, against your real mailbox. Every event it creates is titled
"[m365-mcp smoke] ..." in SMOKE_MONTH, far in the future, shown as free with
no reminder and no attendees. It never calls calendar_update_attendees, so
nobody is ever emailed. It deletes only the events it created (by id), then
reads the calendar back to confirm they're gone.

Output is check names with PASS or FAIL and counts, never your events'
contents. It exits with status 1 if any check fails.
"""

import asyncio
import logging
import sys
from typing import Any
from urllib.parse import quote

from mcp import Client

from m365_mcp.auth import Authenticator, scopes_for_modules
from m365_mcp.graph import GraphClient, GraphError
from m365_mcp.modules.calendar.settings import load_calendar_settings
from m365_mcp.server import build_server
from m365_mcp.settings import Settings, load_settings

PREFIX = "[m365-mcp smoke]"
# March 2027: far out, and clear of the earlier steps' test dates (January).
WINDOW = ("2027-03-01", "2027-03-31")
SINGLE_DAY = "2027-03-03"  # a Wednesday
PLACEHOLDER_DAY = "2027-03-04"
SERIES_DAYS = ("2027-03-10", "2027-03-17", "2027-03-24")  # weekly on Wednesdays
MOVED_TO = "2027-03-18"

# Made-up place; Graph doesn't geocode, so it never has to exist.
PLACE = {
    "display_name": "Example Smoke Hall",
    "address": {
        "street": "1 Example Way",
        "city": "Springfield",
        "state": "CA",
        "postal_code": "90000",
        "country_or_region": "United States",
    },
}
QUIET = {"show_as": "free", "reminder_off": True}


def at(day: str, hour: int, minute: int = 0) -> dict[str, str]:
    """An EventTime in the settings' zone (time_zone omitted)."""
    return {"date_time": f"{day}T{hour:02d}:{minute:02d}"}


class Smoke:
    def __init__(self, client: Client, graph: GraphClient, settings: Settings) -> None:
        self.client = client
        self.graph = graph
        self.settings = settings
        self.created: list[str] = []  # ids of events (or series masters) made here
        self.passed = 0
        self.failed = 0

    # -- helpers ------------------------------------------------------------------

    async def call(self, tool: str, **args: Any) -> tuple[bool, Any]:
        """(True, structured result) or (False, error text)."""
        assert tool != "calendar_update_attendees", "the smoke test never invites anyone"
        result = await self.client.call_tool(tool, args)
        if result.is_error:
            return False, result.content[0].text if result.content else ""
        return True, result.structured_content

    async def must(self, tool: str, **args: Any) -> Any:
        ok, data = await self.call(tool, **args)
        if not ok:
            raise SmokeError(f"{tool} failed: {data}")
        return data

    def check(self, name: str, condition: bool, detail: str = "") -> bool:
        if condition:
            self.passed += 1
            print(f"PASS  {name}")
        else:
            self.failed += 1
            print(f"FAIL  {name}" + (f" ({detail})" if detail else ""))
        return condition

    async def smoke_events(self, text: str = PREFIX) -> list[dict[str, Any]]:
        data = await self.must(
            "calendar_search_events",
            start_date=WINDOW[0],
            end_date=WINDOW[1],
            text=text,
            limit=200,
        )
        return [e for e in data["events"] if e["subject"].startswith(PREFIX)]

    async def create(self, **args: Any) -> dict[str, Any]:
        data = await self.must("calendar_create_event", **QUIET, **args)
        if data["created"]:
            self.created.append(data["event"]["id"])
        return data

    # -- checks -------------------------------------------------------------------

    async def preflight(self) -> None:
        leftovers = await self.smoke_events()
        if leftovers:
            raise SmokeError(
                f"{len(leftovers)} '{PREFIX}' event(s) already in {WINDOW[0]}..{WINDOW[1]}. "
                "Run `uv run python scripts/smoke.py cleanup` first."
            )
        self.check("preflight: no leftover smoke events", True)

    async def create_single(self) -> dict[str, Any]:
        data = await self.create(
            subject=f"{PREFIX} A location source",
            start=at(SINGLE_DAY, 9),
            end=at(SINGLE_DAY, 10),
            location=PLACE,
            body_lines=["Smoke test event.", "", "Safe to delete."],
        )
        event = await self.must("calendar_get_event", event_id=data["event"]["id"])
        defaults = {c.casefold() for c in load_calendar_settings(self.settings).default_categories}
        self.check("create: created", data["created"] is True)
        self.check(
            "create: read back time, show-as, no reminder, no attendees",
            event["start"]["date_time"] == f"{SINGLE_DAY}T09:00"
            and event["end"]["date_time"] == f"{SINGLE_DAY}T10:00"
            and event["show_as"] == "free"
            and event["reminder_minutes"] is None
            and event["attendee_count"] == 0
            and event["type"] == "single",
        )
        self.check(
            "create: location has the address (structured)",
            bool(event["location"])
            and event["location"]["is_structured"]
            and event["location"]["address"]["street"] == PLACE["address"]["street"],
        )
        self.check(
            "create: default categories applied",
            {c.casefold() for c in event["categories"]} == defaults,
            f"{len(event['categories'])} categories, {len(defaults)} expected",
        )
        self.check("create: body rendered", "Safe to delete." in event["body_html"])

        again = await self.must(
            "calendar_create_event",
            **QUIET,
            subject=f"{PREFIX} A location source",
            start=at(SINGLE_DAY, 9),
            end=at(SINGLE_DAY, 10),
        )
        if again["created"]:  # shouldn't happen; still clean it up
            self.created.append(again["event"]["id"])
        self.check(
            "create: duplicate refused, existing event returned",
            again["created"] is False and again["event"]["id"] == event["id"],
        )
        return event

    async def all_day_to_timed(self) -> dict[str, Any]:
        data = await self.create(
            subject=f"{PREFIX} B placeholder",
            is_all_day=True,
            start_date=PLACEHOLDER_DAY,
            end_date=PLACEHOLDER_DAY,
        )
        placeholder = data["event"]
        self.check(
            "update: all-day placeholder created",
            placeholder["is_all_day"] is True
            and placeholder["start"]["date_time"] == PLACEHOLDER_DAY,
        )
        result = await self.must(
            "calendar_update_event",
            event_id=placeholder["id"],
            start=at(PLACEHOLDER_DAY, 13),
            end=at(PLACEHOLDER_DAY, 14, 30),
        )
        event = await self.must("calendar_get_event", event_id=placeholder["id"])
        self.check(
            "update: all-day -> timed, read back",
            result["scope"] == "event"
            and result["changed"] == ["time"]
            and event["is_all_day"] is False
            and event["start"]["date_time"] == f"{PLACEHOLDER_DAY}T13:00"
            and event["end"]["date_time"] == f"{PLACEHOLDER_DAY}T14:30",
        )
        return event

    async def copy_location(self, source: dict[str, Any], target: dict[str, Any]) -> None:
        result = await self.must(
            "calendar_copy_location",
            source_event_id=source["id"],
            target_event_id=target["id"],
        )
        after = await self.must("calendar_get_event", event_id=target["id"])
        self.check(
            "copy_location: copied, target matches source",
            result["copied"] is True and after["location"] == source["location"],
        )
        again = await self.must(
            "calendar_copy_location",
            source_event_id=source["id"],
            target_event_id=target["id"],
        )
        self.check("copy_location: repeat writes nothing", again["copied"] is False)
        unchanged = await self.must("calendar_get_event", event_id=source["id"])
        self.check("copy_location: source unchanged", unchanged["location"] == source["location"])

    async def series(self) -> None:
        data = await self.create(
            subject=f"{PREFIX} C series",
            start=at(SERIES_DAYS[0], 9),
            end=at(SERIES_DAYS[0], 10),
            recurrence={
                "pattern": "weekly",
                "days_of_week": ["wednesday"],
                "ends": {"after_occurrences": len(SERIES_DAYS)},
            },
        )
        master_id = data["event"]["id"]
        self.check("series: created as a series master", data["event"]["type"] == "series_master")

        occurrences = await self.series_events()
        self.check(
            "series: occurrences on the expected dates",
            [e["start"]["date_time"] for e in occurrences]
            == [f"{day}T09:00" for day in SERIES_DAYS]
            and all(e["series_master_id"] == master_id for e in occurrences),
            f"{len(occurrences)} found",
        )
        if len(occurrences) != len(SERIES_DAYS):
            return

        # One occurrence: move it and change its show-as.
        second = occurrences[1]
        result = await self.must(
            "calendar_update_event",
            event_id=second["id"],
            start=at(MOVED_TO, 10),
            end=at(MOVED_TO, 11),
            show_as="tentative",
        )
        after = await self.series_events()
        moved = [e for e in after if e["id"] == second["id"]]
        others = [e for e in after if e["id"] != second["id"]]
        self.check(
            "update one occurrence: only it changed, and became an exception",
            result["scope"] == "occurrence"
            and len(moved) == 1
            and moved[0]["type"] == "exception"
            and moved[0]["start"]["date_time"] == f"{MOVED_TO}T10:00"
            and moved[0]["show_as"] == "tentative"
            and [e["start"]["date_time"] for e in others]
            == [f"{SERIES_DAYS[0]}T09:00", f"{SERIES_DAYS[2]}T09:00"]
            and all(e["type"] == "occurrence" and e["show_as"] == "free" for e in others),
        )

        # Series time change: refused while an occurrence has its own changes.
        ok, text = await self.call(
            "calendar_update_event",
            event_id=master_id,
            start=at(SERIES_DAYS[0], 8),
            end=at(SERIES_DAYS[0], 9),
        )
        self.check(
            "series guard: time change refused without reset_exceptions",
            not ok and "reset_exceptions" in text and "Nothing was changed" in text,
        )
        self.check(
            "series guard: nothing changed (read back)",
            await self.series_events() == after,
        )

        result = await self.must(
            "calendar_update_event",
            event_id=master_id,
            start=at(SERIES_DAYS[0], 8),
            end=at(SERIES_DAYS[0], 9),
            reset_exceptions=True,
        )
        reset = await self.series_events()
        self.check(
            "series guard: with reset_exceptions, every occurrence moves and resets",
            result["scope"] == "series"
            and len(result["warnings"]) >= 1
            and [e["start"]["date_time"] for e in reset] == [f"{day}T08:00" for day in SERIES_DAYS]
            and all(e["type"] == "occurrence" and e["show_as"] == "free" for e in reset),
            f"{len(reset)} occurrences",
        )

    async def series_events(self) -> list[dict[str, Any]]:
        return await self.smoke_events(f"{PREFIX} C series")

    # -- cleanup ------------------------------------------------------------------

    async def delete_created(self) -> None:
        for event_id in self.created:
            try:
                self.graph.delete(f"/me/events/{quote(event_id, safe='')}")
            except GraphError as exc:
                print(f"      delete failed: {exc.code}")
        gone = 0
        for event_id in self.created:
            ok, text = await self.call("calendar_get_event", event_id=event_id)
            gone += not ok and "No event with id" in text
        self.check(
            "cleanup: every created event reads back as deleted",
            gone == len(self.created),
            f"{gone} of {len(self.created)}",
        )
        left = await self.smoke_events()
        self.check("cleanup: no smoke events left in the window", not left, f"{len(left)} left")


class SmokeError(Exception):
    pass


async def run(cleanup_only: bool) -> int:
    settings = load_settings()
    auth = Authenticator(
        settings.auth,
        scopes_for_modules(settings.modules.enabled),
        cache_path=settings.paths.token_cache,
    )
    with GraphClient(auth.token) as graph:
        async with Client(build_server(settings, graph)) as client:
            smoke = Smoke(client, graph, settings)
            if cleanup_only:
                await cleanup_leftovers(smoke)
                return 0 if smoke.failed == 0 else 1
            try:
                await smoke.preflight()
                source = await smoke.create_single()
                target = await smoke.all_day_to_timed()
                await smoke.copy_location(source, target)
                await smoke.series()
            except SmokeError as exc:
                smoke.check("run", False, str(exc))
            finally:
                await smoke.delete_created()
            print(f"\n{smoke.passed} passed, {smoke.failed} failed")
            return 0 if smoke.failed == 0 else 1


async def cleanup_leftovers(smoke: Smoke) -> None:
    """Delete smoke events left by an interrupted run (series by their master)."""
    events = await smoke.smoke_events()
    smoke.created = sorted({e["series_master_id"] or e["id"] for e in events})
    print(f"found {len(events)} smoke event(s) in {len(smoke.created)} item(s)")
    await smoke.delete_created()


def main() -> None:
    # Configure logging before the server does (MCPServer calls basicConfig),
    # so request lines with URLs and query strings aren't printed.
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
    for name in ("httpx", "httpcore", "msal", "mcp"):
        logging.getLogger(name).setLevel(logging.WARNING)
    args = sys.argv[1:]
    if args not in ([], ["cleanup"]):
        sys.exit(__doc__)
    sys.exit(asyncio.run(run(cleanup_only=args == ["cleanup"])))


if __name__ == "__main__":
    main()

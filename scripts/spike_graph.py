# ruff: noqa: E501  (throwaway spike script)
"""Step 6 Graph spike: confirm undocumented Graph behaviour against test events.

Throwaway, run by hand, never by pytest. Every event it creates is titled
"[m365-mcp spike] ..." on SPIKE_DAY, with no attendees (nobody is emailed),
reminders off and shown as free. `cleanup` deletes them.

    uv run python scripts/spike_graph.py idcheck     # create one event, print its id
    uv run python scripts/spike_graph.py allday      # all-day -> timed PATCH
    uv run python scripts/spike_graph.py timezones   # IANA names in events and Prefer
    uv run python scripts/spike_graph.py location [SOURCE_EVENT_ID]
    uv run python scripts/spike_graph.py copy2       # copy "location source", diff
    uv run python scripts/spike_graph.py addressonly
    uv run python scripts/spike_graph.py paging
    uv run python scripts/spike_graph.py cleanup

Prints Graph's responses for the test events only. For your real events it
prints counts, never contents (except `location`, which copies the location
of the source event you name).
"""

import json
import sys
from collections.abc import Callable
from typing import Any

from m365_mcp.auth import Authenticator, scopes_for_modules
from m365_mcp.graph import GraphClient, GraphError
from m365_mcp.settings import load_settings

PREFIX = "[m365-mcp spike]"
SPIKE_DAY = "2027-01-20"  # a Wednesday, far enough out to be out of the way
NEXT_DAY = "2027-01-21"
WINDOWS_ZONE = "Pacific Standard Time"
IANA_ZONE = "America/Los_Angeles"

QUIET = {"isReminderOn": False, "showAs": "free"}


def connect(prefer_time_zone: str | None = None) -> GraphClient:
    settings = load_settings()
    auth = Authenticator(
        settings.auth,
        scopes_for_modules(settings.modules.enabled),
        cache_path=settings.paths.token_cache,
    )
    return GraphClient(auth.token, prefer_time_zone=prefer_time_zone)


def show(label: str, data: Any) -> None:
    print(f"\n== {label}")
    print(json.dumps(data, indent=2, ensure_ascii=False))


def pick(event: dict[str, Any], *keys: str) -> dict[str, Any]:
    return {key: event.get(key) for key in keys}


def attempt(label: str, call: Callable[[], Any]) -> Any:
    try:
        result = call()
    except GraphError as exc:
        print(f"\n== {label}: FAILED\n{exc}")
        return None
    print(f"\n== {label}: OK")
    return result


def timed(hour: int, zone: str = WINDOWS_ZONE, day: str = SPIKE_DAY) -> dict[str, str]:
    return {"dateTime": f"{day}T{hour:02d}:00:00", "timeZone": zone}


def create(graph: GraphClient, subject: str, **fields: Any) -> dict[str, Any]:
    return graph.post("/me/events", {"subject": f"{PREFIX} {subject}", **QUIET, **fields})


# -- checks ---------------------------------------------------------------------


def idcheck() -> None:
    with connect() as graph:
        event = create(graph, "id check", start=timed(9), end=timed(10))
        show("created", pick(event, "id", "subject", "start", "end"))
        print(f"\nID for the connector check:\n{event['id']}")


def allday() -> None:
    times = ("subject", "isAllDay", "start", "end")
    with connect() as graph:

        def fresh(name: str) -> dict[str, Any]:
            return create(
                graph,
                name,
                isAllDay=True,
                start={"dateTime": f"{SPIKE_DAY}T00:00:00", "timeZone": WINDOWS_ZONE},
                end={"dateTime": f"{NEXT_DAY}T00:00:00", "timeZone": WINDOWS_ZONE},
            )

        # A: isAllDay false + start + end in one PATCH (what update_event will send).
        a = fresh("all-day A")
        attempt(
            "A: PATCH isAllDay=false + start + end together",
            lambda: graph.patch(
                f"/me/events/{a['id']}",
                {"isAllDay": False, "start": timed(9), "end": timed(10)},
            ),
        )
        show("A after", pick(graph.get(f"/me/events/{a['id']}"), *times))

        # B: isAllDay false alone (expected to fail: midnight-to-midnight stays).
        b = fresh("all-day B")
        attempt(
            "B: PATCH isAllDay=false only",
            lambda: graph.patch(f"/me/events/{b['id']}", {"isAllDay": False}),
        )
        show("B after", pick(graph.get(f"/me/events/{b['id']}"), *times))

        # C: new start + end only, isAllDay left true (expected to fail).
        c = fresh("all-day C")
        attempt(
            "C: PATCH start + end only, isAllDay still true",
            lambda: graph.patch(f"/me/events/{c['id']}", {"start": timed(9), "end": timed(10)}),
        )
        show("C after", pick(graph.get(f"/me/events/{c['id']}"), *times))

        # D: timed -> all-day, the other direction.
        d = create(graph, "timed D", start=timed(9), end=timed(10))
        attempt(
            "D: PATCH timed -> all-day (isAllDay + midnight start/end)",
            lambda: graph.patch(
                f"/me/events/{d['id']}",
                {
                    "isAllDay": True,
                    "start": {"dateTime": f"{SPIKE_DAY}T00:00:00", "timeZone": WINDOWS_ZONE},
                    "end": {"dateTime": f"{NEXT_DAY}T00:00:00", "timeZone": WINDOWS_ZONE},
                },
            ),
        )
        show("D after", pick(graph.get(f"/me/events/{d['id']}"), *times))


def timezones() -> None:
    with connect() as graph:
        event = attempt(
            f"create with IANA zone {IANA_ZONE!r} in start/end",
            lambda: create(graph, "IANA zone", start=timed(9, IANA_ZONE), end=timed(10, IANA_ZONE)),
        )
        if event:
            show("as returned by the POST", pick(event, "start", "end", "originalStartTimeZone"))
            stored = graph.get(f"/me/events/{event['id']}")
            show(
                "GET without Prefer timezone", pick(stored, "start", "end", "originalStartTimeZone")
            )

        zones = attempt(
            "supportedTimeZones(TimeZoneStandard=microsoft.graph.timeZoneStandard'Iana')",
            lambda: graph.get(
                "/me/outlook/supportedTimeZones(TimeZoneStandard=microsoft.graph.timeZoneStandard'Iana')"
            ),
        )
        if zones:
            values = zones.get("value", [])
            match = [z for z in values if z.get("alias") == IANA_ZONE]
            print(f"{len(values)} IANA zones; {IANA_ZONE}: {match}")
        windows = attempt(
            "supportedTimeZones (Windows standard, default)",
            lambda: graph.get("/me/outlook/supportedTimeZones"),
        )
        if windows:
            values = windows.get("value", [])
            match = [z for z in values if z.get("alias") == WINDOWS_ZONE]
            print(f"{len(values)} Windows zones; {WINDOWS_ZONE}: {match}")

    for zone in (IANA_ZONE, WINDOWS_ZONE):
        with connect(prefer_time_zone=zone) as graph:
            got = attempt(
                f"calendarView with Prefer outlook.timezone={zone!r}",
                lambda graph=graph: graph.get(
                    "/me/calendarView",
                    {
                        "startDateTime": f"{SPIKE_DAY}T00:00:00-08:00",
                        "endDateTime": f"{NEXT_DAY}T00:00:00-08:00",
                        "$select": "subject,start,end",
                    },
                ),
            )
            if got:
                spike = [e for e in got.get("value", []) if e["subject"].startswith(PREFIX)]
                show(
                    f"spike events seen with Prefer {zone!r}",
                    [pick(e, "subject", "start") for e in spike[:2]],
                )


def location(source_id: str | None) -> None:
    with connect() as graph:
        if source_id:
            source = graph.get(f"/me/events/{source_id}", {"$select": "location"})
            copied = source["location"]
            show("source location (copied as-is)", copied)
            made = create(graph, "location copied", start=timed(11), end=timed(12), location=copied)
            show("copied: stored location", graph.get(f"/me/events/{made['id']}")["location"])

        typed = {
            "displayName": "Seattle Central Library",
            "address": {
                "street": "1000 4th Ave",
                "city": "Seattle",
                "state": "WA",
                "postalCode": "98104",
                "countryOrRegion": "United States",
            },
            "coordinates": {"latitude": 47.6067, "longitude": -122.3325},
        }
        made = create(graph, "location typed", start=timed(13), end=timed(14), location=typed)
        show("typed: stored location", graph.get(f"/me/events/{made['id']}")["location"])
        print("\nNow open these events in Outlook and check whether each shows a map pin.")


def find_spike_event(graph: GraphClient, subject: str) -> dict[str, Any]:
    """The spike-day event with exactly this subject."""
    found = graph.get_all(
        "/me/calendarView",
        {
            "startDateTime": f"{SPIKE_DAY}T00:00:00-08:00",
            "endDateTime": f"{NEXT_DAY}T00:00:00-08:00",
            "$select": "id,subject",
        },
    ).items
    matches = [e for e in found if e["subject"] == subject]
    if len(matches) != 1:
        sys.exit(f"expected one event titled {subject!r} on {SPIKE_DAY}, found {len(matches)}")
    return matches[0]


def diff(a: Any, b: Any, path: str = "location") -> list[str]:
    """Differences between two JSON values, one line per differing leaf."""
    if isinstance(a, dict) and isinstance(b, dict):
        lines: list[str] = []
        for key in sorted(set(a) | set(b)):
            lines += diff(a.get(key, "<missing>"), b.get(key, "<missing>"), f"{path}.{key}")
        return lines
    return [] if a == b else [f"{path}: {a!r} -> {b!r}"]


def copy2() -> None:
    """Copy the location of the event you resolved in Outlook, then diff."""
    with connect() as graph:
        source = find_spike_event(graph, f"{PREFIX} location source")
        before = graph.get(f"/me/events/{source['id']}", {"$select": "location,locations"})
        made = create(
            graph, "location copied 2", start=timed(15), end=timed(16), location=before["location"]
        )
        after = graph.get(f"/me/events/{made['id']}", {"$select": "location,locations"})
        show("source: location", before["location"])
        show("source: locations", before["locations"])
        show("copy: location", after["location"])
        show("copy: locations", after["locations"])
        changes = diff(before["location"], after["location"])
        changes += diff(before["locations"], after["locations"], "locations")
        print("\n== diff (source -> copy)")
        print("\n".join(changes) if changes else "identical")


def address_only() -> None:
    """The typed library location again, without coordinates."""
    typed = {
        "displayName": "Seattle Central Library",
        "address": {
            "street": "1000 4th Ave",
            "city": "Seattle",
            "state": "WA",
            "postalCode": "98104",
            "countryOrRegion": "United States",
        },
    }
    with connect() as graph:
        made = create(
            graph, "location address only", start=timed(16), end=timed(17), location=typed
        )
        show("address only: stored location", graph.get(f"/me/events/{made['id']}")["location"])


def paging() -> None:
    with connect() as graph:
        page = graph.get(
            "/me/calendarView",
            {
                "startDateTime": "2026-01-01T00:00:00Z",
                "endDateTime": "2027-01-01T00:00:00Z",
                "$select": "id",
                "$top": "5",
            },
        )
        link = page.get("@odata.nextLink", "")
        print(f"first page: {len(page.get('value', []))} items; nextLink: {bool(link)}")
        if link:
            print(
                f"nextLink carries: {sorted(k.split('=')[0] for k in link.split('?', 1)[1].split('&'))}"
            )
        everything = graph.get_all(
            "/me/calendarView",
            {
                "startDateTime": "2026-01-01T00:00:00Z",
                "endDateTime": "2027-01-01T00:00:00Z",
                "$select": "id",
                "$top": "50",
            },
            max_pages=100,
        )
        print(
            f"get_all with $top=50: {len(everything.items)} items, truncated={everything.truncated}"
        )
        default = graph.get(
            "/me/calendarView",
            {
                "startDateTime": "2026-01-01T00:00:00Z",
                "endDateTime": "2027-01-01T00:00:00Z",
                "$select": "id",
            },
        )
        print(f"no $top: first page has {len(default.get('value', []))} items")


def cleanup() -> None:
    with connect() as graph:
        found = graph.get_all(
            "/me/calendarView",
            {
                "startDateTime": f"{SPIKE_DAY}T00:00:00Z",
                "endDateTime": "2027-01-23T00:00:00Z",
                "$select": "id,subject",
            },
        ).items
        for event in found:
            if event["subject"].startswith(PREFIX):
                graph.delete(f"/me/events/{event['id']}")
                print(f"deleted: {event['subject']}")


def main() -> None:
    command, *rest = sys.argv[1:] or ["help"]
    commands: dict[str, Callable[[], None]] = {
        "idcheck": idcheck,
        "allday": allday,
        "timezones": timezones,
        "location": lambda: location(rest[0] if rest else None),
        "copy2": copy2,
        "addressonly": address_only,
        "paging": paging,
        "cleanup": cleanup,
    }
    if command not in commands:
        print(__doc__)
        sys.exit(2)
    commands[command]()


if __name__ == "__main__":
    main()

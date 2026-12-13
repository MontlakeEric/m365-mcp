"""Graph calls for the calendar tools. Knows nothing about MCP.

Functions take a :class:`GraphClient` that already asks for times in the
user's zone (``Prefer: outlook.timezone``), so returned times are local.
"""

from datetime import date, datetime, timedelta
from typing import Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

from m365_mcp.graph import GraphClient, GraphError
from m365_mcp.modules.calendar.convert import detail_from_graph, summary_from_graph
from m365_mcp.modules.calendar.models import Category, EventDetail, EventSummary

MAX_SEARCH_DAYS = 731  # two years, inclusive of a leap day
PAGE_SIZE = 100  # calendarView defaults to 10; ~700 events/year here (graph-notes)

SUMMARY_FIELDS = (
    "id,subject,start,end,isAllDay,location,categories,isReminderOn,"
    "reminderMinutesBeforeStart,showAs,type,seriesMasterId,attendees,webLink"
)
DETAIL_FIELDS = SUMMARY_FIELDS + ",body,recurrence,isOrganizer"

# Graph's answers for an id that isn't (or is no longer) on the calendar. A
# deleted event's immutable id gets 400 RequestBroker--ParseUri, not 404
# (docs/graph-notes.md).
_NOT_FOUND_CODES = frozenset(
    {"ErrorItemNotFound", "RequestBroker--ParseUri", "ErrorInvalidIdMalformed"}
)


class ServiceError(Exception):
    """A request Claude made that can't be done. ``str(error)`` is for Claude."""


# Graph's categoryColor values preset0..preset24, in order.
PRESET_COLORS = (
    "Red",
    "Orange",
    "Brown",
    "Yellow",
    "Green",
    "Teal",
    "Olive",
    "Blue",
    "Purple",
    "Cranberry",
    "Steel",
    "DarkSteel",
    "Gray",
    "DarkGray",
    "Black",
    "DarkRed",
    "DarkOrange",
    "DarkBrown",
    "DarkYellow",
    "DarkGreen",
    "DarkTeal",
    "DarkOlive",
    "DarkBlue",
    "DarkPurple",
    "DarkCranberry",
)


def color_name(value: str | None) -> str | None:
    """'preset7' -> 'Blue'; 'none' or anything unknown -> None (unknown ones as-is)."""
    if not value or value == "none":
        return None
    if value.startswith("preset") and value[6:].isdigit():
        index = int(value[6:])
        if index < len(PRESET_COLORS):
            return PRESET_COLORS[index]
    return value


def list_categories(graph: GraphClient) -> list[Category]:
    """The mailbox's master category list, sorted by name."""
    items: list[dict[str, Any]] = graph.get_all("/me/outlook/masterCategories").items
    categories = [
        Category(name=item["displayName"], color=color_name(item.get("color"))) for item in items
    ]
    return sorted(categories, key=lambda category: category.name.casefold())


def search_events(
    graph: GraphClient,
    *,
    start_date: date,
    end_date: date,
    time_zone: str,
    text: str | None = None,
    has_structured_location: bool | None = None,
    limit: int = 50,
) -> tuple[list[EventSummary], bool]:
    """Events overlapping ``start_date``..``end_date`` (inclusive, in ``time_zone``).

    Returns the first ``limit`` matches in start order, and whether there were
    more (or Graph's results were cut off).
    """
    if end_date < start_date:
        raise ServiceError(f"end_date {end_date} is before start_date {start_date}.")
    if (end_date - start_date).days + 1 > MAX_SEARCH_DAYS:
        raise ServiceError(
            f"The range {start_date} to {end_date} is longer than two years; search a "
            "shorter range."
        )
    zone = ZoneInfo(time_zone)
    window_start = datetime.combine(start_date, datetime.min.time(), zone)
    window_end = datetime.combine(end_date + timedelta(days=1), datetime.min.time(), zone)
    collection = graph.get_all(
        "/me/calendarView",
        {
            # Always with an offset: without one Graph reads the value as UTC.
            "startDateTime": window_start.isoformat(),
            "endDateTime": window_end.isoformat(),
            "$select": SUMMARY_FIELDS,
            "$top": str(PAGE_SIZE),
        },
    )
    events = [summary_from_graph(item) for item in collection.items]
    needle = " ".join(text.split()).casefold() if text and text.strip() else None
    matches = [
        event
        for event in events
        if (needle is None or needle in _searchable(event))
        and (
            has_structured_location is None
            or has_structured_location == bool(event.location and event.location.is_structured)
        )
    ]
    # All times are in one zone (the Prefer header), and a date sorts before
    # the same day's times, so the strings order correctly.
    matches.sort(key=lambda event: (event.start.date_time, event.subject.casefold()))
    return matches[:limit], collection.truncated or len(matches) > limit


def _searchable(event: EventSummary) -> str:
    location = event.location.display_name if event.location else ""
    return " ".join(f"{event.subject} {location}".split()).casefold()


def get_event(graph: GraphClient, event_id: str) -> EventDetail:
    """One event with body, recurrence and attendees."""
    return detail_from_graph(_get_raw_event(graph, event_id, DETAIL_FIELDS))


def _get_raw_event(graph: GraphClient, event_id: str, fields: str) -> dict[str, Any]:
    event_id = event_id.strip()
    if not event_id:
        raise ServiceError("event_id is empty.")
    try:
        return graph.get(f"/me/events/{quote(event_id, safe='')}", {"$select": fields})
    except GraphError as exc:
        if exc.code in _NOT_FOUND_CODES or exc.status == 404:
            raise ServiceError(
                f"No event with id {event_id!r} on your calendar. It may have been deleted, "
                "or the id may be incomplete; search again to get a current id."
            ) from exc
        raise

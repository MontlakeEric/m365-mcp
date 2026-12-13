"""Graph calls for the calendar tools. Knows nothing about MCP.

Functions take a :class:`GraphClient` that already asks for times in the
user's zone (``Prefer: outlook.timezone``), so returned times are local.
"""

import uuid
from datetime import date, datetime, timedelta
from typing import Any, Literal
from urllib.parse import quote
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from m365_mcp.graph import GraphClient, GraphError
from m365_mcp.modules.calendar.convert import (
    all_day_range,
    attendee_from_graph,
    detail_from_graph,
    location_from_graph,
    location_to_graph,
    merge_attendees,
    other_attendees,
    recurrence_to_graph,
    render_body,
    summary_from_graph,
    time_from_graph,
    timed_range,
)
from m365_mcp.modules.calendar.models import (
    AttendeesResult,
    AttendeeType,
    Category,
    CopyLocationResult,
    CreateResult,
    EventDetail,
    EventSummary,
    EventTimeOut,
    EventUpdate,
    NewEvent,
    UpdateResult,
    UpdateScope,
    local_date_time,
)
from m365_mcp.modules.calendar.settings import CalendarSettings, Invitee

MAX_SEARCH_DAYS = 731  # two years, inclusive of a leap day
PAGE_SIZE = 100  # calendarView defaults to 10; ~700 events/year here (graph-notes)

SUMMARY_FIELDS = (
    "id,subject,start,end,isAllDay,location,categories,isReminderOn,"
    "reminderMinutesBeforeStart,showAs,type,seriesMasterId,attendees,organizer,webLink"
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


# -- create -------------------------------------------------------------------------


def create_event(graph: GraphClient, settings: CalendarSettings, new: NewEvent) -> CreateResult:
    """Create an event, unless one with the same subject and start exists (see NewEvent)."""
    if not new.allow_duplicate and (existing := find_duplicate(graph, settings, new)):
        when = (
            existing.start.date_time
            if existing.is_all_day
            else existing.start.date_time.replace("T", " ")
        )
        warning = (
            f"An event {existing.subject!r} already starts at {when} "
            f"{existing.start.time_zone} (id {existing.id}). Nothing was created. Pass "
            "allow_duplicate: true to create another."
        )
        detail = get_event(graph, existing.id)
        return CreateResult(created=False, event=detail, warnings=[warning])

    warnings: list[str] = []
    names = new.categories if new.categories is not None else settings.default_categories
    categories, unknown = check_categories(graph, names) if names else ([], [])
    if unknown:
        warnings.append(
            "Not in your Outlook category list, so shown without a color: "
            + ", ".join(repr(name) for name in unknown)
            + ". Use calendar_list_categories for the exact names."
        )

    body = build_create_body(settings, new, categories)
    created = graph.post("/me/events", body, idempotent=True)
    # Read it back so times come in the user's zone, like every other tool.
    detail = get_event(graph, created["id"])
    return CreateResult(created=True, event=detail, warnings=warnings)


def build_create_body(
    settings: CalendarSettings, new: NewEvent, categories: list[str]
) -> dict[str, Any]:
    """The POST /me/events body. A fresh transactionId per call; graph.py reuses it on retry."""
    if new.is_all_day:
        assert new.start_date is not None  # NewEvent guarantees it
        zone = settings.time_zone
        first_day = new.start_date
        start, end = all_day_range(new.start_date, new.end_date or new.start_date, zone)
    else:
        assert new.start is not None and new.end is not None
        zone = new.start.time_zone or settings.time_zone
        first_day = local_date_time(new.start.date_time).date()
        start, end = timed_range(new.start, new.end, settings.time_zone)

    body: dict[str, Any] = {
        "subject": new.subject,
        "start": start,
        "end": end,
        "isAllDay": new.is_all_day,
        "showAs": new.show_as,
        "categories": categories,
        "transactionId": str(uuid.uuid4()),
    }
    if new.reminder_off:
        body["isReminderOn"] = False
    else:
        minutes = (
            new.reminder_minutes
            if new.reminder_minutes is not None
            else settings.default_reminder_minutes
        )
        body |= {"isReminderOn": True, "reminderMinutesBeforeStart": minutes}
    if new.location is not None:
        body["location"] = location_to_graph(new.location)
    if new.body_lines is not None:
        body["body"] = {
            "contentType": "HTML",
            "content": render_body(new.body_lines, settings.body),
        }
    if new.recurrence is not None:
        body["recurrence"] = recurrence_to_graph(new.recurrence, first_day, zone)
    return body


def check_categories(graph: GraphClient, names: list[str]) -> tuple[list[str], list[str]]:
    """Names with Outlook's spelling (matched case-insensitively), and the unknown ones."""
    known = {category.name.casefold(): category.name for category in list_categories(graph)}
    result: list[str] = []
    unknown: list[str] = []
    for raw in names:
        name = raw.strip()
        if not name:
            continue
        spelled = known.get(name.casefold(), name)
        if spelled.casefold() in (existing.casefold() for existing in result):
            continue
        result.append(spelled)
        if name.casefold() not in known:
            unknown.append(name)
    return result, unknown


def find_duplicate(
    graph: GraphClient, settings: CalendarSettings, new: NewEvent
) -> EventSummary | None:
    """An event with the same subject (trimmed, case-insensitive) and the same start.

    Timed: the same instant, and not all-day. All-day: the same date, and all-day.
    Reminders and everything else are ignored (Outlook clears reminders on past
    one-off events). For a series, the start given is the first occurrence's.
    """
    all_day_date = new.start_date.isoformat() if new.start_date else None
    if new.is_all_day:
        assert new.start_date is not None
        zone = ZoneInfo(settings.time_zone)
        window_start = datetime.combine(new.start_date, datetime.min.time(), zone)
        window_end = window_start + timedelta(days=1)
    else:
        assert new.start is not None
        zone = ZoneInfo(new.start.time_zone or settings.time_zone)
        window_start = local_date_time(new.start.date_time).replace(tzinfo=zone)
        window_end = window_start + timedelta(minutes=1)

    items = graph.get_all(
        "/me/calendarView",
        {
            "startDateTime": window_start.isoformat(),
            "endDateTime": window_end.isoformat(),
            "$select": SUMMARY_FIELDS,
            "$top": str(PAGE_SIZE),
        },
    ).items
    wanted = new.subject.casefold()
    for item in items:
        event = summary_from_graph(item)
        if " ".join(event.subject.split()).casefold() != wanted:
            continue
        if new.is_all_day:
            if event.is_all_day and event.start.date_time == all_day_date:
                return event
        elif not event.is_all_day and _instant(event.start) == window_start:
            return event
    return None


def _instant(value: EventTimeOut) -> datetime | None:
    try:
        return datetime.fromisoformat(value.date_time).replace(tzinfo=ZoneInfo(value.time_zone))
    except (ValueError, ZoneInfoNotFoundError):
        return None


# -- update -------------------------------------------------------------------------

_SCOPES: dict[str, UpdateScope] = {
    "singleInstance": "event",
    "occurrence": "occurrence",
    "exception": "occurrence",
    "seriesMaster": "series",
}


def update_event(
    graph: GraphClient, settings: CalendarSettings, event_id: str, update: EventUpdate
) -> UpdateResult:
    """PATCH the fields ``update`` gives, after reading the event (D7 revised).

    An occurrence or exception id changes only that occurrence (Graph makes it
    an exception); a series master id changes the whole series.
    """
    current = _get_raw_event(graph, event_id, DETAIL_FIELDS)
    scope = _SCOPES.get(current.get("type") or "", "event")
    warnings: list[str] = []
    patch: dict[str, Any] = {}
    changed: list[str] = []

    if update.subject is not None:
        patch["subject"] = update.subject
        changed.append("subject")

    if update.changes_time:
        if scope == "series":
            _refuse_series_date_change(current, settings, update)
            if lost := series_one_offs(graph, settings, current["id"]):
                if not update.reset_exceptions:
                    raise ServiceError(
                        f"{current['id']!r} is a recurring series with occurrences changed "
                        "or deleted on their own. Changing the series' time would undo them "
                        "all: every occurrence goes back to the series' schedule and values, "
                        f"and deleted ones come back. Would be lost: {'; '.join(lost)}. "
                        "Nothing was changed. Show the user this list, and only if they "
                        "confirm, call again with reset_exceptions: true."
                    )
                warnings.append(
                    "Reset the series' one-off changes, as asked: " + "; ".join(lost) + "."
                )
        patch |= _time_patch(settings, update)
        changed.append("time")

    if update.location is not None:
        new_location = location_to_graph(update.location)
        existing = location_from_graph(current.get("location"))
        new_structured = "address" in new_location or "coordinates" in new_location
        if (
            existing is not None
            and existing.is_structured
            and not new_structured
            and not update.replace_structured_location
        ):
            raise ServiceError(
                f"The event's location {existing.display_name!r} has an address or "
                f"coordinates, and {new_location['displayName']!r} has only a name, so it "
                "would replace them. Give the full street address, or pass "
                "replace_structured_location: true if the user wants plain text."
            )
        patch["location"] = new_location
        changed.append("location")

    if (categories := _category_patch(graph, current, update, warnings)) is not None:
        patch["categories"] = categories
        changed.append("categories")

    if update.reminder_off:
        patch["isReminderOn"] = False
        changed.append("reminder")
    elif update.reminder_minutes is not None:
        patch |= {"isReminderOn": True, "reminderMinutesBeforeStart": update.reminder_minutes}
        changed.append("reminder")

    if update.show_as is not None:
        patch["showAs"] = update.show_as
        changed.append("show_as")

    if update.body_lines is not None:
        patch["body"] = {
            "contentType": "HTML",
            "content": render_body(update.body_lines, settings.body),
        }
        changed.append("body")

    if not patch:
        warnings.append("Nothing needed changing, so the event was not updated.")
        return UpdateResult(
            scope=scope, changed=[], event=detail_from_graph(current), warnings=warnings
        )

    patched = graph.patch(f"/me/events/{quote(current['id'], safe='')}", patch)
    if warning := _attendee_warning(current):
        warnings.append(warning)
    # Read it back so times come in the user's zone, like every other tool.
    detail = get_event(graph, patched.get("id") or current["id"])
    return UpdateResult(scope=scope, changed=changed, event=detail, warnings=warnings)


def _attendee_warning(event: dict[str, Any]) -> str | None:
    if event.get("isOrganizer") and (others := len(other_attendees(event))):
        return f"The event has {others} attendee(s) besides you; Outlook emailed them an update."
    return None


def _time_patch(settings: CalendarSettings, update: EventUpdate) -> dict[str, Any]:
    """``isAllDay``, ``start`` and ``end`` together, always (docs/graph-notes.md)."""
    if update.start_date is not None:
        start, end = all_day_range(
            update.start_date, update.end_date or update.start_date, settings.time_zone
        )
        return {"isAllDay": True, "start": start, "end": end}
    assert update.start is not None and update.end is not None  # EventUpdate guarantees it
    start, end = timed_range(update.start, update.end, settings.time_zone)
    return {"isAllDay": False, "start": start, "end": end}


def series_one_offs(graph: GraphClient, settings: CalendarSettings, master_id: str) -> list[str]:
    """What a series' time change would undo: its exceptions and cancelled occurrences.

    Seen live (docs/graph-notes.md): changing a series master's time puts every
    exception back on the schedule and brings cancelled occurrences back, while
    show-as, location and category changes leave them alone. One GET on the
    master: ``cancelledOccurrences`` holds ``OID.<master id>.<YYYY-MM-DD>`` per
    cancelled date, and the expanded ``exceptionOccurrences`` take the outer
    ``$select`` (they ignore a nested one), so ``originalStart`` goes there.
    """
    master = graph.get(
        f"/me/events/{quote(master_id, safe='')}",
        {
            "$select": "isAllDay,start,originalStart,cancelledOccurrences",
            "$expand": "exceptionOccurrences",
        },
    )
    zone = ZoneInfo(settings.time_zone)
    all_day = bool(master.get("isAllDay"))
    moved: list[tuple[str, str]] = []
    for exception in master.get("exceptionOccurrences") or []:
        now = time_from_graph(exception["start"]).date_time
        now = now[:10] if all_day else now
        original = exception.get("originalStart")
        if original:
            when = datetime.fromisoformat(original).astimezone(zone)
            was = when.date().isoformat() if all_day else when.strftime("%Y-%m-%d %H:%M")
        else:
            was = "unknown date"
        now = now.replace("T", " ")
        detail = f"{was} (changed on its own)" if now == was else f"{was} (moved to {now})"
        moved.append((was, f"occurrence of {detail}"))
    cancelled = [
        (value.rsplit(".", 1)[-1], f"deleted occurrence of {value.rsplit('.', 1)[-1]}")
        for value in master.get("cancelledOccurrences") or []
    ]
    return [text for _, text in sorted(moved + cancelled)]


def _refuse_series_date_change(
    current: dict[str, Any], settings: CalendarSettings, update: EventUpdate
) -> None:
    """A series can change its time of day, not its dates (that would change the pattern)."""
    first = summary_from_graph(current).start.date_time[:10]
    if update.start_date is not None:
        new_first = update.start_date.isoformat()
    else:
        assert update.start is not None
        zone = ZoneInfo(update.start.time_zone or settings.time_zone)
        local = local_date_time(update.start.date_time).replace(tzinfo=zone)
        # The event was read in the user's zone, so compare dates there.
        new_first = local.astimezone(ZoneInfo(settings.time_zone)).date().isoformat()
    if new_first != first:
        raise ServiceError(
            f"{current['id']!r} is a whole recurring series, which starts on {first}. Its "
            "time of day can change, but not its dates, since that would change the "
            "recurrence pattern, which this server can't edit. To move one occurrence, use "
            "that occurrence's own id; keep the start on "
            f"{first} to change the time of the whole series."
        )


def _category_patch(
    graph: GraphClient, current: dict[str, Any], update: EventUpdate, warnings: list[str]
) -> list[str] | None:
    """The new category list, or None if it doesn't change. Adds warnings for Claude."""
    existing: list[str] = list(current.get("categories") or [])
    if update.categories is not None:
        names, requested = update.categories, update.categories
    elif update.add_categories is not None or update.remove_categories is not None:
        remove = {name.strip().casefold() for name in update.remove_categories or []}
        present = {name.casefold() for name in existing}
        if missing := [
            name
            for name in update.remove_categories or []
            if name.strip() and name.strip().casefold() not in present
        ]:
            warnings.append(
                "Not on the event, so not removed: " + ", ".join(repr(n) for n in missing) + "."
            )
        requested = update.add_categories or []
        names = [name for name in existing if name.casefold() not in remove] + list(requested)
    else:
        return None

    if not requested:  # only removing: no names to look up
        categories, unknown = names, []
    else:
        categories, unknown = check_categories(graph, names)
    asked = {name.strip().casefold() for name in requested}
    if unknown := [name for name in unknown if name.casefold() in asked]:
        warnings.append(
            "Not in your Outlook category list, so shown without a color: "
            + ", ".join(repr(name) for name in unknown)
            + ". Use calendar_list_categories for the exact names."
        )
    return None if categories == existing else categories


# -- copy location ------------------------------------------------------------------


def copy_location(
    graph: GraphClient,
    source_id: str,
    target_id: str,
    *,
    replace_structured_location: bool = False,
) -> CopyLocationResult:
    """PATCH the target with the source's raw Graph ``location``, unchanged.

    The raw object keeps ``locationUri``, ``locationType``, ``uniqueId`` and
    ``uniqueIdType``, which the Location model drops; copying it whole is what
    reproduces Outlook's place card (docs/graph-notes.md). The source is only
    read. Target ids follow D7 (revised): an occurrence id changes only that
    occurrence, a series master id the whole series.
    """
    if source_id.strip() == target_id.strip():
        raise ServiceError("source_event_id and target_event_id are the same event.")
    source = _get_raw_event(graph, source_id, "subject,location")
    raw = source.get("location")
    copied = location_from_graph(raw)
    if raw is None or copied is None:
        raise ServiceError(f"The source event {source.get('subject')!r} has no location to copy.")
    target = _get_raw_event(graph, target_id, DETAIL_FIELDS)
    scope = _SCOPES.get(target.get("type") or "", "event")
    warnings: list[str] = []

    if target.get("location") == raw:
        warnings.append("The target already has exactly this location; nothing was written.")
        return CopyLocationResult(
            scope=scope,
            copied=False,
            location=copied,
            target=summary_from_graph(target),
            warnings=warnings,
        )
    existing = location_from_graph(target.get("location"))
    if existing is not None and existing.is_structured and not replace_structured_location:
        raise ServiceError(
            f"The target's location {existing.display_name!r} already has an address or "
            f"coordinates, and copying would replace it with {copied.display_name!r}. Pass "
            "replace_structured_location: true if the user wants it replaced."
        )

    patched = graph.patch(f"/me/events/{quote(target['id'], safe='')}", {"location": raw})
    if warning := _attendee_warning(target):
        warnings.append(warning)
    after = _get_raw_event(graph, patched.get("id") or target["id"], SUMMARY_FIELDS)
    return CopyLocationResult(
        scope=scope,
        copied=True,
        location=copied,
        target=summary_from_graph(after),
        warnings=warnings,
    )


# -- attendees ----------------------------------------------------------------------

ATTENDEE_FIELDS = SUMMARY_FIELDS + ",isOrganizer"


def resolve_invitees(
    settings: CalendarSettings, add: list[str], remove: list[str]
) -> tuple[list[Invitee], list[Invitee]]:
    """Match every entry (an address or a name, case-insensitive) against the allowlist.

    Refuses the whole call if any entry isn't on it, or if someone is both
    added and removed, so nothing is written and nobody is emailed.
    """
    allowlist = settings.invitees
    if not allowlist:
        raise ServiceError(
            "No one is on the invite allowlist ([[calendar.invitees]] in the user's "
            "settings), so this tool can't invite or remove anyone. Nothing was changed."
        )
    by_key: dict[str, Invitee] = {}
    for invitee in allowlist:
        by_key[invitee.email.casefold()] = invitee
        by_key[" ".join(invitee.name.split()).casefold()] = invitee

    def resolve(entries: list[str]) -> list[Invitee]:
        return [by_key[key] for entry in entries if (key := _key(entry)) in by_key]

    entries = [entry for entry in add + remove if entry.strip()]
    if unknown := [entry.strip() for entry in entries if _key(entry) not in by_key]:
        raise ServiceError(
            f"Not on the invite allowlist: {', '.join(unknown)}. Only these people can be "
            f"invited or removed: {', '.join(i.name for i in allowlist)}. Nothing was changed."
        )
    to_add, to_remove = resolve(add), resolve(remove)
    if not to_add and not to_remove:
        raise ServiceError("Give at least one person in add or remove.")
    if both := {i.email for i in to_add} & {i.email for i in to_remove}:
        names = ", ".join(i.name for i in allowlist if i.email in both)
        raise ServiceError(f"Both added and removed: {names}. Nothing was changed.")
    return to_add, to_remove


def _key(entry: str) -> str:
    return " ".join(entry.split()).casefold()


def update_attendees(
    graph: GraphClient,
    settings: CalendarSettings,
    event_id: str,
    *,
    add: list[str],
    remove: list[str],
    attendee_type: AttendeeType = "required",
) -> AttendeesResult:
    """Invite or remove allowlisted people on a single event or series master (D7, D8).

    The merge starts from the event's raw Graph ``attendees`` and keeps every
    entry it doesn't change, the organizer's own included (the connector lists
    the organizer as an attendee). The PATCH body holds only ``attendees``, so
    Graph emails only the people who changed (plan Q2).
    """
    to_add, to_remove = resolve_invitees(settings, add, remove)
    current = _get_raw_event(graph, event_id, ATTENDEE_FIELDS)
    kind = current.get("type") or "singleInstance"
    if kind in ("occurrence", "exception"):
        raise ServiceError(
            f"{current['id']!r} is one occurrence of a recurring series. Attendees can only "
            "be changed for the whole series: call again with the series master id "
            f"{current.get('seriesMasterId')!r}. Nothing was changed."
        )
    if not current.get("isOrganizer"):
        raise ServiceError(
            f"The user isn't the organizer of {current.get('subject')!r}, so they can't "
            "invite or remove people. Nothing was changed."
        )
    organizer = (
        ((current.get("organizer") or {}).get("emailAddress") or {}).get("address") or ""
    ).casefold()
    if organizer and (
        mine := [i.name for i in to_add + to_remove if i.email.casefold() == organizer]
    ):
        raise ServiceError(
            f"{', '.join(mine)} is the event's organizer (the user), who can't be invited "
            "or removed. Nothing was changed."
        )

    merge = merge_attendees(current.get("attendees") or [], to_add, to_remove, attendee_type)
    scope: Literal["event", "series"] = "series" if kind == "seriesMaster" else "event"
    if not merge.changed:
        return AttendeesResult(
            scope=scope,
            event=summary_from_graph(current),
            attendees=[attendee_from_graph(a) for a in other_attendees(current)],
            invited=[],
            removed=[],
            unchanged=merge.unchanged,
            warnings=[
                "Nothing needed changing, so the event was not updated and no one was emailed."
            ],
        )

    warnings: list[str] = []
    # Seen live: on a series, each person added or removed gets one email for
    # the series plus one per exception (docs/graph-notes.md).
    if scope == "series" and (extra := _exception_count(graph, current["id"])):
        warnings.append(
            f"This series has {extra} occurrence(s) changed on their own, so each person "
            f"invited or removed also got {extra} extra email(s), one per such occurrence "
            f"({extra + 1} in all)."
        )
    patched = graph.patch(
        f"/me/events/{quote(current['id'], safe='')}", {"attendees": merge.attendees}
    )
    after = _get_raw_event(graph, patched.get("id") or current["id"], ATTENDEE_FIELDS)
    final = {
        (a.get("emailAddress") or {}).get("address", "").casefold()
        for a in after.get("attendees") or []
    }
    if missing := [i.name for i in to_add if i.email.casefold() not in final]:
        warnings.append(f"Not on the event when read back: {', '.join(missing)}.")
    if stayed := [i.name for i in to_remove if i.email.casefold() in final]:
        warnings.append(f"Still on the event when read back: {', '.join(stayed)}.")
    return AttendeesResult(
        scope=scope,
        event=summary_from_graph(after),
        attendees=[attendee_from_graph(a) for a in other_attendees(after)],
        invited=merge.invited,
        removed=merge.removed,
        unchanged=merge.unchanged,
        warnings=warnings,
    )


def _exception_count(graph: GraphClient, master_id: str) -> int:
    """How many occurrences of a series were changed on their own (its exceptions)."""
    master = graph.get(
        f"/me/events/{quote(master_id, safe='')}",
        # The expanded exceptions take the outer $select (docs/graph-notes.md).
        {"$select": "id", "$expand": "exceptionOccurrences"},
    )
    return len(master.get("exceptionOccurrences") or [])

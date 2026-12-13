"""Pure functions between the calendar models and Microsoft Graph's JSON.

No I/O here, so everything is unit-tested directly. Rules confirmed live are
in ``docs/graph-notes.md``:

- Time zones are IANA names, sent to Graph as-is (Graph accepts them).
- All-day events run from midnight to midnight in one zone; Graph's end is
  exclusive, the tools' end date is inclusive.
- A recurrence's ``range.startDate`` must be the event's start date, and the
  server always sends ``firstDayOfWeek``.
"""

import html
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any
from zoneinfo import ZoneInfo

from m365_mcp.modules.calendar.models import (
    Address,
    Attendee,
    Coordinates,
    EndsAfter,
    EndsOnDate,
    EventDetail,
    EventSummary,
    EventTime,
    EventTimeOut,
    EventType,
    Location,
    LocationInput,
    Organizer,
    RecurrenceInput,
    RecurrenceOut,
    local_date_time,
)
from m365_mcp.modules.calendar.settings import LINES_PLACEHOLDER, BodyFormat, Invitee

FIRST_DAY_OF_WEEK = "sunday"

GraphJson = dict[str, Any]


class ConversionError(ValueError):
    """Tool input that is valid on its own but not as a whole (e.g. end before start)."""


# -- times ------------------------------------------------------------------------


def _graph_date_time(value: datetime) -> str:
    return value.strftime("%Y-%m-%dT%H:%M:%S")


def timed_range(start: EventTime, end: EventTime, default_zone: str) -> tuple[GraphJson, GraphJson]:
    """Graph ``start``/``end`` for a timed event. Zones default to ``default_zone``."""
    start_zone = start.time_zone or default_zone
    end_zone = end.time_zone or default_zone
    start_local = local_date_time(start.date_time)
    end_local = local_date_time(end.date_time)
    # Compare real instants, so a flight that "ends earlier" in local time is fine.
    if end_local.replace(tzinfo=ZoneInfo(end_zone)) <= start_local.replace(
        tzinfo=ZoneInfo(start_zone)
    ):
        raise ConversionError(
            f"end ({end.date_time} {end_zone}) must be after start ({start.date_time} {start_zone})"
        )
    return (
        {"dateTime": _graph_date_time(start_local), "timeZone": start_zone},
        {"dateTime": _graph_date_time(end_local), "timeZone": end_zone},
    )


def all_day_range(start_date: date, end_date: date, zone: str) -> tuple[GraphJson, GraphJson]:
    """Graph ``start``/``end`` for an all-day event; ``end_date`` is inclusive."""
    if end_date < start_date:
        raise ConversionError(f"end_date {end_date} is before start_date {start_date}")
    midnight = datetime.min.time()
    return (
        {"dateTime": _graph_date_time(datetime.combine(start_date, midnight)), "timeZone": zone},
        {
            "dateTime": _graph_date_time(datetime.combine(end_date + timedelta(days=1), midnight)),
            "timeZone": zone,
        },
    )


def _parse_graph_date_time(value: str) -> datetime:
    # Graph sends seven fractional digits ("2026-03-14T09:00:00.0000000");
    # Python accepts at most six.
    main, _, fraction = value.partition(".")
    parsed = datetime.fromisoformat(main)
    return parsed.replace(microsecond=int(fraction[:6].ljust(6, "0"))) if fraction else parsed


def time_from_graph(value: GraphJson) -> EventTimeOut:
    parsed = _parse_graph_date_time(value["dateTime"])
    text = parsed.strftime("%Y-%m-%dT%H:%M" if parsed.second == 0 else "%Y-%m-%dT%H:%M:%S")
    return EventTimeOut(date_time=text, time_zone=value["timeZone"])


def all_day_from_graph(start: GraphJson, end: GraphJson) -> tuple[EventTimeOut, EventTimeOut]:
    """Dates for an all-day event, with the end made inclusive again."""
    first = _parse_graph_date_time(start["dateTime"]).date()
    last = _parse_graph_date_time(end["dateTime"]).date() - timedelta(days=1)
    return (
        EventTimeOut(date_time=first.isoformat(), time_zone=start["timeZone"]),
        EventTimeOut(date_time=max(first, last).isoformat(), time_zone=end["timeZone"]),
    )


# -- recurrence -------------------------------------------------------------------


_PATTERN_TO_GRAPH = {
    "daily": "daily",
    "weekly": "weekly",
    "absolute_monthly": "absoluteMonthly",
    "relative_monthly": "relativeMonthly",
    "absolute_yearly": "absoluteYearly",
    "relative_yearly": "relativeYearly",
}
_PATTERN_FROM_GRAPH = {graph: ours for ours, graph in _PATTERN_TO_GRAPH.items()}


def recurrence_to_graph(recurrence: RecurrenceInput, start_date: date, zone: str) -> GraphJson:
    """Graph ``recurrence`` for a series whose first event starts on ``start_date``."""
    pattern: GraphJson = {
        "type": _PATTERN_TO_GRAPH[recurrence.pattern],
        "interval": recurrence.interval,
        "firstDayOfWeek": FIRST_DAY_OF_WEEK,
    }
    if recurrence.days_of_week:
        pattern["daysOfWeek"] = list(recurrence.days_of_week)
    if recurrence.week_of_month:
        pattern["index"] = recurrence.week_of_month
    if recurrence.day_of_month:
        pattern["dayOfMonth"] = recurrence.day_of_month
    if recurrence.month:
        pattern["month"] = recurrence.month

    range_: GraphJson = {"startDate": start_date.isoformat(), "recurrenceTimeZone": zone}
    ends = recurrence.ends
    if isinstance(ends, EndsOnDate):
        if ends.on_date < start_date:
            raise ConversionError(
                f"recurrence ends on {ends.on_date}, before the first event on {start_date}"
            )
        range_ |= {"type": "endDate", "endDate": ends.on_date.isoformat()}
    elif isinstance(ends, EndsAfter):
        range_ |= {"type": "numbered", "numberOfOccurrences": ends.after_occurrences}
    else:
        range_["type"] = "noEnd"
    return {"pattern": pattern, "range": range_}


def recurrence_from_graph(value: GraphJson | None) -> RecurrenceOut | None:
    """Our shape for a series' pattern. Graph fills every field; keep the ones that apply."""
    if not value:
        return None
    pattern, range_ = value.get("pattern") or {}, value.get("range") or {}
    kind = _PATTERN_FROM_GRAPH.get(pattern.get("type", ""), pattern.get("type", "unknown"))
    relative = kind.startswith("relative")
    ends: EndsOnDate | EndsAfter | None = None
    if range_.get("type") == "endDate":
        ends = EndsOnDate(on_date=date.fromisoformat(range_["endDate"]))
    elif range_.get("type") == "numbered":
        ends = EndsAfter(after_occurrences=range_["numberOfOccurrences"])
    return RecurrenceOut(
        pattern=kind,
        interval=pattern.get("interval", 1),
        days_of_week=(pattern.get("daysOfWeek") or None) if kind == "weekly" or relative else None,
        week_of_month=pattern.get("index") if relative else None,
        day_of_month=pattern.get("dayOfMonth") if kind.startswith("absolute") else None,
        month=pattern.get("month") if kind.endswith("yearly") else None,
        ends=ends,
        first_day_of_week=pattern.get("firstDayOfWeek"),
    )


# -- location ---------------------------------------------------------------------


_ADDRESS_FIELDS = (
    ("street", "street"),
    ("city", "city"),
    ("state", "state"),
    ("postal_code", "postalCode"),
    ("country_or_region", "countryOrRegion"),
)


def location_to_graph(location: LocationInput) -> GraphJson:
    """Graph ``location`` for a name, optional address and optional coordinates."""
    result: GraphJson = {"displayName": location.display_name.strip()}
    if location.address:
        address = {
            graph: value.strip()
            for ours, graph in _ADDRESS_FIELDS
            if (value := getattr(location.address, ours)) and value.strip()
        }
        if address:
            result["address"] = address
    if location.coordinates:
        result["coordinates"] = {
            "latitude": location.coordinates.latitude,
            "longitude": location.coordinates.longitude,
        }
    return result


def location_from_graph(value: GraphJson | None) -> Location | None:
    """Our shape for a Graph location; None when there's no location at all."""
    if not value or not (value.get("displayName") or "").strip():
        return None
    raw_address = value.get("address") or {}
    fields = {ours: raw_address.get(graph) or None for ours, graph in _ADDRESS_FIELDS}
    address = Address(**fields) if any(fields.values()) else None
    raw_coordinates = value.get("coordinates") or {}
    latitude, longitude = raw_coordinates.get("latitude"), raw_coordinates.get("longitude")
    coordinates = (
        Coordinates(latitude=latitude, longitude=longitude)
        if latitude is not None and longitude is not None
        else None
    )
    return Location(
        display_name=value["displayName"],
        address=address,
        coordinates=coordinates,
        is_structured=address is not None or coordinates is not None,
    )


# -- body -------------------------------------------------------------------------


def render_body(lines: Iterable[str], body_format: BodyFormat) -> str:
    """HTML body from plain-text lines: one fact per line, blanks dropped, text escaped."""
    facts = [
        html.escape(part.strip()) for line in lines for part in line.splitlines() if part.strip()
    ]
    return body_format.template.replace(LINES_PLACEHOLDER, body_format.line_separator.join(facts))


# -- events -----------------------------------------------------------------------


_EVENT_TYPES: dict[str, EventType] = {
    "singleInstance": "single",
    "occurrence": "occurrence",
    "exception": "exception",
    "seriesMaster": "series_master",
}


def summary_from_graph(event: GraphJson) -> EventSummary:
    is_all_day = bool(event.get("isAllDay"))
    if is_all_day:
        start, end = all_day_from_graph(event["start"], event["end"])
    else:
        start, end = time_from_graph(event["start"]), time_from_graph(event["end"])
    return EventSummary(
        id=event["id"],
        subject=event.get("subject") or "",
        start=start,
        end=end,
        is_all_day=is_all_day,
        location=location_from_graph(event.get("location")),
        categories=list(event.get("categories") or []),
        reminder_minutes=event.get("reminderMinutesBeforeStart")
        if event.get("isReminderOn")
        else None,
        show_as=event.get("showAs") or "unknown",
        type=_EVENT_TYPES.get(event.get("type") or "", "single"),
        series_master_id=event.get("seriesMasterId"),
        attendee_count=len(other_attendees(event)),
        web_link=event.get("webLink"),
    )


def other_attendees(event: GraphJson) -> list[GraphJson]:
    """The event's attendees without its organizer.

    The connector's outlook_create_event lists the organizer as an attendee
    (seen live), so a plain count reads "1 attendee" on an event nobody else
    is invited to. Without an organizer address, every attendee is kept.
    """
    organizer = _address((event.get("organizer") or {}).get("emailAddress"))
    return [
        attendee
        for attendee in event.get("attendees") or []
        if not organizer or _address(attendee.get("emailAddress")) != organizer
    ]


def _address(email: GraphJson | None) -> str:
    return ((email or {}).get("address") or "").strip().casefold()


def attendee_from_graph(value: GraphJson) -> Attendee:
    email = value.get("emailAddress") or {}
    return Attendee(
        name=email.get("name") or None,
        email=email.get("address") or "",
        type=value.get("type") or "required",
        response=(value.get("status") or {}).get("response") or "none",
    )


def organizer_from_graph(value: GraphJson | None) -> Organizer | None:
    email = (value or {}).get("emailAddress") or {}
    address = (email.get("address") or "").strip()
    if not address:
        return None
    return Organizer(name=email.get("name") or None, email=address)


def detail_from_graph(event: GraphJson, warnings: Iterable[str] = ()) -> EventDetail:
    summary = summary_from_graph(event)
    return EventDetail(
        **summary.model_dump(),
        body_html=(event.get("body") or {}).get("content") or "",
        recurrence=recurrence_from_graph(event.get("recurrence")),
        is_organizer=bool(event.get("isOrganizer")),
        organizer=organizer_from_graph(event.get("organizer")),
        attendees=[attendee_from_graph(a) for a in other_attendees(event)],
        warnings=list(warnings),
    )


# -- attendees --------------------------------------------------------------------


@dataclass(frozen=True)
class AttendeeMerge:
    """The result of :func:`merge_attendees`. Labels are 'Name <address>'."""

    attendees: list[GraphJson]
    invited: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)
    unchanged: list[str] = field(default_factory=list)

    @property
    def changed(self) -> bool:
        return bool(self.invited or self.removed)


def invitee_label(invitee: Invitee) -> str:
    return f"{invitee.name} <{invitee.email}>"


def merge_attendees(
    current: list[GraphJson],
    add: Iterable[Invitee],
    remove: Iterable[Invitee],
    attendee_type: str,
) -> AttendeeMerge:
    """The event's raw Graph ``attendees`` with ``add`` appended and ``remove`` dropped.

    Every entry neither added nor removed is kept exactly as Graph returned it
    (other people, their type and response, the organizer's own entry if the
    event lists it), since the PATCH replaces the whole list. Addresses match
    case-insensitively. Adding someone already there and removing someone who
    isn't are reported as unchanged, and an existing attendee's type is never
    changed.
    """
    attendees = list(current)
    invited: list[str] = []
    removed: list[str] = []
    unchanged: list[str] = []
    seen: set[str] = set()
    for invitee in remove:
        key = invitee.email.casefold()
        if key in seen:
            continue
        seen.add(key)
        kept = [a for a in attendees if _address(a.get("emailAddress")) != key]
        if len(kept) == len(attendees):
            unchanged.append(f"{invitee_label(invitee)}: not on the event")
        else:
            removed.append(invitee_label(invitee))
        attendees = kept
    present = {_address(a.get("emailAddress")) for a in attendees}
    for invitee in add:
        key = invitee.email.casefold()
        if key in seen:
            continue
        seen.add(key)
        if key in present:
            unchanged.append(f"{invitee_label(invitee)}: already invited")
            continue
        attendees.append(
            {
                "emailAddress": {"address": invitee.email, "name": invitee.name},
                "type": attendee_type,
            }
        )
        invited.append(invitee_label(invitee))
    return AttendeeMerge(attendees, invited, removed, unchanged)

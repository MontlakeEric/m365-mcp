"""Tool inputs and outputs for the calendar module (flat, snake_case).

Inputs validate everything they can on their own (formats, ranges, which
recurrence fields go with which pattern), so mistakes come back to Claude as
clear errors before anything reaches Graph. Mapping to and from Graph's JSON
is in :mod:`convert`.
"""

import zoneinfo
from datetime import date, datetime
from typing import Annotated, Literal, Self

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

Weekday = Literal["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"]
WeekOfMonth = Literal["first", "second", "third", "fourth", "last"]
RecurrencePattern = Literal[
    "daily",
    "weekly",
    "absolute_monthly",
    "relative_monthly",
    "absolute_yearly",
    "relative_yearly",
]
ShowAs = Literal["free", "tentative", "busy", "oof", "workingElsewhere", "unknown"]
ShowAsInput = Literal["free", "tentative", "busy", "oof", "workingElsewhere"]
EventType = Literal["single", "occurrence", "exception", "series_master"]


def iana_time_zone(value: str) -> str:
    """Return ``value`` if it's an IANA time zone name, else raise ValueError."""
    try:
        zoneinfo.ZoneInfo(value)
    except (zoneinfo.ZoneInfoNotFoundError, ValueError):
        raise ValueError(
            f"{value!r} is not an IANA time zone name (e.g. America/Los_Angeles)"
        ) from None
    return value


def local_date_time(value: str) -> datetime:
    """Parse a wall-clock time like ``2026-03-14T09:00``; refuse offsets and 'Z'."""
    try:
        parsed = datetime.fromisoformat(value)
    except ValueError:
        raise ValueError(f"{value!r} is not a local date and time like 2026-03-14T09:00") from None
    if parsed.tzinfo is not None:
        raise ValueError(
            f"{value!r} has a UTC offset; give local wall time and put the zone in time_zone"
        )
    if "T" not in value:
        raise ValueError(f"{value!r} has no time; use 2026-03-14T09:00, or all-day dates")
    return parsed


class _Input(BaseModel):
    model_config = ConfigDict(extra="forbid", frozen=True)


# -- inputs ----------------------------------------------------------------------


class EventTime(_Input):
    date_time: str = Field(
        description="Local wall-clock time, no offset, e.g. '2026-03-14T09:00'.",
        examples=["2026-03-14T09:00"],
    )
    time_zone: str | None = Field(
        default=None,
        description="IANA time zone, e.g. 'America/New_York'. Defaults to the user's time zone.",
    )

    @field_validator("date_time")
    @classmethod
    def _local(cls, value: str) -> str:
        local_date_time(value)
        return value

    @field_validator("time_zone")
    @classmethod
    def _zone(cls, value: str | None) -> str | None:
        return None if value is None else iana_time_zone(value)


class Address(_Input):
    street: str | None = None
    city: str | None = None
    state: str | None = Field(default=None, description="State or province, e.g. 'WA'.")
    postal_code: str | None = None
    country_or_region: str | None = Field(default=None, examples=["United States"])


class Coordinates(_Input):
    latitude: float = Field(ge=-90, le=90)
    longitude: float = Field(ge=-180, le=180)


class LocationInput(_Input):
    display_name: str = Field(
        min_length=1, description="The place's name as it should appear, e.g. 'Pottery Studio'."
    )
    address: Address | None = Field(
        default=None,
        description=(
            "Full street address. A name plus a full address gives Outlook's place card with "
            "directions."
        ),
    )
    coordinates: Coordinates | None = Field(
        default=None, description="Optional; Outlook shows the same card without them."
    )


class EndsOnDate(_Input):
    on_date: date = Field(description="Last date the series can occur, 'YYYY-MM-DD'.")


class EndsAfter(_Input):
    after_occurrences: int = Field(ge=1, le=999)


# Which optional fields each pattern needs (required) and accepts (allowed).
_PATTERN_FIELDS: dict[str, tuple[set[str], set[str]]] = {
    "daily": (set(), set()),
    "weekly": ({"days_of_week"}, {"days_of_week"}),
    "absolute_monthly": ({"day_of_month"}, {"day_of_month"}),
    "relative_monthly": ({"days_of_week", "week_of_month"}, {"days_of_week", "week_of_month"}),
    "absolute_yearly": ({"day_of_month", "month"}, {"day_of_month", "month"}),
    "relative_yearly": (
        {"days_of_week", "week_of_month", "month"},
        {"days_of_week", "week_of_month", "month"},
    ),
}


class RecurrenceInput(_Input):
    pattern: RecurrencePattern
    interval: int = Field(
        default=1, ge=1, le=99, description="Every N days/weeks/months/years. Default 1."
    )
    days_of_week: list[Weekday] | None = Field(
        default=None, description="For weekly and relative_* patterns, e.g. ['sunday']."
    )
    week_of_month: WeekOfMonth | None = Field(
        default=None, description="For relative_* patterns: which week, e.g. 'third'."
    )
    day_of_month: int | None = Field(
        default=None, ge=1, le=31, description="For absolute_* patterns."
    )
    month: int | None = Field(default=None, ge=1, le=12, description="For *_yearly patterns.")
    ends: EndsOnDate | EndsAfter | None = Field(
        default=None,
        description=(
            "{'on_date': 'YYYY-MM-DD'} or {'after_occurrences': N}; omit (or null) for no end."
        ),
    )

    @field_validator("days_of_week")
    @classmethod
    def _unique_days(cls, value: list[Weekday] | None) -> list[Weekday] | None:
        if value is not None:
            if not value:
                raise ValueError("needs at least one day")
            if len(set(value)) != len(value):
                raise ValueError("lists a day more than once")
        return value

    @model_validator(mode="after")
    def _fields_match_pattern(self) -> Self:
        required, allowed = _PATTERN_FIELDS[self.pattern]
        given = {
            name
            for name in ("days_of_week", "week_of_month", "day_of_month", "month")
            if getattr(self, name) is not None
        }
        if missing := sorted(required - given):
            raise ValueError(f"pattern {self.pattern!r} needs {', '.join(missing)}")
        if extra := sorted(given - allowed):
            raise ValueError(f"pattern {self.pattern!r} doesn't use {', '.join(extra)}")
        if self.pattern.startswith("relative") and len(self.days_of_week or []) > 1:
            # Graph allows it, but "the third Sunday or Monday" is rarely what's meant.
            raise ValueError(f"pattern {self.pattern!r} takes exactly one day in days_of_week")
        return self


class NewEvent(_Input):
    """Everything calendar_create_event takes, checked as a whole."""

    subject: str
    start: EventTime | None = None
    end: EventTime | None = None
    is_all_day: bool = False
    start_date: date | None = None
    end_date: date | None = None
    location: LocationInput | None = None
    categories: list[str] | None = None
    reminder_minutes: int | None = Field(default=None, ge=0, le=40320)
    reminder_off: bool = False
    show_as: ShowAsInput = "busy"
    body_lines: list[str] | None = None
    recurrence: RecurrenceInput | None = None
    allow_duplicate: bool = False

    @field_validator("subject")
    @classmethod
    def _subject(cls, value: str) -> str:
        value = " ".join(value.split())
        if not value:
            raise ValueError("subject is empty")
        return value

    @model_validator(mode="after")
    def _consistent(self) -> Self:
        if self.is_all_day:
            if self.start is not None or self.end is not None:
                raise ValueError(
                    "an all-day event takes start_date and end_date, not start and end"
                )
            if self.start_date is None:
                raise ValueError("an all-day event needs start_date")
        else:
            if self.start_date is not None or self.end_date is not None:
                raise ValueError(
                    "start_date and end_date are for all-day events; set is_all_day: true, "
                    "or give start and end times"
                )
            if self.start is None or self.end is None:
                raise ValueError("a timed event needs both start and end")
        if self.reminder_off and self.reminder_minutes is not None:
            raise ValueError("give reminder_minutes or reminder_off, not both")
        return self


class EventUpdate(_Input):
    """Everything calendar_update_event takes; None (or False) means unchanged.

    Times change as a whole: timed events take both ``start`` and ``end``,
    all-day ones ``start_date`` (and optionally ``end_date``). Graph needs
    ``isAllDay``, ``start`` and ``end`` in one PATCH whenever any of them
    changes (docs/graph-notes.md), so a lone end or a lone ``is_all_day``
    is refused here rather than by Graph.
    """

    subject: str | None = None
    start: EventTime | None = None
    end: EventTime | None = None
    is_all_day: bool | None = None
    start_date: date | None = None
    end_date: date | None = None
    location: LocationInput | None = None
    replace_structured_location: bool = False
    reset_exceptions: bool = False
    categories: list[str] | None = None
    add_categories: list[str] | None = None
    remove_categories: list[str] | None = None
    reminder_minutes: int | None = Field(default=None, ge=0, le=40320)
    reminder_off: bool = False
    show_as: ShowAsInput | None = None
    body_lines: list[str] | None = None

    @field_validator("subject")
    @classmethod
    def _subject(cls, value: str | None) -> str | None:
        if value is None:
            return None
        value = " ".join(value.split())
        if not value:
            raise ValueError("subject is empty")
        return value

    @model_validator(mode="after")
    def _consistent(self) -> Self:
        timed = self.start is not None or self.end is not None
        dated = self.start_date is not None or self.end_date is not None
        if timed and dated:
            raise ValueError(
                "give start and end (timed) or start_date and end_date (all-day), not both"
            )
        if timed:
            if self.is_all_day:
                raise ValueError(
                    "an all-day event takes start_date and end_date, not start and end"
                )
            if self.start is None or self.end is None:
                raise ValueError("to change the time, give both start and end")
        elif dated:
            if self.is_all_day is False:
                raise ValueError(
                    "start_date and end_date are for all-day events; give start and end times"
                )
            if self.start_date is None:
                raise ValueError("to change an all-day event's dates, give start_date")
        elif self.is_all_day is not None:
            raise ValueError(
                "to make an event all-day give start_date (and end_date); to make it timed "
                "give start and end"
            )
        if self.categories is not None and (
            self.add_categories is not None or self.remove_categories is not None
        ):
            raise ValueError(
                "categories replaces the list; use it or add_categories/remove_categories, not both"
            )
        if self.reminder_off and self.reminder_minutes is not None:
            raise ValueError("give reminder_minutes or reminder_off, not both")
        if self.replace_structured_location and self.location is None:
            raise ValueError("replace_structured_location needs a new location")
        if self.reset_exceptions and not self.changes_time:
            raise ValueError(
                "reset_exceptions is only for changing a series' time; give the new start and end"
            )
        if not self.changes_anything:
            raise ValueError("nothing to change: give at least one field to update")
        return self

    @property
    def changes_time(self) -> bool:
        return self.start is not None or self.start_date is not None

    @property
    def changes_anything(self) -> bool:
        return self.changes_time or any(
            value is not None and value is not False
            for value in (
                self.subject,
                self.location,
                self.categories,
                self.add_categories,
                self.remove_categories,
                self.reminder_minutes,
                self.reminder_off,
                self.show_as,
                self.body_lines,
            )
        )


# -- outputs ---------------------------------------------------------------------


class Category(BaseModel):
    name: str = Field(description="The category name, exactly as Outlook spells it.")
    color: str | None = Field(
        description="Outlook's color name (for example 'Red' or 'DarkBlue'), or null for none."
    )


class CategoryList(BaseModel):
    categories: list[Category]


class EventTimeOut(BaseModel):
    date_time: str = Field(
        description=(
            "Local time 'YYYY-MM-DDTHH:MM' in time_zone. For all-day events, a date "
            "'YYYY-MM-DD', and the end date is inclusive."
        )
    )
    time_zone: str


class Location(BaseModel):
    display_name: str
    address: Address | None
    coordinates: Coordinates | None
    is_structured: bool = Field(
        description="True if it has an address or coordinates (Outlook shows a place card)."
    )


class Attendee(BaseModel):
    name: str | None
    email: str
    type: str = Field(description="required, optional or resource.")
    response: str = Field(description="none, accepted, declined, tentativelyAccepted, ...")


class Organizer(BaseModel):
    name: str | None
    email: str


class RecurrenceOut(BaseModel):
    """A series' pattern, in the same shape as RecurrenceInput."""

    pattern: str
    interval: int
    days_of_week: list[str] | None = None
    week_of_month: str | None = None
    day_of_month: int | None = None
    month: int | None = None
    ends: EndsOnDate | EndsAfter | None = Field(description="null = the series has no end.")
    first_day_of_week: str | None = None


class EventSummary(BaseModel):
    id: str
    subject: str
    start: EventTimeOut
    end: EventTimeOut
    is_all_day: bool
    location: Location | None
    categories: list[str]
    reminder_minutes: int | None = Field(description="Minutes before start; null = no reminder.")
    show_as: str
    type: EventType
    series_master_id: str | None = Field(
        description="For occurrences and exceptions: the id to use to change the series."
    )
    attendee_count: int = Field(
        description="People invited, not counting the organizer (0 = no one else is invited)."
    )
    web_link: str | None


class EventDetail(EventSummary):
    body_html: str
    recurrence: RecurrenceOut | None
    is_organizer: bool
    organizer: Organizer | None = Field(
        description="Who organized the event (the user when is_organizer is true)."
    )
    attendees: list[Attendee] = Field(
        description="People invited, without the organizer, with their responses."
    )
    warnings: list[str] = Field(default_factory=list)


# Annotated alias kept for tool signatures that take a list of body lines.
BodyLines = Annotated[
    list[str],
    Field(
        description=(
            "The event body, one fact per list item, plain text (no HTML). Blank items are "
            "dropped; the server formats the lines."
        )
    ),
]


class CreateResult(BaseModel):
    created: bool = Field(
        description="False if an event with the same subject and start already existed."
    )
    event: EventDetail = Field(description="The new event, or the existing one if not created.")
    warnings: list[str]


UpdateScope = Literal["event", "occurrence", "series"]


class UpdateResult(BaseModel):
    scope: UpdateScope = Field(
        description=(
            "What was changed: 'event' (a single event), 'occurrence' (only this occurrence of "
            "a series; the rest are unchanged) or 'series' (every occurrence)."
        )
    )
    changed: list[str] = Field(
        description="The fields that were sent to Outlook; empty if nothing needed changing."
    )
    event: EventDetail = Field(description="The event as it is now.")
    warnings: list[str]


class CopyLocationResult(BaseModel):
    scope: UpdateScope = Field(
        description=(
            "What was changed: 'event', 'occurrence' (only this occurrence) or 'series' "
            "(every occurrence)."
        )
    )
    copied: bool = Field(
        description="False if the target already had exactly this location (nothing written)."
    )
    location: Location = Field(description="The location copied from the source.")
    target: EventSummary = Field(description="The target event as it is now.")
    warnings: list[str]


AttendeeType = Literal["required", "optional"]


class AttendeesResult(BaseModel):
    scope: Literal["event", "series"] = Field(
        description="'event' (a single event) or 'series' (a recurring series' master)."
    )
    event: EventSummary = Field(description="The event as it is now.")
    attendees: list[Attendee] = Field(
        description="Everyone now invited, without the organizer, with their responses."
    )
    invited: list[str] = Field(description="People added now; each was emailed an invitation.")
    removed: list[str] = Field(description="People removed now; each was emailed a cancellation.")
    unchanged: list[str] = Field(
        description="People asked for who needed no change (already invited, or not on the event)."
    )
    warnings: list[str]

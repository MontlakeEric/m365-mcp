"""convert.py against Graph JSON shaped like the step 6 spike's real responses.

All names, places and addresses are made up.
"""

from datetime import date
from typing import Any

import pytest

from m365_mcp.modules.calendar.convert import (
    ConversionError,
    all_day_from_graph,
    all_day_range,
    detail_from_graph,
    location_from_graph,
    location_to_graph,
    recurrence_from_graph,
    recurrence_to_graph,
    render_body,
    summary_from_graph,
    time_from_graph,
    timed_range,
)
from m365_mcp.modules.calendar.models import (
    EventTime,
    LocationInput,
    RecurrenceInput,
)
from m365_mcp.modules.calendar.settings import BodyFormat

LA = "America/Los_Angeles"
NY = "America/New_York"

# -- timed and all-day ranges ---------------------------------------------------------


def test_timed_range_uses_default_zone() -> None:
    start, end = timed_range(
        EventTime(date_time="2026-03-14T09:00"), EventTime(date_time="2026-03-14T10:30"), LA
    )
    assert start == {"dateTime": "2026-03-14T09:00:00", "timeZone": LA}
    assert end == {"dateTime": "2026-03-14T10:30:00", "timeZone": LA}


def test_timed_range_compares_instants_across_zones() -> None:
    # A flight leaving New York at 09:00 and landing in Los Angeles at 08:30
    # local time ends later in real time, so it's valid.
    start, end = timed_range(
        EventTime(date_time="2026-03-14T09:00", time_zone=NY),
        EventTime(date_time="2026-03-14T08:30", time_zone=LA),
        LA,
    )
    assert start["timeZone"] == NY
    assert end["timeZone"] == LA


@pytest.mark.parametrize("end_time", ["2026-03-14T09:00", "2026-03-14T08:59"])
def test_timed_range_end_must_be_after_start(end_time: str) -> None:
    with pytest.raises(ConversionError, match="must be after start"):
        timed_range(EventTime(date_time="2026-03-14T09:00"), EventTime(date_time=end_time), LA)


def test_all_day_range_makes_end_exclusive() -> None:
    start, end = all_day_range(date(2026, 3, 14), date(2026, 3, 14), LA)
    assert start == {"dateTime": "2026-03-14T00:00:00", "timeZone": LA}
    assert end == {"dateTime": "2026-03-15T00:00:00", "timeZone": LA}


def test_all_day_range_across_month_end() -> None:
    _, end = all_day_range(date(2026, 2, 27), date(2026, 2, 28), LA)
    assert end["dateTime"] == "2026-03-01T00:00:00"


def test_all_day_range_end_before_start() -> None:
    with pytest.raises(ConversionError, match="before start_date"):
        all_day_range(date(2026, 3, 14), date(2026, 3, 13), LA)


def test_time_from_graph_trims_graph_precision() -> None:
    out = time_from_graph({"dateTime": "2027-01-20T09:00:00.0000000", "timeZone": LA})
    assert (out.date_time, out.time_zone) == ("2027-01-20T09:00", LA)
    out = time_from_graph({"dateTime": "2027-01-20T09:00:30.0000000", "timeZone": "UTC"})
    assert out.date_time == "2027-01-20T09:00:30"


def test_all_day_from_graph_makes_end_inclusive() -> None:
    start, end = all_day_from_graph(
        {"dateTime": "2027-01-20T00:00:00.0000000", "timeZone": LA},
        {"dateTime": "2027-01-21T00:00:00.0000000", "timeZone": LA},
    )
    assert (start.date_time, end.date_time) == ("2027-01-20", "2027-01-20")


# -- recurrence ----------------------------------------------------------------------


def test_third_sunday_monthly_matches_the_documented_shape() -> None:
    recurrence = RecurrenceInput(
        pattern="relative_monthly", days_of_week=["sunday"], week_of_month="third"
    )
    assert recurrence_to_graph(recurrence, date(2026, 3, 15), LA) == {
        "pattern": {
            "type": "relativeMonthly",
            "interval": 1,
            "firstDayOfWeek": "sunday",
            "daysOfWeek": ["sunday"],
            "index": "third",
        },
        "range": {"startDate": "2026-03-15", "recurrenceTimeZone": LA, "type": "noEnd"},
    }


def test_weekly_until_a_date() -> None:
    recurrence = RecurrenceInput.model_validate(
        {
            "pattern": "weekly",
            "interval": 2,
            "days_of_week": ["tuesday", "thursday"],
            "ends": {"on_date": "2026-06-30"},
        }
    )
    graph = recurrence_to_graph(recurrence, date(2026, 3, 17), LA)
    assert graph["pattern"] == {
        "type": "weekly",
        "interval": 2,
        "firstDayOfWeek": "sunday",
        "daysOfWeek": ["tuesday", "thursday"],
    }
    assert graph["range"]["type"] == "endDate"
    assert graph["range"]["endDate"] == "2026-06-30"


def test_yearly_numbered() -> None:
    recurrence = RecurrenceInput.model_validate(
        {
            "pattern": "absolute_yearly",
            "day_of_month": 14,
            "month": 3,
            "ends": {"after_occurrences": 5},
        }
    )
    graph = recurrence_to_graph(recurrence, date(2026, 3, 14), LA)
    assert graph["pattern"]["dayOfMonth"] == 14
    assert graph["pattern"]["month"] == 3
    assert graph["range"] == {
        "startDate": "2026-03-14",
        "recurrenceTimeZone": LA,
        "type": "numbered",
        "numberOfOccurrences": 5,
    }


def test_recurrence_cannot_end_before_it_starts() -> None:
    recurrence = RecurrenceInput.model_validate(
        {"pattern": "daily", "ends": {"on_date": "2026-03-01"}}
    )
    with pytest.raises(ConversionError, match="before the first event"):
        recurrence_to_graph(recurrence, date(2026, 3, 14), LA)


def graph_recurrence(**pattern: Any) -> dict[str, Any]:
    """Graph fills every pattern field whether it applies or not."""
    base = {
        "type": "daily",
        "interval": 1,
        "month": 0,
        "dayOfMonth": 0,
        "daysOfWeek": [],
        "firstDayOfWeek": "sunday",
        "index": "first",
    }
    return {
        "pattern": base | pattern,
        "range": {
            "type": "noEnd",
            "startDate": "2026-03-15",
            "endDate": "0001-01-01",
            "recurrenceTimeZone": LA,
            "numberOfOccurrences": 0,
        },
    }


def test_recurrence_from_graph_keeps_only_fields_that_apply() -> None:
    out = recurrence_from_graph(
        graph_recurrence(type="relativeMonthly", daysOfWeek=["sunday"], index="third")
    )
    assert out is not None
    assert out.model_dump() == {
        "pattern": "relative_monthly",
        "interval": 1,
        "days_of_week": ["sunday"],
        "week_of_month": "third",
        "day_of_month": None,
        "month": None,
        "ends": None,
        "first_day_of_week": "sunday",
    }


def test_recurrence_from_graph_daily_ignores_filler() -> None:
    out = recurrence_from_graph(graph_recurrence())
    assert out is not None
    assert (out.days_of_week, out.week_of_month, out.day_of_month, out.month) == (
        None,
        None,
        None,
        None,
    )


def test_recurrence_from_graph_end_forms() -> None:
    value = graph_recurrence()
    value["range"] |= {"type": "endDate", "endDate": "2026-12-31"}
    out = recurrence_from_graph(value)
    assert out is not None
    assert out.model_dump()["ends"] == {"on_date": date(2026, 12, 31)}
    value["range"] |= {"type": "numbered", "numberOfOccurrences": 8}
    out = recurrence_from_graph(value)
    assert out is not None
    assert out.model_dump()["ends"] == {"after_occurrences": 8}


def test_recurrence_from_graph_none() -> None:
    assert recurrence_from_graph(None) is None


@pytest.mark.parametrize(
    "fields",
    [
        {"pattern": "weekly", "days_of_week": ["monday"], "interval": 3},
        {"pattern": "absolute_monthly", "day_of_month": 1, "ends": {"after_occurrences": 4}},
        {
            "pattern": "relative_yearly",
            "days_of_week": ["thursday"],
            "week_of_month": "fourth",
            "month": 11,
            "ends": {"on_date": "2030-11-30"},
        },
    ],
)
def test_recurrence_round_trip(fields: dict[str, Any]) -> None:
    given = RecurrenceInput.model_validate(fields)
    out = recurrence_from_graph(recurrence_to_graph(given, date(2026, 1, 5), LA))
    assert out is not None
    back = out.model_dump(exclude={"first_day_of_week"})
    assert RecurrenceInput.model_validate(back) == given


# -- location --------------------------------------------------------------------------


def test_location_name_only() -> None:
    assert location_to_graph(LocationInput(display_name=" Pottery Studio ")) == {
        "displayName": "Pottery Studio"
    }


def test_location_full_address_without_coordinates() -> None:
    location = LocationInput.model_validate(
        {
            "display_name": "Example Pottery Studio",
            "address": {
                "street": "123 Example St ",
                "city": "Springfield",
                "state": "WA",
                "postal_code": "98000",
                "country_or_region": "United States",
            },
        }
    )
    assert location_to_graph(location) == {
        "displayName": "Example Pottery Studio",
        "address": {
            "street": "123 Example St",
            "city": "Springfield",
            "state": "WA",
            "postalCode": "98000",
            "countryOrRegion": "United States",
        },
    }


def test_location_drops_blank_address_fields_and_sends_coordinates() -> None:
    location = LocationInput.model_validate(
        {
            "display_name": "Trailhead",
            "address": {"street": "  ", "city": "Springfield"},
            "coordinates": {"latitude": 47.5, "longitude": -122.25},
        }
    )
    assert location_to_graph(location) == {
        "displayName": "Trailhead",
        "address": {"city": "Springfield"},
        "coordinates": {"latitude": 47.5, "longitude": -122.25},
    }


def test_location_all_blank_address_is_omitted() -> None:
    location = LocationInput.model_validate({"display_name": "Home", "address": {"street": " "}})
    assert location_to_graph(location) == {"displayName": "Home"}


RESOLVED = {
    "displayName": "Example Pickleball Club",
    "locationUri": "https://www.bingapis.com/api/v6/localbusinesses/YN0000000000000000",
    "locationType": "default",
    "uniqueId": "Example Pickleball Club",
    "uniqueIdType": "private",
    "address": {
        "street": "1 Example Ave W",
        "city": "Springfield",
        "state": "WA",
        "countryOrRegion": "United States",
        "postalCode": "98000",
    },
    "coordinates": {"latitude": 47.65, "longitude": -122.37},
}


def test_location_from_graph_resolved() -> None:
    out = location_from_graph(RESOLVED)
    assert out is not None
    assert out.is_structured
    assert out.address is not None and out.address.postal_code == "98000"
    assert out.coordinates is not None and out.coordinates.latitude == 47.65


def test_location_from_graph_address_only_has_empty_coordinates() -> None:
    value = RESOLVED | {"locationUri": "", "coordinates": {}}
    out = location_from_graph(value)
    assert out is not None
    assert out.is_structured
    assert out.coordinates is None


def test_location_from_graph_name_only_with_null_address() -> None:
    value = {
        "displayName": "Grandma's house",
        "address": {
            "street": None,
            "city": None,
            "state": None,
            "countryOrRegion": None,
            "postalCode": None,
        },
        "coordinates": {"latitude": None, "longitude": None},
    }
    out = location_from_graph(value)
    assert out is not None
    assert (out.address, out.coordinates, out.is_structured) == (None, None, False)


@pytest.mark.parametrize("value", [None, {}, {"displayName": ""}, {"displayName": "  "}])
def test_location_from_graph_none(value: Any) -> None:
    assert location_from_graph(value) is None


# -- body ------------------------------------------------------------------------------


def test_render_body_one_fact_per_line() -> None:
    html = render_body(["Bring clay tools", "", "  Parking: <lot B> & street  "], BodyFormat())
    assert html == (
        '<div style="font-size:11pt">Bring clay tools<br>Parking: &lt;lot B&gt; &amp; street</div>'
    )


def test_render_body_splits_embedded_newlines() -> None:
    assert render_body(["one\n\ntwo\r\nthree"], BodyFormat()).count("<br>") == 2


def test_render_body_custom_format() -> None:
    body_format = BodyFormat(template="<p>{lines}</p>", line_separator="</p><p>")
    assert render_body(["a", "b"], body_format) == "<p>a</p><p>b</p>"


def test_render_body_empty() -> None:
    assert render_body([], BodyFormat()) == '<div style="font-size:11pt"></div>'


# -- events ----------------------------------------------------------------------------


def graph_event(**fields: Any) -> dict[str, Any]:
    base = {
        "id": "AAkALgAAAAAA-example-id=",
        "subject": "Example Pottery Class",
        "isAllDay": False,
        "start": {"dateTime": "2026-03-14T09:00:00.0000000", "timeZone": LA},
        "end": {"dateTime": "2026-03-14T11:00:00.0000000", "timeZone": LA},
        "location": RESOLVED,
        "categories": ["Classes"],
        "isReminderOn": True,
        "reminderMinutesBeforeStart": 15,
        "showAs": "busy",
        "type": "singleInstance",
        "seriesMasterId": None,
        "attendees": [],
        "webLink": "https://outlook.office365.com/owa/?itemid=example",
        "isOrganizer": True,
        "body": {"contentType": "html", "content": "<div>Bring clay tools</div>"},
        "recurrence": None,
    }
    return base | fields


def test_summary_from_graph_timed() -> None:
    out = summary_from_graph(graph_event())
    assert out.subject == "Example Pottery Class"
    assert (out.start.date_time, out.end.date_time) == ("2026-03-14T09:00", "2026-03-14T11:00")
    assert out.type == "single"
    assert out.reminder_minutes == 15
    assert out.location is not None and out.location.is_structured
    assert out.attendee_count == 0


def test_summary_from_graph_all_day_occurrence_without_reminder() -> None:
    out = summary_from_graph(
        graph_event(
            isAllDay=True,
            start={"dateTime": "2026-03-14T00:00:00.0000000", "timeZone": LA},
            end={"dateTime": "2026-03-16T00:00:00.0000000", "timeZone": LA},
            isReminderOn=False,
            type="occurrence",
            seriesMasterId="AAkALgAAAAAA-master=",
            location={"displayName": "", "address": {}, "coordinates": {}},
        )
    )
    assert (out.start.date_time, out.end.date_time) == ("2026-03-14", "2026-03-15")
    assert out.reminder_minutes is None
    assert out.type == "occurrence"
    assert out.series_master_id == "AAkALgAAAAAA-master="
    assert out.location is None


def test_summary_from_graph_series_master() -> None:
    assert summary_from_graph(graph_event(type="seriesMaster")).type == "series_master"


def test_detail_from_graph() -> None:
    event = graph_event(
        attendees=[
            {
                "type": "required",
                "status": {"response": "accepted", "time": "2026-03-01T00:00:00Z"},
                "emailAddress": {"name": "Alex Example", "address": "alex@example.com"},
            },
            {
                "type": "optional",
                "status": {"response": "none"},
                "emailAddress": {"name": "", "address": "sam@example.com"},
            },
        ],
        recurrence=graph_recurrence(type="weekly", daysOfWeek=["saturday"]),
    )
    out = detail_from_graph(event, warnings=["Category 'classes' was corrected to 'Classes'."])
    assert out.attendee_count == 2
    assert [(a.email, a.type, a.response, a.name) for a in out.attendees] == [
        ("alex@example.com", "required", "accepted", "Alex Example"),
        ("sam@example.com", "optional", "none", None),
    ]
    assert out.body_html == "<div>Bring clay tools</div>"
    assert out.recurrence is not None and out.recurrence.days_of_week == ["saturday"]
    assert out.is_organizer
    assert out.warnings == ["Category 'classes' was corrected to 'Classes'."]


ME = {"name": "Sam Example", "address": "sam@example.com"}


def attendee(name: str, address: str, response: str = "none") -> dict[str, Any]:
    return {
        "type": "required",
        "status": {"response": response},
        "emailAddress": {"name": name, "address": address},
    }


def test_the_organizer_is_not_counted_as_an_attendee() -> None:
    # The connector lists the organizer as an attendee (docs/graph-notes.md).
    event = graph_event(
        organizer={"emailAddress": ME}, attendees=[attendee("Sam Example", "SAM@example.com")]
    )
    assert summary_from_graph(event).attendee_count == 0
    detail = detail_from_graph(event)
    assert detail.attendee_count == 0
    assert detail.attendees == []


def test_other_attendees_are_counted() -> None:
    event = graph_event(
        organizer={"emailAddress": ME},
        attendees=[
            attendee("Sam Example", "sam@example.com"),
            attendee("Alex Example", "alex@example.com", "accepted"),
        ],
    )
    detail = detail_from_graph(event)
    assert detail.attendee_count == 1
    assert [a.email for a in detail.attendees] == ["alex@example.com"]


def test_attendees_of_someone_elses_meeting() -> None:
    # Invited by Alex: Alex (the organizer) isn't listed, the user is.
    event = graph_event(
        isOrganizer=False,
        organizer={"emailAddress": {"name": "Alex Example", "address": "alex@example.com"}},
        attendees=[
            attendee("Alex Example", "alex@example.com"),
            attendee("Sam Example", "sam@example.com", "accepted"),
        ],
    )
    detail = detail_from_graph(event)
    assert [a.email for a in detail.attendees] == ["sam@example.com"]
    # The organizer is still shown, in its own field.
    assert detail.organizer is not None
    assert (detail.organizer.name, detail.organizer.email) == ("Alex Example", "alex@example.com")
    assert detail.is_organizer is False


@pytest.mark.parametrize(
    "organizer",
    [None, {}, {"emailAddress": {}}, {"emailAddress": {"name": "No Address", "address": ""}}],
)
def test_organizer_without_an_address_is_null(organizer: Any) -> None:
    assert detail_from_graph(graph_event(organizer=organizer)).organizer is None


def test_organizer_without_a_name() -> None:
    detail = detail_from_graph(
        graph_event(organizer={"emailAddress": {"address": "sam@example.com"}})
    )
    assert detail.organizer is not None
    assert (detail.organizer.name, detail.organizer.email) == (None, "sam@example.com")

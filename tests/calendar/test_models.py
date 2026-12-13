from datetime import date
from typing import Any

import pytest
from pydantic import ValidationError

from m365_mcp.modules.calendar.models import (
    EndsAfter,
    EndsOnDate,
    EventTime,
    LocationInput,
    RecurrenceInput,
)

# -- EventTime -----------------------------------------------------------------


@pytest.mark.parametrize("value", ["2026-03-14T09:00", "2026-03-14T09:00:30"])
def test_event_time_accepts_local_wall_time(value: str) -> None:
    assert EventTime(date_time=value).date_time == value


@pytest.mark.parametrize(
    ("value", "message"),
    [
        ("2026-03-14T09:00Z", "has a UTC offset"),
        ("2026-03-14T09:00-08:00", "has a UTC offset"),
        ("2026-03-14", "has no time"),
        ("14/03/2026 9am", "is not a local date and time"),
    ],
)
def test_event_time_rejects(value: str, message: str) -> None:
    with pytest.raises(ValidationError, match=message):
        EventTime(date_time=value)


def test_event_time_zone_must_be_iana() -> None:
    assert EventTime(date_time="2026-03-14T09:00", time_zone="America/New_York").time_zone
    with pytest.raises(ValidationError, match="not an IANA time zone"):
        EventTime(date_time="2026-03-14T09:00", time_zone="Pacific Standard Time")


def test_inputs_reject_unknown_fields() -> None:
    with pytest.raises(ValidationError, match="Extra inputs are not permitted"):
        EventTime.model_validate({"date_time": "2026-03-14T09:00", "timezone": "UTC"})


# -- LocationInput -------------------------------------------------------------


def test_location_needs_a_name() -> None:
    with pytest.raises(ValidationError):
        LocationInput(display_name="")


def test_location_coordinates_in_range() -> None:
    with pytest.raises(ValidationError):
        LocationInput.model_validate(
            {"display_name": "Somewhere", "coordinates": {"latitude": 91, "longitude": 0}}
        )


# -- RecurrenceInput -----------------------------------------------------------


@pytest.mark.parametrize(
    "fields",
    [
        {"pattern": "daily"},
        {"pattern": "weekly", "days_of_week": ["monday", "thursday"], "interval": 2},
        {"pattern": "absolute_monthly", "day_of_month": 15},
        {"pattern": "relative_monthly", "days_of_week": ["sunday"], "week_of_month": "third"},
        {"pattern": "absolute_yearly", "day_of_month": 14, "month": 3},
        {
            "pattern": "relative_yearly",
            "days_of_week": ["thursday"],
            "week_of_month": "fourth",
            "month": 11,
        },
    ],
)
def test_valid_patterns(fields: dict[str, Any]) -> None:
    RecurrenceInput.model_validate(fields)


@pytest.mark.parametrize(
    ("fields", "message"),
    [
        ({"pattern": "weekly"}, "needs days_of_week"),
        ({"pattern": "relative_monthly", "days_of_week": ["sunday"]}, "needs week_of_month"),
        ({"pattern": "absolute_yearly", "day_of_month": 14}, "needs month"),
        ({"pattern": "daily", "days_of_week": ["monday"]}, "doesn't use days_of_week"),
        ({"pattern": "absolute_monthly", "day_of_month": 1, "month": 2}, "doesn't use month"),
        (
            {
                "pattern": "relative_monthly",
                "days_of_week": ["sunday", "monday"],
                "week_of_month": "first",
            },
            "exactly one day",
        ),
        ({"pattern": "weekly", "days_of_week": []}, "at least one day"),
        ({"pattern": "weekly", "days_of_week": ["monday", "monday"]}, "more than once"),
        ({"pattern": "weekly", "days_of_week": ["funday"]}, "Input should be"),
        ({"pattern": "absolute_monthly", "day_of_month": 32}, "less than or equal to 31"),
        ({"pattern": "daily", "interval": 0}, "greater than or equal to 1"),
        ({"pattern": "fortnightly"}, "Input should be"),
    ],
)
def test_invalid_patterns(fields: dict[str, Any], message: str) -> None:
    with pytest.raises(ValidationError, match=message):
        RecurrenceInput.model_validate(fields)


def test_ends_forms() -> None:
    def ends(value: Any) -> Any:
        return RecurrenceInput.model_validate({"pattern": "daily", "ends": value}).ends

    assert ends("never") == "never"
    assert ends({"on_date": "2026-12-31"}) == EndsOnDate(on_date=date(2026, 12, 31))
    assert ends({"after_occurrences": 10}) == EndsAfter(after_occurrences=10)
    assert RecurrenceInput(pattern="daily").ends == "never"
    with pytest.raises(ValidationError):
        ends({"after_occurrences": 0})
    with pytest.raises(ValidationError):
        ends("sometimes")

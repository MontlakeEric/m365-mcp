"""The ``[calendar]`` settings table.

Defaults the calendar tools apply when Claude leaves a field out, the body
format the server renders, guidance for Claude, and the allowlist of people
who may be invited to events.
"""

import re
import zoneinfo

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

from m365_mcp.settings import Settings

SECTION = "calendar"

LINES_PLACEHOLDER = "{lines}"

# Deliberately loose: it catches typos like a missing "@" or domain, and
# leaves real validation to Exchange.
_EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


class _Section(BaseModel):
    model_config = ConfigDict(extra="forbid", frozen=True)


class BodyFormat(_Section):
    """How ``body_lines`` become the event's HTML body."""

    template: str = f'<div style="font-size:11pt">{LINES_PLACEHOLDER}</div>'
    line_separator: str = "<br>"

    @field_validator("template")
    @classmethod
    def _one_placeholder(cls, value: str) -> str:
        if value.count(LINES_PLACEHOLDER) != 1:
            raise ValueError(f"must contain {LINES_PLACEHOLDER} exactly once")
        return value


class Invitee(_Section):
    """Someone calendar_update_attendees may invite."""

    name: str = Field(min_length=1)
    email: str

    @field_validator("name", "email")
    @classmethod
    def _strip(cls, value: str) -> str:
        return value.strip()

    @field_validator("email")
    @classmethod
    def _looks_like_email(cls, value: str) -> str:
        if not _EMAIL.match(value):
            raise ValueError(f"{value!r} is not an email address")
        return value


class CalendarSettings(_Section):
    time_zone: str = Field(description="IANA time zone used when a tool call gives none.")
    default_categories: list[str] = Field(default_factory=list)
    # Outlook's own default is 15 minutes.
    default_reminder_minutes: int = Field(default=15, ge=0)
    conventions: str = Field(
        default="", description="Free-text guidance added to the server instructions."
    )
    body: BodyFormat = BodyFormat()
    invitees: list[Invitee] = Field(default_factory=list)

    @field_validator("time_zone")
    @classmethod
    def _known_time_zone(cls, value: str) -> str:
        try:
            zoneinfo.ZoneInfo(value)
        except (zoneinfo.ZoneInfoNotFoundError, ValueError):
            raise ValueError(
                f"{value!r} is not an IANA time zone name (e.g. America/Los_Angeles)"
            ) from None
        return value

    @model_validator(mode="after")
    def _unique_invitees(self) -> "CalendarSettings":
        # Names and addresses are matched case-insensitively when Claude asks
        # to invite someone, so they must be unique in that sense too.
        for field in ("name", "email"):
            seen: set[str] = set()
            for invitee in self.invitees:
                key = getattr(invitee, field).casefold()
                if key in seen:
                    raise ValueError(
                        f"invitees: {field} {getattr(invitee, field)!r} is listed twice"
                    )
                seen.add(key)
        return self


def load_calendar_settings(settings: Settings) -> CalendarSettings:
    return settings.module_settings(SECTION, CalendarSettings)

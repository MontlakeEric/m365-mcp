"""The calendar tools Claude sees: descriptions, annotations, error mapping.

A thin layer over :mod:`service`; the rules live there.
"""

import functools
from collections.abc import Callable
from datetime import date
from typing import Annotated

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations
from pydantic import BaseModel, Field, ValidationError

from m365_mcp.auth import AuthError
from m365_mcp.graph import GraphError
from m365_mcp.modules import ModuleContext
from m365_mcp.modules.calendar import service
from m365_mcp.modules.calendar.convert import ConversionError
from m365_mcp.modules.calendar.models import (
    BodyLines,
    CategoryList,
    CreateResult,
    EventDetail,
    EventSummary,
    EventTime,
    LocationInput,
    NewEvent,
    RecurrenceInput,
    ShowAsInput,
)
from m365_mcp.modules.calendar.settings import CalendarSettings, load_calendar_settings

READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=True)
CREATES = ToolAnnotations(
    read_only_hint=False, destructive_hint=False, idempotent_hint=False, open_world_hint=True
)


def _tool_errors[**P, R](func: Callable[P, R]) -> Callable[P, R]:
    """Turn expected failures into ToolError, so Claude sees the message instead of a crash."""

    @functools.wraps(func)
    def wrapper(*args: P.args, **kwargs: P.kwargs) -> R:
        try:
            return func(*args, **kwargs)
        except (GraphError, AuthError, ConversionError, service.ServiceError) as exc:
            raise ToolError(str(exc)) from exc
        except ValidationError as exc:
            raise ToolError(describe_validation_error(exc)) from exc

    return wrapper


CREATE_DESCRIPTION = (
    "Create an event on your own calendar with categories, a reminder, a structured "
    "location and optional recurrence. Prefer this over the Microsoft 365 connector's "
    "outlook_create_event for events on the user's own calendar: only this tool applies the "
    "user's default categories and reminder, body format and conventions. It never sends "
    "invitations; to invite family members, finish the event first and then use "
    "calendar_update_attendees. Timed events take start and end as local time plus an IANA "
    "time zone, and the two may differ (a flight from America/New_York to "
    "America/Los_Angeles). All-day events take is_all_day: true with start_date and end_date, "
    "end inclusive: a single day is start_date = end_date. For a location, give the name and "
    "full street address; Outlook then shows the place card with directions (coordinates are "
    "optional). Pass the body as body_lines, one fact per line, with no HTML; the server "
    "formats it. If categories or the reminder are omitted, the user's defaults apply. "
    "Recurrence example, third Sunday of every month: {pattern: 'relative_monthly', "
    "days_of_week: ['sunday'], week_of_month: 'third'}; the start must be the first "
    "occurrence. If an event with the same subject and start already exists, nothing is "
    "created and the existing event is returned with created: false; tell the user, and only "
    "retry with allow_duplicate: true if they confirm they want a second copy."
)


def with_user_context(description: str, settings: CalendarSettings) -> str:
    """Add the user's time zone and conventions to a tool description.

    Some clients (the Claude desktop app relaying to claude.ai chats) pass tool
    descriptions on but drop the server instructions, so anything Claude must
    follow when creating or changing events also goes in the description of
    the tools that do it. Built at registration from local settings, so
    nothing personal is in the code.
    """
    parts = [description, f"The user's time zone is {settings.time_zone}."]
    if conventions := settings.conventions.strip():
        parts.append(f"Follow the user's calendar conventions:\n{conventions}")
    return "\n\n".join(parts)


def describe_validation_error(exc: ValidationError) -> str:
    """One line per problem, naming the field, without pydantic's boilerplate."""
    problems = []
    for error in exc.errors():
        field = ".".join(str(part) for part in error["loc"])
        message = error["msg"].removeprefix("Value error, ")
        problems.append(f"{field}: {message}" if field else message)
    return "Invalid input: " + "; ".join(problems)


class SearchResult(BaseModel):
    events: list[EventSummary]
    truncated: bool = Field(
        description="True if more events matched than were returned; narrow the range or text."
    )


EventId = Annotated[
    str,
    Field(description="An event id from this server or the Microsoft 365 connector."),
]


def register_tools(server: MCPServer, context: ModuleContext) -> None:
    settings = load_calendar_settings(context.settings)
    # Times come back in the user's zone instead of UTC.
    graph = context.graph.with_time_zone(settings.time_zone)

    @server.tool(
        name="calendar_list_categories",
        title="List Outlook categories",
        annotations=READ_ONLY,
        description=(
            "List the Outlook categories defined for this mailbox (name and color). Use this "
            "to find the exact category names before setting categories on an event."
        ),
    )
    @_tool_errors
    def calendar_list_categories() -> CategoryList:
        return CategoryList(categories=service.list_categories(graph))

    @server.tool(
        name="calendar_search_events",
        title="Search calendar events",
        annotations=READ_ONLY,
        description=(
            "Find events on your own calendar in a date range, with optional text that matches "
            "the subject or location name (case-insensitive). Returns categories, reminder and "
            "structured location (address/coordinates), which outlook_calendar_search doesn't "
            "show. Times are in the user's time zone; all-day events have dates with an "
            "inclusive end date. Recurring series appear as individual occurrences: use "
            "series_master_id to change the whole series, or an occurrence's own id to change "
            "just that occurrence. Prefer a narrow date range or text, since a wide range "
            "easily hits the limit. To find a resolved location to reuse, search past events "
            "by place name with has_structured_location: true."
        ),
    )
    @_tool_errors
    def calendar_search_events(
        start_date: Annotated[date, Field(description="First day, 'YYYY-MM-DD'.")],
        end_date: Annotated[
            date, Field(description="Last day, inclusive, 'YYYY-MM-DD'. At most two years.")
        ],
        text: Annotated[
            str | None,
            Field(
                description=(
                    "A phrase to find (case-insensitive substring) in the subject or location name."
                )
            ),
        ] = None,
        has_structured_location: Annotated[
            bool | None,
            Field(
                description="true: only events with an address/coordinates; false: only without."
            ),
        ] = None,
        limit: Annotated[int, Field(ge=1, le=200, description="Most events to return.")] = 50,
    ) -> SearchResult:
        events, truncated = service.search_events(
            graph,
            start_date=start_date,
            end_date=end_date,
            time_zone=settings.time_zone,
            text=text,
            has_structured_location=has_structured_location,
            limit=limit,
        )
        return SearchResult(events=events, truncated=truncated)

    @server.tool(
        name="calendar_create_event",
        title="Create a calendar event",
        annotations=CREATES,
        description=with_user_context(CREATE_DESCRIPTION, settings),
    )
    @_tool_errors
    def calendar_create_event(
        subject: Annotated[str, Field(description="The event title.")],
        start: Annotated[
            EventTime | None, Field(description="Timed events: when it starts.")
        ] = None,
        end: Annotated[EventTime | None, Field(description="Timed events: when it ends.")] = None,
        is_all_day: bool = False,
        start_date: Annotated[
            date | None, Field(description="All-day events: first day, 'YYYY-MM-DD'.")
        ] = None,
        end_date: Annotated[
            date | None,
            Field(description="All-day events: last day, inclusive. Defaults to start_date."),
        ] = None,
        location: LocationInput | None = None,
        categories: Annotated[
            list[str] | None,
            Field(
                description=(
                    "Category names. Omit for the user's defaults; [] for none. Unknown names "
                    "are kept but reported."
                )
            ),
        ] = None,
        reminder_minutes: Annotated[
            int | None,
            Field(
                ge=0,
                le=40320,
                description="Minutes before start; 0 = at start. Omit for the user's default.",
            ),
        ] = None,
        reminder_off: Annotated[bool, Field(description="No reminder at all.")] = False,
        show_as: Annotated[ShowAsInput, Field(description="Free/busy status.")] = "busy",
        body_lines: BodyLines | None = None,
        recurrence: Annotated[
            RecurrenceInput | None, Field(description="Makes a recurring series.")
        ] = None,
        allow_duplicate: Annotated[
            bool,
            Field(description="Create even if the same subject already starts at that time."),
        ] = False,
    ) -> CreateResult:
        new = NewEvent(
            subject=subject,
            start=start,
            end=end,
            is_all_day=is_all_day,
            start_date=start_date,
            end_date=end_date,
            location=location,
            categories=categories,
            reminder_minutes=reminder_minutes,
            reminder_off=reminder_off,
            show_as=show_as,
            body_lines=body_lines,
            recurrence=recurrence,
            allow_duplicate=allow_duplicate,
        )
        return service.create_event(graph, settings, new)

    @server.tool(
        name="calendar_get_event",
        title="Get a calendar event",
        annotations=READ_ONLY,
        description=(
            "Get one event's full details: body, structured location, recurrence pattern, "
            "categories, reminder and attendees with their responses. Use before updating an "
            "event when you need its current values."
        ),
    )
    @_tool_errors
    def calendar_get_event(event_id: EventId) -> EventDetail:
        return service.get_event(graph, event_id)


def build_instructions(settings: CalendarSettings) -> str:
    """The calendar part of the server instructions, from local settings."""
    lines = [
        "## Calendar",
        f"The user's time zone is {settings.time_zone}.",
        "Create events with calendar_create_event, not the Microsoft 365 connector, so the "
        "user's defaults and body format apply. Use this server's calendar_* tools when "
        "categories, reminders or structured locations (address, coordinates) matter. Event "
        "ids are shared with the connector, which remains the way to delete events.",
    ]
    if settings.conventions.strip():
        lines += ["", "The user's calendar conventions:", settings.conventions.strip()]
    return "\n".join(lines)

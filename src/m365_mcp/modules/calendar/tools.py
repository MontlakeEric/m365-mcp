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
from pydantic import BaseModel, Field

from m365_mcp.auth import AuthError
from m365_mcp.graph import GraphError
from m365_mcp.modules import ModuleContext
from m365_mcp.modules.calendar import service
from m365_mcp.modules.calendar.convert import ConversionError
from m365_mcp.modules.calendar.models import CategoryList, EventDetail, EventSummary
from m365_mcp.modules.calendar.settings import CalendarSettings, load_calendar_settings

READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=True)


def _tool_errors[**P, R](func: Callable[P, R]) -> Callable[P, R]:
    """Turn expected failures into ToolError, so Claude sees the message instead of a crash."""

    @functools.wraps(func)
    def wrapper(*args: P.args, **kwargs: P.kwargs) -> R:
        try:
            return func(*args, **kwargs)
        except (GraphError, AuthError, ConversionError, service.ServiceError) as exc:
            raise ToolError(str(exc)) from exc

    return wrapper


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
        "Use this server's calendar_* tools when categories, reminders or structured "
        "locations (address, coordinates) matter. Event ids are shared with the Microsoft 365 "
        "connector, which remains the way to delete events.",
    ]
    if settings.conventions.strip():
        lines += ["", "The user's calendar conventions:", settings.conventions.strip()]
    return "\n".join(lines)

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
    AttendeesResult,
    AttendeeType,
    BodyLines,
    CategoryList,
    CopyLocationResult,
    CreateResult,
    EventDetail,
    EventSummary,
    EventTime,
    EventUpdate,
    LocationInput,
    NewEvent,
    RecurrenceInput,
    ShowAsInput,
    UpdateResult,
)
from m365_mcp.modules.calendar.settings import CalendarSettings, load_calendar_settings

READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=True)
CREATES = ToolAnnotations(
    read_only_hint=False, destructive_hint=False, idempotent_hint=False, open_world_hint=True
)
UPDATES = ToolAnnotations(
    read_only_hint=False, destructive_hint=False, idempotent_hint=True, open_world_hint=True
)
# Destructive because it emails people (invitations and cancellations).
SENDS_EMAIL = ToolAnnotations(
    read_only_hint=False, destructive_hint=True, idempotent_hint=True, open_world_hint=True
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

UPDATE_DESCRIPTION = (
    "Change fields on an existing event on your own calendar; anything you leave out stays "
    "as it is. Prefer this over the Microsoft 365 connector's outlook_update_event for events "
    "on the user's own calendar: only this tool checks category names, formats the body the "
    "user's way and keeps an address/coordinates location from being replaced by plain text. "
    "Ids from calendar_search_events and from the connector both work. To change the time, "
    "give both start and end (timed, local time plus an optional IANA time zone) or "
    "start_date and end_date (all-day, end inclusive); this also turns an all-day "
    "placeholder into a timed event and back. For a recurring event, pass an occurrence's own "
    "id to change just that one occurrence (for example to move it, or change its show-as, "
    "location or categories), or its series_master_id to change the whole series; the result's "
    "scope says which was changed. A whole series can move to another time of day but not to "
    "other dates, and its recurrence pattern can't be changed. Changing a whole series' time "
    "would undo every occurrence that was moved, changed or deleted on its own (deleted ones "
    "come back), so if the series has any, the tool changes nothing and lists them: show the "
    "user that list and, only if they confirm, retry with reset_exceptions: true. To delete "
    "a single occurrence, use the Microsoft 365 connector's outlook_delete_event with the "
    "occurrence's id. "
    "categories replaces the list; add_categories and remove_categories edit it. body_lines "
    "replaces the whole body (one fact per line, no HTML). This tool never adds or removes "
    "attendees. If the event already has attendees, every change emails them an update, so "
    "make all edits before inviting people. It won't replace an address/coordinates location "
    "with a name only unless replace_structured_location is true."
)

COPY_LOCATION_DESCRIPTION = (
    "Copy the full location (name, address, coordinates and Outlook's place link) from one "
    "event to another, so the target shows the same place card with directions. Prefer this "
    "over retyping a location or copying it with the Microsoft 365 connector's "
    "outlook_update_event: only this copies every field exactly, including Outlook's place "
    "link. Use it to reuse a place Outlook resolved before; for a new place, give a name and "
    "full street address to calendar_create_event or calendar_update_event instead. Find a "
    "source with calendar_search_events and has_structured_location: true; the source is only "
    "read. For a recurring target, pass an occurrence's own id to change just that "
    "occurrence, or its series_master_id to change the whole series (occurrences changed on "
    "their own keep those changes). It won't replace a target location that has an address "
    "or coordinates unless replace_structured_location is true. If the target has attendees, "
    "changing it emails them an update."
)

ATTENDEES_DESCRIPTION = (
    "Invite people to an event on your own calendar, or remove them. Always use this tool "
    "for invitations: never set attendees with the Microsoft 365 connector's "
    "outlook_create_event or outlook_update_event, because only this tool checks the user's "
    "invite allowlist and leaves everyone else on the event untouched. Each person added gets "
    "an invitation email, and each person removed gets a cancellation email, sent from the "
    "user's mailbox. Before calling, show the user the event (subject and date) and the exact "
    "people to add or remove, and wait for them to confirm; never invite anyone the user "
    "didn't ask for. Give people by email address or by their name on the allowlist "
    "(case-insensitive). Only people on the user's invite allowlist can be added or removed; "
    "if anyone isn't on it, the whole call is refused and nothing is sent. Works only on "
    "events the user organizes: a single event, or a whole recurring series by its "
    "series_master_id (an occurrence's own id is refused). On a series, each person added "
    "or removed also gets one extra email per occurrence moved or changed on its own "
    "(calendar_search_events shows those as type 'exception'), so tell the user how many "
    "emails to expect before calling. Someone already invited, or not "
    "on the event when removing, is reported as unchanged and not emailed again. Do this as "
    "the last step: once people are invited, every change to the event emails them an update."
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
            "inclusive end date. Recurring series appear as individual occurrences: with "
            "calendar_update_event, use series_master_id to change the whole series, or an "
            "occurrence's own id to change just that occurrence. Prefer a narrow date range or "
            "text, since a wide range easily hits the limit. To find a resolved location to "
            "reuse, search past events by place name with has_structured_location: true."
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
        name="calendar_update_event",
        title="Update a calendar event",
        annotations=UPDATES,
        description=with_user_context(UPDATE_DESCRIPTION, settings),
    )
    @_tool_errors
    def calendar_update_event(
        event_id: Annotated[
            str,
            Field(
                description=(
                    "The event to change: a single event, an occurrence's own id (changes only "
                    "that occurrence) or a series_master_id (changes the whole series)."
                )
            ),
        ],
        subject: Annotated[str | None, Field(description="New title.")] = None,
        start: Annotated[EventTime | None, Field(description="New start; give end too.")] = None,
        end: Annotated[EventTime | None, Field(description="New end; give start too.")] = None,
        is_all_day: Annotated[
            bool | None,
            Field(
                description=(
                    "Optional; implied by the times given (start/end: timed; start_date: all-day)."
                )
            ),
        ] = None,
        start_date: Annotated[
            date | None, Field(description="All-day: new first day, 'YYYY-MM-DD'.")
        ] = None,
        end_date: Annotated[
            date | None,
            Field(description="All-day: new last day, inclusive. Defaults to start_date."),
        ] = None,
        location: Annotated[
            LocationInput | None, Field(description="New location (name and full address).")
        ] = None,
        replace_structured_location: Annotated[
            bool,
            Field(
                description=(
                    "Allow a name-only location to replace one with an address/coordinates."
                )
            ),
        ] = False,
        reset_exceptions: Annotated[
            bool,
            Field(
                description=(
                    "Series time changes only: allow undoing occurrences moved, changed or "
                    "deleted on their own. Only after the user confirmed the listed ones."
                )
            ),
        ] = False,
        categories: Annotated[
            list[str] | None,
            Field(description="Replaces the category list; [] for none."),
        ] = None,
        add_categories: Annotated[
            list[str] | None, Field(description="Categories to add to the current ones.")
        ] = None,
        remove_categories: Annotated[
            list[str] | None, Field(description="Categories to remove (case-insensitive).")
        ] = None,
        reminder_minutes: Annotated[
            int | None,
            Field(ge=0, le=40320, description="Turn the reminder on, this many minutes before."),
        ] = None,
        reminder_off: Annotated[bool, Field(description="Turn the reminder off.")] = False,
        show_as: Annotated[ShowAsInput | None, Field(description="Free/busy status.")] = None,
        body_lines: Annotated[
            list[str] | None,
            Field(
                description=("Replaces the whole body: one fact per item, plain text (no HTML).")
            ),
        ] = None,
    ) -> UpdateResult:
        update = EventUpdate(
            subject=subject,
            start=start,
            end=end,
            is_all_day=is_all_day,
            start_date=start_date,
            end_date=end_date,
            location=location,
            replace_structured_location=replace_structured_location,
            reset_exceptions=reset_exceptions,
            categories=categories,
            add_categories=add_categories,
            remove_categories=remove_categories,
            reminder_minutes=reminder_minutes,
            reminder_off=reminder_off,
            show_as=show_as,
            body_lines=body_lines,
        )
        return service.update_event(graph, settings, event_id, update)

    @server.tool(
        name="calendar_copy_location",
        title="Copy a location between events",
        annotations=UPDATES,
        description=with_user_context(COPY_LOCATION_DESCRIPTION, settings),
    )
    @_tool_errors
    def calendar_copy_location(
        source_event_id: Annotated[
            str, Field(description="The event whose location to copy (only read).")
        ],
        target_event_id: Annotated[
            str,
            Field(
                description=(
                    "The event to change: a single event, an occurrence's own id (only that "
                    "occurrence) or a series_master_id (the whole series)."
                )
            ),
        ],
        replace_structured_location: Annotated[
            bool,
            Field(description="Allow replacing a target location that has an address/coordinates."),
        ] = False,
    ) -> CopyLocationResult:
        return service.copy_location(
            graph,
            source_event_id,
            target_event_id,
            replace_structured_location=replace_structured_location,
        )

    @server.tool(
        name="calendar_update_attendees",
        title="Invite or remove event attendees",
        annotations=SENDS_EMAIL,
        description=with_user_context(ATTENDEES_DESCRIPTION, settings),
    )
    @_tool_errors
    def calendar_update_attendees(
        event_id: Annotated[
            str,
            Field(
                description=(
                    "A single event or a series_master_id (the whole series); not an "
                    "occurrence's own id."
                )
            ),
        ],
        add: Annotated[
            list[str] | None,
            Field(description="People to invite: email addresses or allowlist names."),
        ] = None,
        remove: Annotated[
            list[str] | None,
            Field(description="People to remove: email addresses or allowlist names."),
        ] = None,
        attendee_type: Annotated[
            AttendeeType, Field(description="For people added: required or optional.")
        ] = "required",
    ) -> AttendeesResult:
        return service.update_attendees(
            graph,
            settings,
            event_id,
            add=add or [],
            remove=remove or [],
            attendee_type=attendee_type,
        )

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
        "Create events with calendar_create_event and change them with calendar_update_event, "
        "not the Microsoft 365 connector, so the user's defaults and body format apply. Use "
        "this server's calendar_* tools when categories, reminders or structured locations "
        "(address, coordinates) matter. Event "
        "ids are shared with the connector, which remains the way to delete events.",
    ]
    if settings.conventions.strip():
        lines += ["", "The user's calendar conventions:", settings.conventions.strip()]
    return "\n".join(lines)

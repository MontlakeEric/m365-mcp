"""The calendar tools Claude sees: descriptions, annotations, error mapping.

A thin layer over :mod:`service`; the rules live there.
"""

import functools
from collections.abc import Callable

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

from m365_mcp.auth import AuthError
from m365_mcp.graph import GraphError
from m365_mcp.modules import ModuleContext
from m365_mcp.modules.calendar import service
from m365_mcp.modules.calendar.models import CategoryList
from m365_mcp.modules.calendar.settings import CalendarSettings

READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=True)


def _tool_errors[**P, R](func: Callable[P, R]) -> Callable[P, R]:
    """Turn expected failures into ToolError, so Claude sees the message instead of a crash."""

    @functools.wraps(func)
    def wrapper(*args: P.args, **kwargs: P.kwargs) -> R:
        try:
            return func(*args, **kwargs)
        except (GraphError, AuthError) as exc:
            raise ToolError(str(exc)) from exc

    return wrapper


def register_tools(server: MCPServer, context: ModuleContext) -> None:
    graph = context.graph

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


def build_instructions(settings: CalendarSettings) -> str:
    """The calendar part of the server instructions, from local settings."""
    lines = [
        "## Calendar",
        f"The user's time zone is {settings.time_zone}.",
        "Use the calendar_* tools of this server for categories. The Microsoft 365 connector "
        "remains fine for reading and deleting events.",
    ]
    if settings.conventions.strip():
        lines += ["", "The user's calendar conventions:", settings.conventions.strip()]
    return "\n".join(lines)

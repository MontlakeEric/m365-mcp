"""Outlook calendar tools (phase 1)."""

from mcp.server import MCPServer

from m365_mcp.modules import ModuleContext

# Calendars.ReadWrite covers reading, creating and updating events, including
# invitations. MailboxSettings.Read is for the category list.
SCOPES = ("Calendars.ReadWrite", "MailboxSettings.Read")

# The tools are imported inside the functions below so that reading SCOPES
# (auth does, for `m365-mcp login`) doesn't load the whole module.


def instructions(context: ModuleContext) -> str:
    """The calendar part of the server instructions. Validates [calendar] too."""
    from m365_mcp.modules.calendar.settings import load_calendar_settings
    from m365_mcp.modules.calendar.tools import build_instructions

    return build_instructions(load_calendar_settings(context.settings))


def register(server: MCPServer, context: ModuleContext) -> None:
    """Add the calendar tools to ``server``."""
    from m365_mcp.modules.calendar.tools import register_tools

    register_tools(server, context)

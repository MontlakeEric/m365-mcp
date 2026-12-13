"""Builds the MCP server from local settings.

Each enabled module (``m365_mcp.modules.<name>``) contributes a section to
the server instructions Claude sees, then registers its tools.
"""

import logging

from mcp.server import MCPServer

from m365_mcp import __version__
from m365_mcp.graph import GraphClient
from m365_mcp.modules import ModuleContext, load_module
from m365_mcp.settings import Settings

log = logging.getLogger(__name__)

SERVER_NAME = "m365-mcp"

BASE_INSTRUCTIONS = (
    "Tools for the user's Microsoft 365 account through Microsoft Graph. They run "
    "alongside the Microsoft 365 connector and cover what it can't do."
)


def build_server(settings: Settings, graph: GraphClient) -> MCPServer:
    """Create the MCP server with the tools of every enabled module."""
    context = ModuleContext(settings=settings, graph=graph)
    modules = [(name, load_module(name)) for name in settings.modules.enabled]
    sections = [BASE_INSTRUCTIONS]
    sections += [section for _, module in modules if (section := module.instructions(context))]
    server = MCPServer(SERVER_NAME, version=__version__, instructions="\n\n".join(sections))
    for name, module in modules:
        module.register(server, context)
        log.info("Loaded module %s", name)
    return server

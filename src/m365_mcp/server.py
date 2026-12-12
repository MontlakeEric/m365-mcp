"""Builds the MCP server.

For now this creates a server with no tools. Later steps add the module loader
(one package per Microsoft 365 area under ``m365_mcp.modules``) and the
server instructions built from local settings.
"""

from mcp.server import MCPServer

from m365_mcp import __version__

SERVER_NAME = "m365-mcp"


def build_server() -> MCPServer:
    """Create the MCP server with the tools of every enabled module."""
    return MCPServer(SERVER_NAME, version=__version__)

"""Command-line entry point: ``m365-mcp [serve]``.

The Claude desktop app runs ``m365-mcp serve`` and talks to it over stdio.
``login``, ``logout`` and ``whoami`` are added with auth in a later step.
"""

import argparse
import logging
import sys

from m365_mcp import __version__
from m365_mcp.server import build_server


def _configure_logging() -> None:
    # Over stdio, stdout carries the JSON-RPC messages, so any stray output
    # there breaks the connection. All logging goes to stderr instead.
    logging.basicConfig(
        stream=sys.stderr,
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="m365-mcp",
        description="Local MCP server for Microsoft 365 (Microsoft Graph).",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", metavar="command")
    commands.add_parser("serve", help="run the MCP server over stdio (the default)")
    return parser


def main(argv: list[str] | None = None) -> None:
    args = _build_parser().parse_args(argv)
    _configure_logging()
    if args.command in (None, "serve"):
        build_server().run(transport="stdio")


if __name__ == "__main__":
    main()

"""Feature modules, one package per Microsoft 365 area (``calendar``, later ``tasks``, ``mail``).

A module is a package ``m365_mcp.modules.<name>`` that defines:

- ``SCOPES``: the delegated Graph scopes it needs (see :mod:`m365_mcp.auth`)
- ``instructions(context) -> str``: its part of the server instructions
  Claude sees (may be empty); also where it validates its settings table
- ``register(server, context)``: adds its tools to the server

The server imports each module named in ``modules.enabled``, so adding one
means adding a folder and enabling it in settings.
"""

import importlib
from collections.abc import Sequence
from dataclasses import dataclass
from typing import Protocol

from mcp.server import MCPServer

from m365_mcp.graph import GraphClient
from m365_mcp.settings import Settings


@dataclass(frozen=True)
class ModuleContext:
    """What every module gets: the settings and a signed-in Graph client."""

    settings: Settings
    graph: GraphClient


class Module(Protocol):
    SCOPES: Sequence[str]

    def instructions(self, context: ModuleContext) -> str: ...

    def register(self, server: MCPServer, context: ModuleContext) -> None: ...


class UnknownModuleError(Exception):
    """``modules.enabled`` names a module that doesn't exist."""


def load_module(name: str) -> Module:
    """Import ``m365_mcp.modules.<name>``."""
    full_name = f"{__name__}.{name}"
    try:
        module = importlib.import_module(full_name)
    except ModuleNotFoundError as exc:
        if exc.name != full_name:  # the module exists but one of its imports is missing
            raise
        raise UnknownModuleError(f"Unknown module {name!r} in modules.enabled.") from None
    return module  # type: ignore[return-value]

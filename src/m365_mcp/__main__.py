"""Command-line entry point: ``m365-mcp [serve | login | logout | whoami]``.

The Claude desktop app runs ``m365-mcp serve`` and talks to it over stdio.
``login``, ``logout`` and ``whoami`` are for you, in a terminal.
"""

import argparse
import logging
import logging.handlers
import os
import sys
from pathlib import Path

from m365_mcp import __version__
from m365_mcp.auth import Authenticator, AuthError, scopes_for_modules
from m365_mcp.graph import GraphClient, GraphError
from m365_mcp.server import build_server
from m365_mcp.settings import (
    SettingsError,
    find_settings_file,
    load_settings,
    settings_file_source,
)

log = logging.getLogger("m365_mcp")

LOG_LEVEL = logging.INFO
LOG_FORMAT = "%(asctime)s %(levelname)s %(name)s: %(message)s"

# `serve` also logs here, so you can check what the server did without
# knowing where the (packaged) desktop app keeps its own MCP logs. Outside
# AppData for the same reason as the token cache.
SERVER_LOG = Path.home() / ".m365-mcp" / "server.log"

# Libraries whose INFO/DEBUG output breaks our logging rules: httpx and
# httpcore log full request URLs (query strings hold event subjects and
# dates), and msal logs the full authorize URL. Their warnings still show.
NOISY_LOGGERS = ("httpx", "httpcore", "msal", "msal_extensions", "urllib3")


def _configure_logging(log_file: Path | None = None) -> None:
    # Over stdio, stdout carries the JSON-RPC messages, so any stray output
    # there breaks the connection. Logging goes to stderr (and the log file).
    handlers: list[logging.Handler] = [logging.StreamHandler(sys.stderr)]
    if log_file is not None:
        try:
            log_file.parent.mkdir(parents=True, exist_ok=True)
            handlers.append(
                logging.handlers.RotatingFileHandler(
                    log_file, maxBytes=1_000_000, backupCount=3, encoding="utf-8"
                )
            )
        except OSError as exc:
            print(f"Can't write the log file {log_file}: {exc}", file=sys.stderr)
    logging.basicConfig(handlers=handlers, level=LOG_LEVEL, format=LOG_FORMAT)
    for name in NOISY_LOGGERS:
        logging.getLogger(name).setLevel(logging.WARNING)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="m365-mcp",
        description="Local MCP server for Microsoft 365 (Microsoft Graph).",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", metavar="command")
    commands.add_parser("serve", help="run the MCP server over stdio (the default)")
    commands.add_parser("login", help="sign in through the browser and cache the tokens")
    commands.add_parser("logout", help="remove the signed-in account from the token cache")
    commands.add_parser("whoami", help="show the signed-in account, using the cached tokens")
    return parser


def _serve() -> None:
    log.info(
        "m365-mcp %s starting: %s (python %s, pid %d)",
        __version__,
        sys.argv[0],
        sys.executable,
        os.getpid(),
    )
    path = find_settings_file()
    log.info("Settings file: %s (%s)", path, settings_file_source())
    settings = load_settings(path)
    cache = settings.paths.token_cache
    found = "found" if cache.exists() else "not found: run `m365-mcp login`"
    log.info("Token cache: %s (%s)", cache, found)
    auth = Authenticator(
        settings.auth, scopes_for_modules(settings.modules.enabled), cache_path=cache
    )
    with GraphClient(auth.token) as graph:
        server = build_server(settings, graph)
        log.info("Serving over stdio")
        server.run(transport="stdio")


def _authenticator() -> Authenticator:
    settings = load_settings()
    print(f"Settings: {settings.source}", file=sys.stderr)
    return Authenticator(
        settings.auth,
        scopes_for_modules(settings.modules.enabled),
        cache_path=settings.paths.token_cache,
    )


def _login() -> None:
    auth = _authenticator()
    print("Opening your browser to sign in...", file=sys.stderr)
    result = auth.interactive()
    username = result.get("id_token_claims", {}).get("preferred_username", "(unknown account)")
    print(f"Signed in as {username}.")
    print(f"Granted scopes: {_scopes(result)}")


def _logout() -> None:
    removed = _authenticator().logout()
    if removed:
        print(f"Signed out: {', '.join(removed)}.")
    else:
        print("No account was signed in.")


def _whoami() -> None:
    auth = _authenticator()
    # No browser here: whoami reports on the cache as it is.
    result = auth.silent()
    if result is None:
        raise AuthError("Not signed in. Run `m365-mcp login`.")
    with GraphClient(lambda: result["access_token"]) as graph:
        me = graph.get("/me", params={"$select": "displayName,userPrincipalName,mail"})
    print(f"Name:   {me.get('displayName')}")
    print(f"UPN:    {me.get('userPrincipalName')}")
    print(f"Mail:   {me.get('mail')}")
    print(f"Scopes: {_scopes(result)}")


def _scopes(result: dict) -> str:
    scope = result.get("scope", "")
    return " ".join(scope) if isinstance(scope, list) else scope


COMMANDS = {"serve": _serve, "login": _login, "logout": _logout, "whoami": _whoami}


def main(argv: list[str] | None = None) -> None:
    args = _build_parser().parse_args(argv)
    command = args.command or "serve"
    _configure_logging(SERVER_LOG if command == "serve" else None)
    try:
        COMMANDS[command]()
    except (SettingsError, AuthError, GraphError) as exc:
        if command == "serve":
            log.error("Can't start: %s", exc)
        else:
            print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()

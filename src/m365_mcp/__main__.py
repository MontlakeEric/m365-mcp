"""Command-line entry point: ``m365-mcp [serve | login | logout | whoami]``.

The Claude desktop app runs ``m365-mcp serve`` and talks to it over stdio.
``login``, ``logout`` and ``whoami`` are for you, in a terminal.
"""

import argparse
import logging
import sys

from m365_mcp import __version__
from m365_mcp.auth import Authenticator, AuthError, scopes_for_modules
from m365_mcp.graph import GraphClient, GraphError
from m365_mcp.server import build_server
from m365_mcp.settings import SettingsError, load_settings

LOG_LEVEL = logging.INFO

# Libraries whose INFO/DEBUG output breaks our logging rules: httpx and
# httpcore log full request URLs (query strings hold event subjects and
# dates), and msal logs the full authorize URL. Their warnings still show.
NOISY_LOGGERS = ("httpx", "httpcore", "msal", "msal_extensions", "urllib3")


def _configure_logging() -> None:
    # Over stdio, stdout carries the JSON-RPC messages, so any stray output
    # there breaks the connection. All logging goes to stderr instead.
    logging.basicConfig(
        stream=sys.stderr,
        level=LOG_LEVEL,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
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


COMMANDS = {"login": _login, "logout": _logout, "whoami": _whoami}


def main(argv: list[str] | None = None) -> None:
    args = _build_parser().parse_args(argv)
    _configure_logging()
    if args.command in (None, "serve"):
        build_server().run(transport="stdio")
        return
    try:
        COMMANDS[args.command]()
    except (SettingsError, AuthError, GraphError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()

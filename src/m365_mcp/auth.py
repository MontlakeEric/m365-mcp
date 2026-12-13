"""Signing in to Microsoft Entra with MSAL, and keeping the tokens encrypted.

- The token cache is a file encrypted with DPAPI (``msal-extensions``), locked
  so ``m365-mcp login`` and a running server can share it. There is no
  plaintext fallback: if the cache can't be encrypted, sign-in stops.
- ``m365-mcp login`` signs in through the browser (``http://localhost``
  loopback). After that the server gets tokens silently from the cache.
- If a silent token isn't available (first run, a new module's scope, an
  expired refresh token), the server opens the browser itself and waits up
  to two minutes. If that fails, the error tells Claude to ask you to run
  ``m365-mcp login``.
- Each enabled module declares the Graph scopes it needs in ``SCOPES``; the
  server asks for the union.

Tokens are never logged or put in error messages.
"""

import logging
from collections.abc import Iterable
from pathlib import Path
from typing import Any

import msal
from msal_extensions import PersistedTokenCache, build_encrypted_persistence

from m365_mcp.modules import UnknownModuleError, load_module
from m365_mcp.settings import AuthSettings

log = logging.getLogger(__name__)

# Every sign-in asks for User.Read: `whoami` reads /me with it.
BASE_SCOPES = ("User.Read",)

# MSAL adds these itself and raises if they're passed in. offline_access is
# what gets a refresh token, so it must still be granted on the app
# registration, just never listed here.
RESERVED_SCOPES = frozenset({"openid", "profile", "offline_access"})

INTERACTIVE_TIMEOUT = 120  # seconds the server waits for a browser sign-in

LOGIN_HINT = "Run `m365-mcp login` in a terminal to sign in, then try again."


class AuthError(Exception):
    """Signing in or getting a token failed. ``str(error)`` is suitable to show Claude."""


def scopes_for_modules(modules: Iterable[str]) -> list[str]:
    """The Graph scopes for the enabled modules, plus :data:`BASE_SCOPES`.

    Each module package (``m365_mcp.modules.<name>``) lists its scopes in a
    ``SCOPES`` constant. Duplicates are dropped case-insensitively, since
    Entra treats scope names that way.
    """
    lists: list[Iterable[str]] = [BASE_SCOPES]
    for name in modules:
        try:
            module = load_module(name)
        except UnknownModuleError as exc:
            raise AuthError(str(exc)) from None
        lists.append(module.SCOPES)
    return merge_scopes(*lists)


def merge_scopes(*scope_lists: Iterable[str]) -> list[str]:
    """Union of scope lists, keeping first-seen order and spelling. Refuses reserved scopes."""
    merged: dict[str, str] = {}
    for scopes in scope_lists:
        for scope in scopes:
            if scope.lower() in RESERVED_SCOPES:
                raise AuthError(
                    f"{scope!r} is added by MSAL automatically and can't be requested; "
                    "remove it from the module's SCOPES."
                )
            merged.setdefault(scope.lower(), scope)
    return list(merged.values())


def open_token_cache(path: Path) -> PersistedTokenCache:
    """Open (creating if needed) the encrypted token cache at ``path``."""
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        persistence = build_encrypted_persistence(str(path))
    except Exception as exc:  # platform or DPAPI problems surface as assorted errors
        raise AuthError(f"Can't open the encrypted token cache at {path}: {exc}") from exc
    if not persistence.is_encrypted:
        raise AuthError(f"The token cache at {path} would not be encrypted; refusing to use it.")
    return PersistedTokenCache(persistence)


class Authenticator:
    """Gets Graph access tokens for one app registration and one token cache."""

    def __init__(
        self,
        auth: AuthSettings,
        scopes: Iterable[str],
        *,
        cache: msal.TokenCache | None = None,
        cache_path: Path | None = None,
        app: Any = None,
        interactive_timeout: int = INTERACTIVE_TIMEOUT,
    ) -> None:
        self.scopes = merge_scopes(scopes)
        self.interactive_timeout = interactive_timeout
        if app is None and cache is None:
            if cache_path is None:
                raise ValueError("pass cache or cache_path")
            # Opened now, so a cache that can't be encrypted stops startup.
            cache = open_token_cache(cache_path)
        self._auth = auth
        self._cache = cache
        self._app_instance = app

    @property
    def _app(self) -> Any:
        # Created on first use: MSAL fetches the tenant's OpenID configuration
        # when the app is created, and the server shouldn't need the network
        # (or wait for it) just to start.
        if self._app_instance is None:
            try:
                self._app_instance = msal.PublicClientApplication(
                    self._auth.client_id,
                    authority=f"https://login.microsoftonline.com/{self._auth.tenant_id}",
                    token_cache=self._cache,
                )
            except Exception as exc:  # MSAL raises ValueError or requests errors here
                raise AuthError(f"Can't reach Microsoft Entra to sign in: {exc}") from exc
        return self._app_instance

    # -- accounts ---------------------------------------------------------

    def accounts(self) -> list[dict[str, Any]]:
        """Accounts in the token cache (normally zero or one)."""
        return list(self._app.get_accounts())

    def logout(self) -> list[str]:
        """Remove every account and its tokens from the cache. Returns the usernames removed."""
        removed = []
        for account in self.accounts():
            self._app.remove_account(account)
            removed.append(account.get("username", "(unknown account)"))
        return removed

    # -- tokens -----------------------------------------------------------

    def silent(self) -> dict[str, Any] | None:
        """A token result from the cache (refreshing if needed), or None."""
        accounts = self.accounts()
        if not accounts:
            return None
        result = self._app.acquire_token_silent(self.scopes, account=accounts[0])
        if result and "access_token" in result:
            # A cache hit carries no "scope" (only a refresh does), so take the
            # granted scopes from the cached access token's entry instead.
            if "scope" not in result:
                result = {**result, "scope": self._cached_scopes(accounts[0])}
            return result
        if result:
            log.info("Silent sign-in failed: %s", result.get("error", "unknown error"))
        return None

    def _cached_scopes(self, account: dict[str, Any]) -> str:
        """Scopes of the cached access token that covers :attr:`scopes`, or ""."""
        wanted = {scope.lower() for scope in self.scopes}
        entries = self._app.token_cache.search(
            msal.TokenCache.CredentialType.ACCESS_TOKEN,
            query={"home_account_id": account.get("home_account_id")},
        )
        for entry in entries:
            target = entry.get("target", "")
            if wanted <= {scope.lower() for scope in target.split()}:
                return target
        return ""

    def interactive(self, timeout: int | None = None) -> dict[str, Any]:
        """Sign in through the browser. Raises AuthError if it fails or times out."""
        accounts = self.accounts()
        login_hint = accounts[0].get("username") if accounts else None
        result = self._app.acquire_token_interactive(
            self.scopes,
            prompt=None if login_hint else "select_account",
            login_hint=login_hint,
            timeout=timeout,
        )
        if not result or "access_token" not in result:
            raise AuthError(f"Sign-in didn't complete: {_describe_failure(result)}")
        return result

    def token(self, *, allow_interactive: bool = True) -> str:
        """An access token for :attr:`scopes`. Use as GraphClient's token provider.

        Tries the cache first. With ``allow_interactive``, falls back to a
        browser sign-in limited to :attr:`interactive_timeout` seconds.
        """
        result = self.silent()
        if result is None and allow_interactive:
            log.info("No cached token; opening the browser to sign in.")
            try:
                result = self.interactive(timeout=self.interactive_timeout)
            except AuthError as exc:
                raise AuthError(f"{exc} {LOGIN_HINT}") from exc
        if result is None:
            raise AuthError(f"Not signed in to Microsoft 365. {LOGIN_HINT}")
        return result["access_token"]


def _describe_failure(result: dict[str, Any] | None) -> str:
    if not result:
        return "no response (timed out or the browser window was closed)."
    error = result.get("error", "unknown_error")
    description = (result.get("error_description") or "").splitlines()
    return f"{error}: {description[0]}" if description else error

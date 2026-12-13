import base64
import json
import sys
from pathlib import Path
from typing import Any

import httpx
import msal
import pytest
import respx

from m365_mcp import __main__ as cli
from m365_mcp.auth import (
    BASE_SCOPES,
    Authenticator,
    AuthError,
    merge_scopes,
    open_token_cache,
    scopes_for_modules,
)
from m365_mcp.graph import GRAPH_BASE_URL
from m365_mcp.settings import AuthSettings

AUTH = AuthSettings(tenant_id="contoso.example", client_id="11111111-2222-3333-4444-555555555555")
ACCOUNT = {"username": "alex@contoso.example", "home_account_id": "fake-uid.fake-tenant"}
TOKEN = "fake-access-token"


class FakeApp:
    """Stands in for msal.PublicClientApplication and records how it's called."""

    def __init__(
        self,
        accounts: list[dict[str, Any]] | None = None,
        silent: dict[str, Any] | None = None,
        interactive: dict[str, Any] | None = None,
    ) -> None:
        self._accounts = list(accounts or [])
        self._silent = silent
        self._interactive = interactive
        self.silent_calls: list[tuple[list[str], dict[str, Any]]] = []
        self.interactive_calls: list[dict[str, Any]] = []
        self.removed: list[dict[str, Any]] = []
        self.token_cache = msal.TokenCache()

    def get_accounts(self) -> list[dict[str, Any]]:
        return list(self._accounts)

    def remove_account(self, account: dict[str, Any]) -> None:
        self.removed.append(account)
        self._accounts.remove(account)

    def acquire_token_silent(self, scopes: list[str], account: dict[str, Any]) -> Any:
        self.silent_calls.append((scopes, account))
        return self._silent

    def acquire_token_interactive(self, scopes: list[str], **kwargs: Any) -> Any:
        self.interactive_calls.append({"scopes": scopes, **kwargs})
        return self._interactive


def ok(token: str = TOKEN) -> dict[str, Any]:
    return {
        "access_token": token,
        "scope": "User.Read Calendars.ReadWrite",
        "id_token_claims": {"preferred_username": ACCOUNT["username"]},
    }


def cache_access_token(app: FakeApp, scope: str) -> None:
    """Put an access token for ACCOUNT in the fake app's cache, the way MSAL stores one."""
    uid, utid = ACCOUNT["home_account_id"].split(".")
    client_info = base64.urlsafe_b64encode(json.dumps({"uid": uid, "utid": utid}).encode())
    app.token_cache.add(
        {
            "client_id": AUTH.client_id,
            "scope": scope.split(),
            "token_endpoint": "https://login.microsoftonline.com/contoso.example/oauth2/v2.0/token",
            "response": {
                "access_token": TOKEN,
                "expires_in": 3600,
                "scope": scope,
                "client_info": client_info.decode().rstrip("="),
            },
        }
    )


def make(app: FakeApp, scopes: tuple[str, ...] = BASE_SCOPES) -> Authenticator:
    return Authenticator(AUTH, scopes, app=app, interactive_timeout=7)


# -- scopes ----------------------------------------------------------------


def test_scopes_for_calendar_include_base_and_module_scopes() -> None:
    assert scopes_for_modules(["calendar"]) == [
        "User.Read",
        "Calendars.ReadWrite",
        "MailboxSettings.Read",
    ]


def test_scopes_for_no_modules_is_just_base() -> None:
    assert scopes_for_modules([]) == list(BASE_SCOPES)


def test_unknown_module_is_an_error() -> None:
    with pytest.raises(AuthError, match="Unknown module 'nope'"):
        scopes_for_modules(["nope"])


def test_merge_drops_duplicates_case_insensitively() -> None:
    assert merge_scopes(["User.Read", "Mail.Read"], ["user.read", "Mail.Send"]) == [
        "User.Read",
        "Mail.Read",
        "Mail.Send",
    ]


@pytest.mark.parametrize("reserved", ["offline_access", "openid", "Profile"])
def test_reserved_scopes_are_refused(reserved: str) -> None:
    with pytest.raises(AuthError, match="added by MSAL automatically"):
        merge_scopes(["User.Read", reserved])


# -- tokens ----------------------------------------------------------------


def test_silent_token_from_cache() -> None:
    app = FakeApp(accounts=[ACCOUNT], silent=ok())
    assert make(app, ("User.Read", "Calendars.ReadWrite")).token() == TOKEN
    assert app.silent_calls == [(["User.Read", "Calendars.ReadWrite"], ACCOUNT)]
    assert app.interactive_calls == []


def test_cache_hit_reports_scopes_from_the_cached_token() -> None:
    # MSAL's cache-hit result has no "scope" key; only refreshed results do.
    app = FakeApp(accounts=[ACCOUNT], silent={"access_token": TOKEN, "token_type": "Bearer"})
    cache_access_token(app, "User.Read Calendars.ReadWrite MailboxSettings.Read")
    result = make(app, ("user.read", "Calendars.ReadWrite")).silent()
    assert result is not None
    assert result["scope"] == "Calendars.ReadWrite MailboxSettings.Read User.Read"


def test_cache_hit_ignores_tokens_that_do_not_cover_the_scopes() -> None:
    app = FakeApp(accounts=[ACCOUNT], silent={"access_token": TOKEN})
    cache_access_token(app, "User.Read")
    result = make(app, ("User.Read", "Calendars.ReadWrite")).silent()
    assert result is not None
    assert result["scope"] == ""


def test_refreshed_result_keeps_its_own_scopes() -> None:
    app = FakeApp(accounts=[ACCOUNT], silent=ok())
    result = make(app).silent()
    assert result is not None
    assert result["scope"] == "User.Read Calendars.ReadWrite"


def test_falls_back_to_browser_with_timeout() -> None:
    app = FakeApp(accounts=[ACCOUNT], silent={"error": "invalid_grant"}, interactive=ok("new"))
    assert make(app).token() == "new"
    (call,) = app.interactive_calls
    assert call["timeout"] == 7
    assert call["login_hint"] == ACCOUNT["username"]
    assert call["prompt"] is None


def test_first_sign_in_asks_to_pick_an_account() -> None:
    app = FakeApp(interactive=ok())
    make(app).interactive()
    (call,) = app.interactive_calls
    assert call["prompt"] == "select_account"
    assert call["login_hint"] is None
    assert call["timeout"] is None  # `m365-mcp login` waits as long as you need


def test_failed_browser_sign_in_tells_claude_to_run_login() -> None:
    app = FakeApp(
        interactive={"error": "access_denied", "error_description": "User cancelled.\nTrace: x"}
    )
    with pytest.raises(AuthError) as exc_info:
        make(app).token()
    message = str(exc_info.value)
    assert "access_denied: User cancelled." in message
    assert "Trace" not in message
    assert "m365-mcp login" in message


def test_timed_out_browser_sign_in() -> None:
    with pytest.raises(AuthError, match="timed out.*m365-mcp login"):
        make(FakeApp(interactive=None)).token()


def test_no_interactive_when_not_allowed() -> None:
    app = FakeApp()
    with pytest.raises(AuthError, match="Not signed in"):
        make(app).token(allow_interactive=False)
    assert app.interactive_calls == []


def test_logout_removes_every_account() -> None:
    other = {"username": "sam@contoso.example"}
    app = FakeApp(accounts=[ACCOUNT, other])
    assert make(app).logout() == [ACCOUNT["username"], other["username"]]
    assert app.get_accounts() == []


def test_token_never_logged(caplog: pytest.LogCaptureFixture) -> None:
    caplog.set_level("DEBUG")
    make(FakeApp(accounts=[ACCOUNT], silent={"error": "x"}, interactive=ok())).token()
    assert TOKEN not in caplog.text


# -- encrypted cache -------------------------------------------------------


@pytest.mark.skipif(sys.platform != "win32", reason="DPAPI is Windows-only")
def test_cache_file_is_encrypted(tmp_path: Path) -> None:
    path = tmp_path / "nested" / "token_cache.bin"
    cache = open_token_cache(path)
    cache.add(
        {
            "client_id": AUTH.client_id,
            "scope": ["User.Read"],
            "token_endpoint": "https://login.microsoftonline.com/contoso.example/oauth2/v2.0/token",
            "response": {"access_token": "secret-looking-token", "expires_in": 3600},
        }
    )
    data = path.read_bytes()
    assert data
    assert b"secret-looking-token" not in data
    # A second instance (like the server next to `login`) reads it back.
    tokens = open_token_cache(path).search("AccessToken")
    assert [t["secret"] for t in tokens] == ["secret-looking-token"]


def test_unencrypted_persistence_is_refused(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class Plain:
        is_encrypted = False

    monkeypatch.setattr("m365_mcp.auth.build_encrypted_persistence", lambda _: Plain())
    with pytest.raises(AuthError, match="would not be encrypted"):
        open_token_cache(tmp_path / "cache.bin")


def test_needs_a_cache() -> None:
    with pytest.raises(ValueError, match="cache"):
        Authenticator(AUTH, BASE_SCOPES)


# -- CLI -------------------------------------------------------------------


@pytest.fixture
def fake_cli(monkeypatch: pytest.MonkeyPatch) -> FakeApp:
    app = FakeApp()
    monkeypatch.setattr(cli, "_authenticator", lambda: make(app))
    return app


def test_cli_login(fake_cli: FakeApp, capsys: pytest.CaptureFixture[str]) -> None:
    fake_cli._interactive = ok()
    cli.main(["login"])
    out = capsys.readouterr().out
    assert f"Signed in as {ACCOUNT['username']}." in out
    assert TOKEN not in out


def test_cli_login_failure_exits_1(fake_cli: FakeApp, capsys: pytest.CaptureFixture[str]) -> None:
    fake_cli._interactive = {"error": "access_denied"}
    with pytest.raises(SystemExit) as exit_info:
        cli.main(["login"])
    assert exit_info.value.code == 1
    assert "Error: Sign-in didn't complete: access_denied" in capsys.readouterr().err


def test_cli_logout(fake_cli: FakeApp, capsys: pytest.CaptureFixture[str]) -> None:
    fake_cli._accounts = [ACCOUNT]
    cli.main(["logout"])
    assert f"Signed out: {ACCOUNT['username']}." in capsys.readouterr().out
    cli.main(["logout"])
    assert "No account was signed in." in capsys.readouterr().out


@respx.mock
def test_cli_whoami(fake_cli: FakeApp, capsys: pytest.CaptureFixture[str]) -> None:
    fake_cli._accounts = [ACCOUNT]
    # The shape of a real cache hit: no "scope" key.
    fake_cli._silent = {"access_token": TOKEN, "token_type": "Bearer", "expires_in": 3000}
    cache_access_token(fake_cli, "User.Read Calendars.ReadWrite MailboxSettings.Read")
    route = respx.get(f"{GRAPH_BASE_URL}/me").mock(
        return_value=httpx.Response(
            200,
            json={
                "displayName": "Alex Example",
                "userPrincipalName": ACCOUNT["username"],
                "mail": ACCOUNT["username"],
            },
        )
    )
    cli.main(["whoami"])
    out = capsys.readouterr().out
    assert "Alex Example" in out
    assert "Scopes: Calendars.ReadWrite MailboxSettings.Read User.Read" in out
    assert TOKEN not in out
    assert route.calls.last.request.headers["Authorization"] == f"Bearer {TOKEN}"
    assert fake_cli.interactive_calls == []


def test_cli_whoami_not_signed_in(fake_cli: FakeApp, capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exit_info:
        cli.main(["whoami"])
    assert exit_info.value.code == 1
    assert "Not signed in. Run `m365-mcp login`." in capsys.readouterr().err
    assert fake_cli.interactive_calls == []


def test_cli_reports_settings_errors(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    monkeypatch.setenv("M365_MCP_SETTINGS", str(tmp_path / "missing.toml"))
    with pytest.raises(SystemExit) as exit_info:
        cli.main(["whoami"])
    assert exit_info.value.code == 1
    assert "Settings file not found" in capsys.readouterr().err


def test_msal_app_is_created_on_first_use(monkeypatch: pytest.MonkeyPatch) -> None:
    created: list[str] = []

    def fake_app(client_id: str, **kwargs: Any) -> FakeApp:
        created.append(kwargs["authority"])
        return FakeApp()

    monkeypatch.setattr("m365_mcp.auth.msal.PublicClientApplication", fake_app)
    auth = Authenticator(AUTH, BASE_SCOPES, cache=msal.TokenCache())
    assert created == []  # no network at startup
    assert auth.accounts() == []
    assert created == ["https://login.microsoftonline.com/contoso.example"]


def test_unreachable_authority_is_an_auth_error(monkeypatch: pytest.MonkeyPatch) -> None:
    def broken(*args: Any, **kwargs: Any) -> None:
        raise ValueError("Unable to get authority configuration")

    monkeypatch.setattr("m365_mcp.auth.msal.PublicClientApplication", broken)
    auth = Authenticator(AUTH, BASE_SCOPES, cache=msal.TokenCache())
    with pytest.raises(AuthError, match="Can't reach Microsoft Entra"):
        auth.token()

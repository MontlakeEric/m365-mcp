import logging
from collections.abc import Iterator
from pathlib import Path

import httpx
import pytest
import respx
from mcp import Client

from m365_mcp import __main__ as cli
from m365_mcp.graph import GRAPH_BASE_URL, GraphClient
from m365_mcp.modules import UnknownModuleError
from m365_mcp.server import BASE_INSTRUCTIONS, build_server
from m365_mcp.settings import SETTINGS_ENV_VAR, Settings, SettingsError, load_settings

SETTINGS = """
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[paths]
token_cache = "cache/token_cache.bin"

[calendar]
time_zone = "America/New_York"
conventions = "Add 15 minutes of travel time to pottery classes."
"""

CATEGORIES_URL = f"{GRAPH_BASE_URL}/me/outlook/masterCategories"


def write_settings(tmp_path: Path, text: str = SETTINGS) -> Path:
    path = tmp_path / "settings.local.toml"
    path.write_text(text, encoding="utf-8")
    return path


@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    return load_settings(write_settings(tmp_path))


@pytest.fixture
def graph() -> Iterator[GraphClient]:
    with GraphClient(lambda: "fake-token", max_attempts=1) as client:
        yield client


# -- building the server -----------------------------------------------------


@pytest.mark.anyio
async def test_calendar_tools_and_instructions(settings: Settings, graph: GraphClient) -> None:
    async with Client(build_server(settings, graph)) as client:
        tools = (await client.list_tools()).tools
        instructions = client.instructions
    by_name = {tool.name: tool for tool in tools}
    assert sorted(by_name) == [
        "calendar_copy_location",
        "calendar_create_event",
        "calendar_get_event",
        "calendar_list_categories",
        "calendar_search_events",
        "calendar_update_attendees",
        "calendar_update_event",
    ]
    for tool in tools:
        assert tool.annotations is not None
        writes = tool.name in {
            "calendar_copy_location",
            "calendar_create_event",
            "calendar_update_attendees",
            "calendar_update_event",
        }
        assert tool.annotations.read_only_hint is not writes
        # Only the tool that emails people is marked destructive.
        assert tool.annotations.destructive_hint is (tool.name == "calendar_update_attendees")
    assert "exact category names" in (by_name["calendar_list_categories"].description or "")
    assert instructions is not None
    assert instructions.startswith(BASE_INSTRUCTIONS)
    assert "America/New_York" in instructions
    assert "travel time to pottery classes" in instructions


@pytest.mark.anyio
async def test_no_modules_no_tools(tmp_path: Path, graph: GraphClient) -> None:
    text = SETTINGS + "\n[modules]\nenabled = []\n"
    async with Client(build_server(load_settings(write_settings(tmp_path, text)), graph)) as c:
        assert (await c.list_tools()).tools == []


def test_unknown_module(tmp_path: Path, graph: GraphClient) -> None:
    text = SETTINGS + '\n[modules]\nenabled = ["calendar", "nope"]\n'
    with pytest.raises(UnknownModuleError, match="'nope'"):
        build_server(load_settings(write_settings(tmp_path, text)), graph)


def test_invalid_calendar_settings_stop_the_build(tmp_path: Path, graph: GraphClient) -> None:
    text = SETTINGS.replace("America/New_York", "Mars/Olympus_Mons")
    with pytest.raises(SettingsError, match="calendar.time_zone"):
        build_server(load_settings(write_settings(tmp_path, text)), graph)


# -- calendar_list_categories --------------------------------------------------


@pytest.mark.anyio
@respx.mock
async def test_list_categories(settings: Settings, graph: GraphClient) -> None:
    respx.get(CATEGORIES_URL).mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [
                    {"id": "1", "displayName": "Pottery", "color": "preset7"},
                    {"id": "2", "displayName": "errands", "color": "none"},
                    {"id": "3", "displayName": "Family", "color": "preset24"},
                ]
            },
        )
    )
    async with Client(build_server(settings, graph)) as client:
        result = await client.call_tool("calendar_list_categories", {})
    assert not result.is_error
    assert result.structured_content == {
        "categories": [
            {"name": "errands", "color": None},
            {"name": "Family", "color": "DarkCranberry"},
            {"name": "Pottery", "color": "Blue"},
        ]
    }


@pytest.mark.anyio
@respx.mock
async def test_graph_error_reaches_claude(settings: Settings, graph: GraphClient) -> None:
    respx.get(CATEGORIES_URL).mock(
        return_value=httpx.Response(
            403, json={"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
        )
    )
    async with Client(build_server(settings, graph)) as client:
        result = await client.call_tool("calendar_list_categories", {})
    assert result.is_error
    text = result.content[0].text  # type: ignore[union-attr]
    assert "403 ErrorAccessDenied: Access is denied." in text


# -- `m365-mcp serve` startup ----------------------------------------------------


@pytest.fixture
def no_stdio(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> list[str]:
    """Stop `serve` before it reads stdin, and keep its log file in tmp_path."""
    runs: list[str] = []
    monkeypatch.setattr("mcp.server.MCPServer.run", lambda self, transport: runs.append(transport))
    monkeypatch.setattr(cli, "SERVER_LOG", tmp_path / "logs" / "server.log")
    return runs


def test_serve_logs_where_settings_came_from(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    caplog: pytest.LogCaptureFixture,
    no_stdio: list[str],
) -> None:
    caplog.set_level(logging.INFO)
    path = write_settings(tmp_path)
    monkeypatch.setenv(SETTINGS_ENV_VAR, str(path))
    cli.main(["serve"])
    assert no_stdio == ["stdio"]
    assert f"Settings file: {path} (from {SETTINGS_ENV_VAR})" in caplog.text
    cache = tmp_path / "cache" / "token_cache.bin"
    assert f"Token cache: {cache} (not found: run `m365-mcp login`)" in caplog.text
    assert "Loaded module calendar" in caplog.text


def test_serve_without_env_var_says_so(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    caplog: pytest.LogCaptureFixture,
    no_stdio: list[str],
) -> None:
    caplog.set_level(logging.INFO)
    monkeypatch.delenv(SETTINGS_ENV_VAR, raising=False)
    monkeypatch.chdir(tmp_path)
    write_settings(tmp_path)
    cli.main([])  # serve is the default
    assert "(from the current directory (M365_MCP_SETTINGS is not set))" in caplog.text


def test_serve_missing_settings_exits_1(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    caplog: pytest.LogCaptureFixture,
    no_stdio: list[str],
) -> None:
    missing = tmp_path / "missing.toml"
    monkeypatch.setenv(SETTINGS_ENV_VAR, str(missing))
    with pytest.raises(SystemExit) as exit_info:
        cli.main(["serve"])
    assert exit_info.value.code == 1
    assert f"Can't start: Settings file not found: {missing}" in caplog.text
    assert no_stdio == []


def test_server_log_file(tmp_path: Path) -> None:
    root = logging.getLogger()
    saved = root.handlers[:]
    root.handlers.clear()
    try:
        log_file = tmp_path / "logs" / "server.log"
        cli._configure_logging(log_file)
        logging.getLogger("m365_mcp").info("hello from the test")
        for handler in root.handlers:
            handler.flush()
        assert "hello from the test" in log_file.read_text(encoding="utf-8")
    finally:
        for handler in root.handlers:
            handler.close()
        root.handlers[:] = saved


def test_server_log_is_outside_appdata() -> None:
    assert Path.home() / ".m365-mcp" / "server.log" == cli.SERVER_LOG

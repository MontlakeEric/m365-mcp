import pytest

from m365_mcp import __version__
from m365_mcp.__main__ import main
from m365_mcp.server import SERVER_NAME, build_server


@pytest.mark.anyio
async def test_server_starts_with_no_tools() -> None:
    server = build_server()
    assert server.name == SERVER_NAME
    assert await server.list_tools() == []


def test_cli_version(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exit_info:
        main(["--version"])
    assert exit_info.value.code == 0
    assert __version__ in capsys.readouterr().out


def test_cli_rejects_unknown_command() -> None:
    with pytest.raises(SystemExit) as exit_info:
        main(["bogus"])
    assert exit_info.value.code == 2

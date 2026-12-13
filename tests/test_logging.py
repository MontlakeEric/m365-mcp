import logging
from collections.abc import Iterator

import httpx
import pytest
import respx

from m365_mcp import __main__ as cli
from m365_mcp.graph import GRAPH_BASE_URL, GraphClient


@pytest.fixture
def cli_logging(caplog: pytest.LogCaptureFixture) -> Iterator[pytest.LogCaptureFixture]:
    """Apply the CLI's logging setup at its default level, then undo it."""
    saved = {name: logging.getLogger(name).level for name in cli.NOISY_LOGGERS}
    caplog.set_level(cli.LOG_LEVEL)
    cli._configure_logging()
    yield caplog
    for name, level in saved.items():
        logging.getLogger(name).setLevel(level)


@respx.mock
def test_request_query_string_stays_out_of_logs(cli_logging: pytest.LogCaptureFixture) -> None:
    respx.get(f"{GRAPH_BASE_URL}/me/calendarView").mock(
        return_value=httpx.Response(200, json={"value": []})
    )
    with GraphClient(lambda: "fake-token") as graph:
        graph.get(
            "/me/calendarView",
            params={"startDateTime": "2026-12-01T00:00:00Z", "$filter": "subject eq 'Pottery'"},
        )
    text = cli_logging.text
    assert "?" not in text
    assert "startDateTime" not in text
    assert "Pottery" not in text
    assert "fake-token" not in text


def test_library_info_is_suppressed_but_warnings_show(
    cli_logging: pytest.LogCaptureFixture,
) -> None:
    for name in cli.NOISY_LOGGERS:
        logging.getLogger(name).info("https://login.example/authorize?client_id=secret-ish")
    logging.getLogger("msal").warning("library warning")
    assert "authorize" not in cli_logging.text
    assert "library warning" in cli_logging.text

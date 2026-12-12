import pytest


@pytest.fixture
def anyio_backend() -> str:
    # Async tests use anyio's pytest plugin (anyio comes with the MCP SDK).
    # Run them on asyncio only, the event loop the server uses.
    return "asyncio"

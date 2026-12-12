# m365-mcp

A local [MCP](https://modelcontextprotocol.io) server that gives Claude access to
Microsoft 365 through Microsoft Graph. Phase 1 covers the Outlook calendar:
categories, reminders, structured locations, all-day to timed conversion,
recurring events and invitations to an allowlist of people. It's meant to run
alongside the Microsoft 365 connector and fill the gaps in it, not replace it.

The design and the build order are in [docs/plan.md](docs/plan.md).

> Status: early scaffold. The server starts but has no tools yet.

## Requirements

- Windows, Python 3.12 or later, [uv](https://docs.astral.sh/uv/)
- A Microsoft 365 work or school account, and permission to register an app
  in its Entra tenant

## Development

```powershell
uv sync
uv run pytest
uv run ruff check
uv run ruff format --check
uv run deptry .
uv run m365-mcp --help
```

## Setup

To be written as the pieces land:

- Registering the app in Microsoft Entra
- Local settings (`settings.local.toml`, from `settings.example.toml`)
- First sign-in (`m365-mcp login`)
- Adding the server to the Claude desktop app

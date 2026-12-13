# m365-mcp

A local [MCP](https://modelcontextprotocol.io) server that gives Claude access to
Microsoft 365 through Microsoft Graph. Phase 1 covers the Outlook calendar:
categories, reminders, structured locations, all-day to timed conversion,
recurring events and invitations to an allowlist of people. It's meant to run
alongside the Microsoft 365 connector and fill the gaps in it, not replace it.

The design and the build order are in [docs/plan.md](docs/plan.md).

> Status: phase 1 in progress. Tools so far: `calendar_list_categories`,
> `calendar_search_events`, `calendar_get_event`, `calendar_create_event`,
> `calendar_update_event`, `calendar_copy_location`.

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

### 1. Register an app in Microsoft Entra

You need at least the Application Developer role in the tenant; granting
admin consent (step 5) needs an administrator.

1. At <https://entra.microsoft.com>, go to **Entra ID** → **App registrations**
   → **New registration**.
2. Name it (for example `m365-mcp`; this is what the sign-in prompt shows).
   **Supported account types:** *Single tenant only*. Leave the redirect URI
   empty and select **Register**.
3. From **Overview**, note the **Application (client) ID** and the
   **Directory (tenant) ID** for your settings file.
4. **Authentication** → **Add a platform** → **Mobile and desktop
   applications** → custom redirect URI `http://localhost` (no port, no
   trailing slash) → **Configure**. Leave **Allow public client flows** at
   *No*, and don't create a client secret or certificate.
5. **API permissions** → **Add a permission** → **Microsoft Graph** →
   **Delegated permissions**: `Calendars.ReadWrite`, `MailboxSettings.Read`,
   `offline_access`, and `User.Read` (usually already there). Then
   **Grant admin consent for (your tenant)**.

`offline_access` is what lets the server refresh tokens without asking you to
sign in again. MSAL requests it automatically, so it never appears in code.

### 2. Local settings

```powershell
Copy-Item settings.example.toml settings.local.toml
```

Put the two IDs under `[auth]` and your own values under `[calendar]`.
git ignores `settings.local.toml`. Commands look for it in the current
directory unless `M365_MCP_SETTINGS` names its full path.

### 3. Sign in

From the project folder:

```powershell
uv run m365-mcp login
```

```powershell
uv run m365-mcp whoami
```

`login` opens your browser, and the tokens go into a DPAPI-encrypted cache at
`%USERPROFILE%\.m365-mcp\token_cache.bin` (change it with `paths.token_cache`).
`whoami` only reads that cache and shows the account and the scopes granted.
`uv run m365-mcp logout` removes the account from the cache.

### 4. Add the server to the Claude desktop app

The app starts the server itself. Point it at the venv's `m365-mcp.exe`
directly rather than `uv run` (see "uv run vs. the venv's m365-mcp.exe" in
[docs/plan.md](docs/plan.md)). Run `uv sync` in your terminal after pulling
dependency changes.

1. **Find the config file.** In the Claude desktop app: **Settings** →
   **Desktop app** → **Extensions** → **Edit config**. On this machine the
   packaged app reads
   `%LOCALAPPDATA%\Claude-Data\claude_pzs8sxrjxfjjc\claude_desktop_config.json`,
   not the `%APPDATA%\Claude\` path in Anthropic's docs. The folder name
   includes the package id, so go by the file Edit config shows.
2. **Quit the app completely** before editing: from the tray icon (or the
   app's menu), not just by closing the window. The file also holds the app's
   own preferences, and the app rewrites it while running, which can
   overwrite your change.
3. **Add `mcpServers` as a top-level key** next to the existing ones, using
   absolute paths. Keep everything else in the file as it is:

   ```json
   {
     "...": "the app's existing preferences stay here",
     "mcpServers": {
       "m365": {
         "command": "C:\\code\\m365-mcp\\.venv\\Scripts\\m365-mcp.exe",
         "args": ["serve"],
         "env": {
           "M365_MCP_SETTINGS": "C:\\code\\m365-mcp\\settings.local.toml"
         }
       }
     }
   }
   ```

   If `mcpServers` is already there, add `"m365": {...}` inside it.
   `M365_MCP_SETTINGS` is required: the app doesn't start the server in the
   project folder, so the current-directory fallback won't find the file.
   Check the JSON is still valid (commas between keys) before saving.
4. **Start the app again.** Under Settings, the server should show as
   *Running*.

`serve` logs to stderr, which the app saves with its own MCP logs, and to
`%USERPROFILE%\.m365-mcp\server.log` (rotated at 1 MB, 3 backups), which is
the same wherever the app keeps its files. At startup it logs the exe it ran
from, the settings file and how it was found, and the token cache:

```text
INFO m365_mcp: m365-mcp 0.1.0 starting: C:\code\m365-mcp\.venv\Scripts\m365-mcp (python ...)
INFO m365_mcp: Settings file: C:\code\m365-mcp\settings.local.toml (from M365_MCP_SETTINGS)
INFO m365_mcp: Token cache: C:\Users\you\.m365-mcp\token_cache.bin (found)
INFO m365_mcp.server: Loaded module calendar
INFO m365_mcp: Serving over stdio
```

## Running alongside the Microsoft 365 connector

This server is meant to sit next to the Microsoft 365 connector, and their
calendar tools overlap: `calendar_create_event` and the connector's
`outlook_create_event` both create events, and `calendar_update_event` and
`outlook_update_event` both change them. Event ids are shared,
so either can read or delete what the other made.

- **Chats choose tools by name first.** In claude.ai, a chat starts with only
  tool names and loads a tool's description when it decides to use it. So the
  "prefer this tool" note and your conventions in this server's descriptions
  only help once the chat has picked this server's tool. Set a standing
  preference in the client, for example in your claude.ai preferences: *"For
  my calendar, use the m365 server's calendar_\* tools; use the Microsoft 365
  connector for email and for deleting events."*
- **Description changes reach new chats only.** A chat keeps the tool
  descriptions it has already loaded, so after you change `conventions` in
  `settings.local.toml` (or update this server) and restart the app, start a
  new chat to see the change.
- **The invite allowlist only binds this server.** The connector's create and
  update tools can still add any attendee. `calendar_update_attendees` tells
  Claude to use it for every invitation, but the connector itself doesn't
  enforce your allowlist.
- Your conventions also go into the server instructions, for clients that pass
  those on (the desktop app didn't pass them to claude.ai chats in December
  2026).

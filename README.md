# m365-mcp

A local [MCP](https://modelcontextprotocol.io) server that gives Claude access to
Microsoft 365 through Microsoft Graph. Phase 1 covers the Outlook calendar:
categories, reminders, structured locations, all-day to timed conversion,
recurring events and invitations to an allowlist of people. It's meant to run
alongside the Microsoft 365 connector and fill the gaps in it, not replace it.

The design and the build order are in [docs/plan.md](docs/plan.md).

> Status: early. Sign-in works, and the server has one tool, `calendar_list_categories`.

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

1. **Open the config file the app actually reads:** in the Claude desktop
   app, **Settings** → **Developer** → **Edit Config**. It opens (creating it
   if needed) `claude_desktop_config.json`. The docs give its location as
   `%APPDATA%\Claude\`, but the Windows app is MSIX-packaged and may keep it
   under `%LOCALAPPDATA%\Packages\Claude_…\LocalCache\Roaming\Claude\`
   instead, so go by the file Edit Config opens.
2. **Add the server** under `mcpServers`, using absolute paths:

   ```json
   {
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

   If the file already has other keys or servers, add `"m365": {...}` inside
   the existing `mcpServers` object instead of replacing the file.
   `M365_MCP_SETTINGS` is required: the app doesn't start the server in the
   project folder, so the current-directory fallback won't find the file.
3. **Fully quit and reopen the app.** Closing the window isn't enough: quit
   from the tray icon (or the app's menu) so the process exits.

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

The connector and this server work side by side. The connector isn't bound by
this server's invite allowlist.

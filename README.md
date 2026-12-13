# m365-mcp

A local [MCP](https://modelcontextprotocol.io) server that gives Claude access to
your Microsoft 365 calendar through Microsoft Graph. It runs on your Windows
machine, started by the Claude desktop app, and signs in as you.

## Why, next to the Microsoft 365 connector

The Microsoft 365 connector already reads mail and calendars, but its calendar
tools can't do some everyday things well. This server fills those gaps and is
meant to run **alongside** the connector, not replace it:

- **Categories and reminders**, with your defaults applied when Claude doesn't
  choose, and category names checked against your Outlook list.
- **Structured locations:** a place name plus full street address, which Outlook
  shows as a place card with directions, and copying a place Outlook already
  resolved from one event to another.
- **All-day placeholders turned into timed events** in one step.
- **Recurring events:** creating a series, changing one occurrence, or changing
  the whole series, with a guard against silently undoing one-off changes.
- **Your conventions** (free text in your settings, such as how to give
  locations or fold in travel time) passed to Claude in the descriptions of the
  tools that write events, and a body format the server renders.
- **Invitations only to people on an allowlist**, adding or removing specific
  people without touching anyone else on the event.

Event ids are shared with the connector, so either can read what the other
made. Deleting events stays with the connector (`outlook_delete_event`), as do
mail, Teams and SharePoint.

The design and decisions are in [docs/plan.md](docs/plan.md); Graph behaviour
confirmed against a real mailbox is in [docs/graph-notes.md](docs/graph-notes.md).

## Prerequisites

- **Windows** and the **Claude desktop app**.
- **Python 3.12 or later**, installed with the python.org installer (or
  similar) outside `%APPDATA%` / `%LOCALAPPDATA%`. The repo pins 3.14 in
  `.python-version`; change it if you use another version. Avoid uv-managed
  Python downloads: the desktop app is a packaged (MSIX) app and can redirect
  those folders.
- **[uv](https://docs.astral.sh/uv/)** for the environment and commands.
- A **Microsoft 365 work or school account** whose mailbox is in Exchange
  Online, and someone who can register an app in its Microsoft Entra tenant and
  grant admin consent.

Get the code and create the environment:

```powershell
git clone <this repository> C:\code\m365-mcp
```

```powershell
cd C:\code\m365-mcp; uv sync
```

The paths below assume `C:\code\m365-mcp`; use your own throughout.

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
Invitations need no extra permission: Exchange sends them from your mailbox
under `Calendars.ReadWrite`.

### 2. Local settings

```powershell
Copy-Item settings.example.toml settings.local.toml
```

Edit `settings.local.toml`; git ignores it, and it's the only place personal
values go. [settings.example.toml](settings.example.toml) explains each key:

| Section | What it holds |
|---|---|
| `[auth]` | `tenant_id` and `client_id` from the app registration. |
| `[modules]` | `enabled = ["calendar"]`. |
| `[paths]` | Optional `token_cache` path (default `%USERPROFILE%\.m365-mcp\token_cache.bin`). |
| `[calendar]` | `time_zone` (IANA name, e.g. `America/Los_Angeles`), `default_categories`, `default_reminder_minutes`, and `conventions`: free text for Claude, added to the descriptions of the tools that write events. |
| `[calendar.body]` | How `body_lines` become the event body: an HTML `template` with `{lines}` and a `line_separator`. |
| `[[calendar.invitees]]` | One `name` + `email` per person `calendar_update_attendees` may invite or remove. Leave it out and the tool refuses every call. |

Commands look for `settings.local.toml` in the current directory unless
`M365_MCP_SETTINGS` names its full path. A bad key or value stops the server
with an error naming it.

### 3. Sign in

From the project folder:

```powershell
uv run m365-mcp login
```

```powershell
uv run m365-mcp whoami
```

`login` opens your browser, and the tokens go into a DPAPI-encrypted cache at
`%USERPROFILE%\.m365-mcp\token_cache.bin` (encrypted for your Windows account;
there is no plaintext fallback). `whoami` only reads that cache and shows the
account and the scopes granted. `uv run m365-mcp logout` removes the account
from the cache. If a refresh ever fails while the server runs, it opens the
browser sign-in itself, and failing that, tells Claude to ask you to run
`m365-mcp login`.

### 4. Add the server to the Claude desktop app

The app starts the server itself. Point it at the venv's `m365-mcp.exe`
directly rather than `uv run`, which would run uv inside the packaged app's
redirected folders (see "uv run vs. the venv's m365-mcp.exe" in
[docs/plan.md](docs/plan.md)). Run `uv sync` in your own terminal after pulling
dependency changes.

1. **Find the config file.** In the Claude desktop app: **Settings** →
   **Desktop app** → **Extensions** → **Edit config**. The packaged app reads
   a file like
   `%LOCALAPPDATA%\Claude-Data\claude_<package id>\claude_desktop_config.json`,
   not the `%APPDATA%\Claude\` path in Anthropic's docs, so go by the file
   Edit config shows.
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
`%USERPROFILE%\.m365-mcp\server.log` (rotated at 1 MB, 3 backups). It never
logs tokens, request headers, URLs or query strings. At startup it logs the
exe it ran from, the settings file and how it was found, and the token cache:

```text
INFO m365_mcp: m365-mcp 0.1.0 starting: C:\code\m365-mcp\.venv\Scripts\m365-mcp (python ...)
INFO m365_mcp: Settings file: C:\code\m365-mcp\settings.local.toml (from M365_MCP_SETTINGS)
INFO m365_mcp: Token cache: C:\Users\you\.m365-mcp\token_cache.bin (found)
INFO m365_mcp.server: Loaded module calendar
INFO m365_mcp: Serving over stdio
```

After changing `settings.local.toml`, restart the app (and see "Description
changes reach new chats only" below).

## Tools

All work on your default calendar. Times come back in your settings time zone.

| Tool | What it does |
|---|---|
| `calendar_list_categories` | Lists your Outlook categories and their colors. |
| `calendar_search_events` | Finds events in a date range (up to two years), optionally by text in the subject or location; shows categories, reminders and structured locations. |
| `calendar_get_event` | One event in full: body, location, recurrence, reminder, organizer and attendees with responses. |
| `calendar_create_event` | Creates an event or series with your default categories and reminder, a structured location and a formatted body; refuses an exact duplicate (same subject and start) unless asked. Never invites anyone. |
| `calendar_update_event` | Changes fields on an event, one occurrence (by its own id) or a whole series (by its master id); turns all-day into timed and back; won't replace an address with plain text, or undo a series' one-off changes, without being told to. |
| `calendar_copy_location` | Copies a full location, including Outlook's place link, from one event to another. |
| `calendar_update_attendees` | Invites or removes people on your allowlist, on an event or whole series you organize; sends Outlook's invitation and cancellation emails. |

## Running alongside the Microsoft 365 connector

Both this server and the connector can create and change events, and ids are
shared between them.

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
- **The invite allowlist only binds this server.** The connector's
  `outlook_create_event` and `outlook_update_event` can still add any attendee.
  `calendar_update_attendees` tells Claude to use it for every invitation, but
  the connector itself doesn't enforce your allowlist.
- Your conventions also go into the server instructions, for clients that pass
  those on (the desktop app didn't pass them to claude.ai chats in December
  2026).

## Invitations and the emails they send

Only `calendar_update_attendees` adds or removes people, and only people listed
under `[[calendar.invitees]]`; if any name or address in a call isn't on the
list, the whole call is refused and nothing is sent. Its description tells
Claude to show you the event and the exact people and wait for your OK first.

What Exchange sends, from your mailbox (checked live, see
[docs/graph-notes.md](docs/graph-notes.md)):

- each person added gets **one invitation**; each person removed gets **one
  cancellation**;
- asking to add someone already invited (or remove someone who isn't there)
  changes nothing and sends nothing;
- other attendees, their responses and your own entry are left as they were;
- on a **recurring series**, each person added or removed also gets **one
  extra email per occurrence that was moved or changed on its own**; the
  tool's result says how many;
- once people are invited, **any later change to the event** (with this server
  or the connector) emails them an update, so finish editing first.

The tool works only on events you organize: a single event or a whole series
(an occurrence's own id is refused, with the series id to use instead).

## Testing

```powershell
uv run pytest
```

```powershell
uv run ruff check; uv run ruff format --check; uv run deptry .
```

The unit tests use made-up data and a fake Graph (respx); they never touch a
real mailbox.

The live smoke test runs the real tools against your mailbox:

```powershell
$env:M365_MCP_SETTINGS = "C:\code\m365-mcp\settings.local.toml"; uv run python scripts/smoke.py
```

It creates only events titled `[m365-mcp smoke] …` in March 2027 (shown as
free, no reminder, no attendees, so nobody is emailed), exercises create,
duplicate refusal, all-day to timed, copying a location, changing one
occurrence and the series time-change guard, reads back every change, then
deletes what it created and confirms they're gone. It prints PASS/FAIL for
each of its 20 checks and counts, never your events' contents. If a run is interrupted,
`uv run python scripts/smoke.py cleanup` deletes any leftover smoke events.

## Known limits

- Calendar only, and only your **default calendar**; no shared or other
  calendars.
- **No delete tool**: deleting events stays with the connector.
- A series' **recurrence pattern can't be edited** after creation, and a whole
  series can change its time of day but not its dates. Changing a series' time
  resets occurrences changed on their own (the tool refuses unless you confirm).
- **Invitations only to the allowlist**, and only on events you organize; the
  connector isn't bound by the allowlist.
- **No geocoding**: a location gets an address and (optionally) coordinates as
  given; give a full street address for Outlook's place card.
- Search filters text on the server after fetching the range, so wide ranges
  can hit the result limit; narrow the dates or add text.
- Windows only (DPAPI token cache), with one signed-in account.
- Claude follows your conventions only once it has loaded this server's tool
  descriptions; see "Running alongside the Microsoft 365 connector".

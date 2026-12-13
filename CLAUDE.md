# m365-mcp

Local stdio MCP server over Microsoft Graph; phase 1 is the Outlook calendar.
The design, decisions (D1–D8) and build order are in `docs/plan.md` (see its
"Progress" table for where things stand). Graph behaviour confirmed live is in
`docs/graph-notes.md`; check it before assuming anything the Graph docs leave
open.

## Working style

- One plan step per commit (small follow-ups may be their own commit). After
  each commit, stop and wait for review. Don't push; the user pushes.
- Before every commit, all four must pass:
  `uv run pytest`, `uv run ruff check`, `uv run ruff format --check`,
  `uv run deptry .`
- Add a runtime dependency in the step that first imports it (deptry fails
  otherwise).
- When a decision changes, record it in `docs/plan.md` where it applies
  (mark revisions in place), and live findings in `docs/graph-notes.md`.
- Check Graph, MSAL and MCP SDK details against current docs or the installed
  package source, not memory. Mark anything unsettled **UNVERIFIED** and check
  it live.

## Privacy and safety rules

- Code, tests and fixtures use made-up names and data, never the user's real
  calendar contents. Real conventions and invitees live only in the gitignored
  `settings.local.toml`.
- Never log tokens, request headers or query strings. Library loggers (httpx,
  httpcore, msal) are held at WARNING by the CLI; keep it that way.
- Anything that emails people is opt-in and confirm-first. Invitations go only
  through `calendar_update_attendees` and its allowlist.

## Live checks against the real mailbox

- Use test events titled `[m365-mcp …]` on a far-future date (the spike used
  2027-01-20), with no attendees, reminders off and shown as free. Delete them
  afterwards and confirm nothing with that prefix remains.
- The connector's `outlook_delete_event` reports success even for ids that
  don't exist, so confirm every delete by reading the calendar back.
- A deleted event's id returns `400 RequestBroker--ParseUri` from Graph, not 404.
- To exercise tools without the desktop app, build the server with real
  settings and call it through `mcp.Client` in-process (`M365_MCP_SETTINGS`
  set; the token cache in `%USERPROFILE%\.m365-mcp\` is used silently).
  `MCPServer` calls `logging.basicConfig` when created, so such scripts show
  httpx request lines; `m365-mcp serve` doesn't, because its own logging
  setup runs first.
- Print counts and shapes, not the contents of real events.

## Environment gotchas (Windows)

- The Claude desktop app is MSIX-packaged: writes under `%APPDATA%` /
  `%LOCALAPPDATA%` from processes it starts can be redirected into a private
  copy. That's why the token cache and server log live in
  `%USERPROFILE%\.m365-mcp\` and the desktop entry runs
  `.venv\Scripts\m365-mcp.exe` directly, not `uv run`.
- The app's config is
  `%LOCALAPPDATA%\Claude-Data\claude_pzs8sxrjxfjjc\claude_desktop_config.json`
  (Settings → Desktop app → Extensions → Edit config).
- Python is 3.14 at `C:\Python314` (`.python-version`); uv-managed Python
  downloads fail under the redirection.
- The repo is LF-only (`.gitattributes`). When writing files from Python, use
  `newline="\n"`.
- claude.ai chats get tool descriptions but not the server's MCP
  instructions, pick tools by name before loading descriptions, and cache a
  loaded description per chat (plan §0.15–§0.17). Anything Claude must follow
  when writing events goes in the description of the tool that writes them.

## Code layout

`src/m365_mcp/`: `settings.py`, `auth.py` (MSAL, DPAPI cache, app created on
first use), `graph.py` (`GraphClient`, `with_time_zone`; up to 4 attempts
within a 45 s per-call deadline, retries logged without URLs), `server.py`
(module loader). Each module is a package under `modules/` with `SCOPES`,
`instructions(context)` and `register(server, context)`. Calendar:
`models.py` (inputs validate themselves), `convert.py` (pure model ↔ Graph
JSON), `service.py` (Graph calls and rules), `tools.py` (descriptions, error
mapping to `ToolError`).

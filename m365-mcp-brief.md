# Project brief: m365-mcp, a local Microsoft 365 MCP server (Python + Microsoft Graph)

## Why this exists
I use Claude (desktop app, Windows) to turn emails (registration confirmations,
flight bookings, invitations) into Outlook calendar events. The built-in
Microsoft 365 connector can create and update events, but it is missing key
fields, so I finish every event by hand. This server fills those gaps.

Phase 1 is calendar. The server should be structured so other Microsoft 365
areas (To Do tasks, mail, contacts) can be added later as separate modules.

Calendar gaps found in real use:
- **Categories**: can't set them (I use "Eric's Schedule"; family ones are
  "Tera's Schedule", "Family Schedule", etc.)
- **Reminders**: can't set them (I usually want 5 minutes, not the 15 default)
- **Structured location**: only a plain-text string; can't set address/coordinates,
  so no map pin. Want to copy a resolved location from a past event, or set one
  from an address.
- **All-day toggle**: can't convert an all-day placeholder into a timed event
  (Graph rejects non-midnight start unless `isAllDay` is set false in the same PATCH)
- **Recurrence**: can't create recurring events (e.g. "3rd Sunday of every month"
  = `relativeMonthly`, `daysOfWeek: [sunday]`, `index: third`)

The M365 connector stays installed; this server complements it. Avoid
duplicating what the connector already does well (e.g. mail search/read),
so Claude isn't choosing between two near-identical tools.

## Stack
- Python 3.12+, managed with `uv`; src layout (`src/m365_mcp/`)
- Official MCP Python SDK (`mcp`, FastMCP style), **stdio** transport,
  registered in the Claude desktop app's MCP config on Windows
- `msal` for auth, with a persistent encrypted token cache
  (`msal-extensions`, DPAPI on Windows)
- `httpx` for Graph calls
- `pytest` (+ `respx` or similar) with mocked Graph responses; no live calls in tests
- Runs natively on Windows (not WSL); project lives at `C:\code\m365-mcp`

## Architecture
One server, organized by module, with shared infrastructure:

```
src/m365_mcp/
  auth.py        # shared: MSAL sign-in, token cache, scopes
  graph.py       # shared: Graph client, error handling, paging
  calendar.py    # phase 1: calendar tools
  tasks.py       # later: Microsoft To Do
  mail.py        # later: only what the M365 connector lacks
  contacts.py    # later
  server.py      # registers tools from enabled modules
```

- Each module registers its own tools; adding a module shouldn't touch the others
- Modules can be enabled/disabled via config, to keep the tool list (and
  Claude's context) small
- Each module declares the Graph scopes it needs; request scopes incrementally
  as modules are enabled rather than all up front

## Auth
- Entra app registration in my M365 Business Standard tenant (wedoitathome.com),
  public client, delegated permissions only
- Phase 1 scopes: `Calendars.ReadWrite`, `MailboxSettings.Read` (for master
  categories), `User.Read`, `offline_access`
- Later modules add their own (e.g. `Tasks.ReadWrite`, `Contacts.ReadWrite`,
  `Mail.ReadWrite`); anything that sends mail is opt-in and confirm-first
- Interactive or device-code sign-in on first run, silent refresh after
- Tenant ID / client ID in local config or `.env` (gitignored), not in code
- Never log tokens or full request headers

## Phase 1 calendar tools
1. `list_categories`: from `/me/outlook/masterCategories`
2. `search_events`: date range + optional text; returns id, subject, start/end,
   isAllDay, location (incl. address/coordinates), categories, reminder
3. `get_event`: full event, incl. structured location and recurrence
4. `create_event`: subject, start/end + time zone (support different start/end
   zones, e.g. flights EWR→SEA), isAllDay, body (HTML), showAs, categories,
   reminderMinutesBeforeStart / isReminderOn, location (displayName + optional
   address + coordinates), optional recurrence
5. `update_event`: same fields, PATCH semantics; must handle the
   all-day → timed conversion in a single request
6. `copy_location`: copy the structured location from one event to another
7. `delete_event`: by id; tool description should tell Claude to confirm with me first

Nice to have later: recurrence helpers ("3rd Sunday monthly"), creating from a
small template (title pattern, buffers, category, reminder).

## Questions to settle in the plan (before writing code)
1. **Graph SDK vs. thin client**: my lean is a small `httpx`-based client in
   `graph.py` (auth header, error mapping, `@odata.nextLink` paging, 429
   `Retry-After` retry) rather than `msgraph-sdk`. Briefly weigh both and confirm.
2. **Verify Graph details** against current Microsoft docs: permission names,
   `/me/outlook/masterCategories`, `calendarView` vs `events` for date ranges,
   structured `location` fields, recurrence patterns, and whether a single PATCH
   with `isAllDay: false` plus new start/end converts an all-day event.
3. **Sign-in flow**: interactive browser vs. device code, given the server is
   launched by the desktop app over stdio (no console for the user). How does
   first-run sign-in actually happen?
4. **Token cache**: confirm `msal-extensions` with DPAPI on Windows, and where
   the cache file lives.
5. **Config**: where tenant/client IDs and module on/off settings live, and how
   the desktop app config entry passes them.
6. **Models**: typed models (dataclasses or pydantic) for events/locations vs.
   plain dicts; keep tool inputs/outputs simple for Claude.
7. **Testing**: mocking approach for Graph, and a small manual smoke test
   against my real calendar once auth works.
8. **Tool descriptions**: wording that steers Claude well (when to use each
   tool, confirm-before-delete), since descriptions are what Claude sees.

Propose a plan and file layout covering these, then wait for my review.

## Personal settings stay out of the code
Keep the code generic, so the repo could be made public later. Anything
specific to me goes in a local settings file that git ignores (e.g.
`settings.local.toml`), with a committed `settings.example.toml` holding
placeholder values. That covers: tenant/client IDs, enabled modules, default
time zone, default category, default reminder minutes, and title/body
conventions. Code, tests, and fixtures should use made-up names and data,
never my real calendar contents.

## My event conventions (become my local settings; all overridable per call)
- Time zone: Pacific (America/Los_Angeles)
- Travel buffers are folded into the event: e.g. 9–11 play → 8:30–11:30 event,
  with the real times in brackets in the title: `Pickleball: Intermediate Open Play [9 - 11]`
- Body: short HTML, one fact per line (`<br>`), wrapped in a div at 11pt, no blank lines
- Default category for my own events: "Eric's Schedule"; default reminder 5 min
- Location text style when no pin: `Name (street, City, ST  ZIP)`

## Engineering expectations
- Small, typed, readable modules; shared code in `auth.py` / `graph.py`
- Clear errors back to Claude (surface Graph's error message, don't swallow it)
- Read-before-write where it matters; never overwrite a structured location
  with a text one unless asked
- Verify Graph details (permission names, endpoints, all-day PATCH behavior)
  against current Microsoft docs before relying on them
- README covering app registration, first-run sign-in, and the desktop app config entry
- I'll review everything; explain non-obvious Graph behavior in comments
- This is my boot.dev "build your own project" capstone; I'm using Claude Code
  to write it and reviewing/refining it myself

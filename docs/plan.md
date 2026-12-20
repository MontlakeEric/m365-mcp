# m365-mcp: phase 1 plan

Status (2026-12-13): phase 1 complete. Steps 1–13 are done, and the live smoke test
passed (20 of 20 checks; `docs/graph-notes.md`). See "Progress" at the end of §4. Revisions since the plan was
approved are marked in place (D7 revised, §0.15–§0.17, step 6, 10 and 11 results).
Sources were checked on 2026-12-12 against learn.microsoft.com (Graph v1.0), the MSAL Python
docs and PyPI, and the MCP Python SDK docs and spec. Anything the docs do not settle is marked
**UNVERIFIED** and gets checked live before tools rely on it (step 6, or the manual check in
step 12 for invitations).

## Decisions (revision 2)

| # | Decision |
|---|---|
| D1 | No `delete_event` tool. The connector's `outlook_delete_event` works on the same immutable event ids. |
| D2 | Token cache at `%USERPROFILE%\.m365-mcp\token_cache.bin`, DPAPI-encrypted, with no plaintext fallback. |
| D3 | One package per module (`modules/calendar/`). `tasks/` and `mail/` follow the same pattern later. |
| D4 | Bodies: tools take `body_lines: list[str]`. The server renders them in the format from your local settings (one fact per line, 11pt, no blank lines). Claude decides the content. Titles are entirely Claude's, with no templating. |
| D5 | The MCP SDK version is pinned exactly in `pyproject.toml`. |
| D6 | Duplicate protection has two layers: Graph's `transactionId` on create (covers retries of one call; the docs show no better mechanism), plus a pre-create check for an existing event with the same subject and start, which returns a warning and the existing id instead of creating, unless `allow_duplicate` is set. |
| D7 | Recurrence in phase 1 means creating a series; a series' recurrence pattern can't be edited. **Revised 2026-12-12:** `calendar_update_event` accepts occurrence (and exception) ids: a PATCH to one changes only that occurrence, which Graph turns into an exception (move one, change its show-as, location or categories). `series_master_id` changes the whole series. `calendar_update_attendees` stays limited to single events and series masters. Deleting one occurrence stays with the connector (`outlook_delete_event` on the occurrence id). **Step 10 (2026-12-13):** a series can change its time of day but not its dates (that would change the pattern), and changing its time resets every exception and brings back deleted occurrences (seen live). **Revised after review:** before a series time change the tool reads the master's `cancelledOccurrences` and `exceptionOccurrences`; if there are any, it refuses and lists them unless `reset_exceptions: true` (same pattern as `allow_duplicate`). Show-as, location and category changes don't reset them (seen live), so they aren't guarded. |
| D8 | Invitations get their own tool, `calendar_update_attendees`. It adds and removes specific people, only from an allowlist in your local settings, and its description tells Claude to confirm recipients first and to always use it for invitations, never the connector's attendee fields. |

---

## 0. What was wrong or missing in the brief

Things that needed a change:

1. **FastMCP is gone in the current MCP SDK.** `mcp` 2.x (latest 2.3.0, Oct 2026) renamed
   `FastMCP` to `MCPServer` (`from mcp.server import MCPServer`), and the old import path was
   removed, not deprecated. Errors for the model use `ToolError`
   (`mcp.server.mcpserver.exceptions`). The decorator style is the same. Pinned as `mcp==2.3.0`
   (D5); upgrades are a deliberate commit that bumps the pin and `uv.lock` together.
2. **Don't pass `offline_access` to MSAL.** MSAL Python adds `offline_access` itself and treats it
   as reserved. It belongs only in the app registration's API permissions. Phase 1 code requests
   `Calendars.ReadWrite`, `MailboxSettings.Read`, `User.Read`.
3. **The token cache and config stay out of `%LOCALAPPDATA%` / `%APPDATA%`.** The Claude desktop
   app on Windows is a packaged (MSIX) app, so files its child process writes there can be
   redirected into the app's private copy, and a `login` from your terminal would write a cache the
   server never sees. Hence D2. The README tells you to find the desktop config through the app's
   *Settings → Desktop app → Extensions → Edit config* rather than a documented path (see step 5).
4. **Locations: name + full address is enough (confirmed in step 6).** Graph does not geocode;
   it stores whatever `address` and `coordinates` you send. In Outlook on the web, a typed name +
   full address shows the full place card (address link, Directions) **with or without
   coordinates**. So:
   - **Main path:** `LocationInput` with `display_name` and a full `address`; `coordinates` stay
     optional.
   - **Reuse:** `copy_location` copies the whole location object from an event Outlook resolved
     (Bing `locationUri`, address, coordinates); the copy shows the same card.
   - Geocoding (Azure Maps, needs a key) stays out of phase 1.
5. **The all-day → timed PATCH rule isn't in the docs.** The event resource only says that when
   `isAllDay` is true, start and end must be midnight in the same time zone. Nothing documents
   what a PATCH with `isAllDay: false` plus new times does. Your real-world finding is the best
   evidence; the spike confirms it, and `update_event` always sends all three together.
6. **Event ids must match the connector's.** The connector returns immutable ids. Every request
   this server makes sends `Prefer: IdType="ImmutableId"`, so ids flow both ways between the two
   servers (search with one, update or delete with the other).

Things that were missing:

7. **Recurring events: occurrences vs series.** `calendarView` expands series into occurrences.
   Outputs carry `type` and `series_master_id`, so Claude can tell what an id is. Per D7 (revised),
   `calendar_update_event` takes any id: an occurrence or exception id changes only that one
   occurrence, a series master id the whole series. `calendar_update_attendees` accepts single
   events and series masters only, and refuses occurrence/exception ids with an error that gives
   the series master id. The docs say `range.startDate` must equal the event's start date; the
   server fills it in.
8. **Time zone names (confirmed in step 6).** Graph's examples use Windows names ("Pacific
   Standard Time"), but it accepts IANA names such as `America/Los_Angeles` in `dateTimeTimeZone`
   and in `Prefer: outlook.timezone`, and Outlook shows such events at the right time. So the
   tools take IANA names, validate them with `zoneinfo`, and send them to Graph **as-is**; no
   mapping to Windows names. Responses come back in the settings zone via
   `Prefer: outlook.timezone`.
9. **All-day end dates are exclusive.** Graph wants an all-day event on 14 March to end at
   midnight on 15 March. The tools take all-day dates as `YYYY-MM-DD` with an **inclusive** end
   date, and the server converts.
10. **Text search.** Graph doesn't document `$search` or `contains()` filters for calendar views.
    `search_events` fetches the date range and filters text on the server side (subject + location
    name). Ranges are capped (default 90 days, max 2 years).
11. **Categories that don't exist.** Graph accepts any string in `categories`, and a name that isn't
    in the master list shows up uncolored. The tools check names against the master list
    (case-insensitive), correct the case, and return a warning for unknown names rather than
    failing.
12. **Your conventions need a path to Claude.** Defaults (time zone, category, reminder) are applied
    server-side. Free-text guidance (buffer rules, how to give locations) goes into the server's
    MCP `instructions` and the descriptions of the tools that write events (§0.15), built from
    `settings.local.toml`, so it reaches Claude without being in the code. Body format is server-rendered (D4). Titles are Claude's.
13. **Non-default calendars.** Phase 1 uses your default calendar only. A `calendar_id` parameter
    can come later.
14. **The allowlist only governs this server.** The connector's `outlook_create_event` and
    `outlook_update_event` can still set attendees to anyone. That's outside this project's control.
    The `calendar_update_attendees` description tells Claude to always use it for invitations and
    never the connector's attendee fields, and the README says the connector isn't bound by the
    allowlist.
15. **Server instructions don't always reach Claude (found 2026-12-13).** In a claude.ai chat
    the desktop app relays this server's tools and their descriptions, but not its MCP
    `instructions`. A chat asked to create an event used the connector's `outlook_create_event`
    and never saw the conventions. So anything Claude must follow when creating or changing
    events goes in the description of the tools that do it, built at registration from local
    settings (see Q8). The instructions stay, for clients that pass them on.
16. **Chats pick tools by name before reading descriptions (found 2026-12-13).** In claude.ai,
    tools start deferred: a chat sees only tool names and loads a description when it looks a
    tool up. Given `calendar_create_event` and the connector's `outlook_create_event`, the first
    test chat looked up the connector's tool and never saw ours. Once a chat loaded ours, it
    followed the preference and conventions in the description. So the description can't win
    the choice on its own; the README tells you to set a standing preference in the client
    (use this server's `calendar_*` tools for your calendar, the connector for mail and
    deletes). Tool names stay as they are.
17. **Loaded descriptions are cached per chat (found 2026-12-13).** After the server restarts
    with a changed description or changed conventions, an existing chat keeps the version it
    already loaded; only new chats get the change.

---

## 1. Questions to settle

### Q1. Graph SDK vs thin client: **thin `httpx` client**

| | `msgraph-sdk` | thin client in `graph.py` |
|---|---|---|
| Size | Generated Kiota SDK, many dependencies, slow import | ~150 lines on `httpx` |
| Auth | Built around `azure-identity` credentials; MSAL + DPAPI cache needs an adapter | Calls our `auth.py` directly |
| Style | Async-only, fluent builders | Plain dicts; JSON in docs maps 1:1 to code |
| Startup | Import cost hits every stdio launch | Negligible |
| Review | Hard to read for a capstone | You can read every line |

The SDK's main win, typed models for every Graph resource, matters little when we touch three
resources. `graph.py` will do: base URL, bearer header from a token-provider callable, the
`ImmutableId` and `outlook.timezone` `Prefer` headers, `@odata.nextLink` paging with a page cap,
retry on 429/503/504 honoring `Retry-After` (max 3 tries; a wait over 30 s fails fast instead),
network errors retried for GET/PATCH/DELETE but for POST only when the caller marks it idempotent
(event creation, thanks to `transactionId`), and a `GraphError` that carries Graph's
`error.code` and `error.message`. **Revised 2026-12-13** (after a live 503 + read timeout, see
graph-notes): max **4** tries (waits 1, 2, 4 s); each retry is logged at INFO with only the
method, attempt and status or exception class (no URL, path or query), giving up is a WARNING,
and the error says how many attempts were made and that trying again shortly usually works.
**Also 2026-12-13:** an overall deadline of 45 s per call. Each attempt's timeout is cut to the
time left, and no retry or `Retry-After` wait starts unless 5 s would be left for the attempt;
giving up says Microsoft Graph is having trouble and to try again shortly. It uses sync `httpx.Client`; MSAL is sync, and the SDK runs sync
tools on a worker thread.

### Q2. Graph details (checked)

| Item | Finding |
|---|---|
| Permissions | `Calendars.ReadWrite` is the least-privileged delegated permission for create and update. List/calendarView need only `Calendars.ReadBasic`, covered by ReadWrite. `MailboxSettings.Read` for master categories and supported time zones. `User.Read` for `whoami`. `offline_access`: registration only. |
| Invitations | Covered by `Calendars.ReadWrite`; **no `Mail.Send` needed.** The create and update pages list only `Calendars.ReadWrite`, and the create page says that when an event has attendees "the server sends invitations to all attendees" and that this "can't be configured". Exchange sends them from the organizer's mailbox. No other permission or setup is needed. |
| Attendee PATCH | The docs don't state outright that a PATCH replaces the attendee collection, but that's standard for collections in a PATCH, and it's what the connector documents. The tool reads the current list and sends the full merged list, which is correct either way. The docs do say: "An event update that includes only the attendees property in the request body sends a meeting update to only the attendees that have changed." So the attendee PATCH body contains **only** `attendees`. |
| Concurrency | `changeKey` changes on every edit, but `If-Match` on event PATCH is not documented. The read-then-write window is a few hundred milliseconds; the tool re-reads after writing and reports the final list, so a clash would be visible. |
| Duplicate protection | `transactionId`: "A custom identifier specified by a client app for the server to avoid redundant POST operations in case of client retries to create the same event." No `Idempotency-Key` or similar header is documented. `create_event` generates one UUID per tool call, and `graph.py` reuses it on retries. That doesn't cover Claude calling the tool twice, so `create_event` also checks first for an existing event with the same subject and start (§3.4) and returns it with a warning instead of creating, unless `allow_duplicate` is true. |
| Master categories | `GET /me/outlook/masterCategories` returns `id`, `displayName`, `color` (`none`, `preset0`–`preset24`; preset0 = Red, preset7 = Blue, and so on). |
| calendarView vs events | `GET /me/calendarView?startDateTime=…&endDateTime=…` returns occurrences, exceptions and single events: **use this for date ranges**. `/me/events` returns single events and series masters, unexpanded. Range values without an offset are read as UTC regardless of `Prefer: outlook.timezone`, so the server always sends an explicit offset. Paging is not described on the page; the client follows `@odata.nextLink` generically. |
| Structured location | `location` (and `locations`) have `displayName`, `locationType` (read-only), `locationUri`, `uniqueId`/`uniqueIdType` (internal), `address` (`street`, `city`, `state`, `postalCode`, `countryOrRegion`), `coordinates` (`latitude`, `longitude`, `altitude`, `accuracy`, `altitudeAccuracy`), `locationEmailAddress`. PATCHing `location` replaces `locations`. |
| Recurrence | `pattern.type`: `daily`, `weekly`, `absoluteMonthly`, `relativeMonthly`, `absoluteYearly`, `relativeYearly`; `index`: `first`…`fourth`, `last`. "Third Sunday monthly" is `{"type":"relativeMonthly","interval":1,"daysOfWeek":["sunday"],"index":"third"}`. `range.type`: `endDate`, `noEnd`, `numbered`; `startDate` must match the event's start date. `firstDayOfWeek` is "required" for weekly on one page and optional on another, so the server always sends it. |
| All-day PATCH | Not documented (§0.5). Spike. |

### Q3. Sign-in flow

1. **`m365-mcp login` (first run, from your terminal).** Runs `acquire_token_interactive`: MSAL
   starts a loopback listener on `http://localhost`, opens your default browser, and writes the
   token cache. Also `m365-mcp whoami` and `m365-mcp logout`.
2. **At runtime the server only calls `acquire_token_silent`** (refresh token in the cache).
3. **If silent fails**, the server tries `acquire_token_interactive` itself with a 120 s timeout
   (no console needed). If that fails or times out, the tool returns a `ToolError` telling Claude
   to ask you to run `m365-mcp login`.

Not chosen for now: the WAM broker (needs a parent window handle; behaviour from a windowless
child process is undocumented) and MCP URL elicitation (only on older protocol connections, and
Claude desktop support is unknown).

App registration (README): public client, platform "Mobile and desktop applications", redirect URI
`http://localhost`, delegated permissions as above.

### Q4. Token cache

`msal-extensions` 1.3.1 (still maintained): `build_encrypted_persistence(path)` uses DPAPI on
Windows, wrapped in `PersistedTokenCache` (file lock, so `login` and a running server can't corrupt
each other). DPAPI encryption doesn't depend on the folder, so it applies the same under
`%USERPROFILE%`. No plaintext fallback: if encryption is unavailable the server errors (D2). Path
overridable as `paths.token_cache`. The `.gitignore` already covers `*.bin` and `token_cache*`.

### Q5. Config

- **`settings.local.toml`** (gitignored) holds everything personal; **`settings.example.toml`**
  (committed) has placeholders. Read with stdlib `tomllib`.
- **Where it's found:** `M365_MCP_SETTINGS` env var if set, else `settings.local.toml` in the
  current directory. The fallback is only for terminal use (`m365-mcp login` and `whoami` run
  from the project folder). The desktop app's working directory is not the project folder, so
  **the desktop entry must set `M365_MCP_SETTINGS` to the file's absolute path**. At startup
  `serve` logs which file it loaded and how it was found (env var or current directory). If the
  file is missing, it exits with an error naming the path it tried and `M365_MCP_SETTINGS`.
- **Shape** (example values, as in `settings.example.toml`):

```toml
[auth]
tenant_id = "00000000-0000-0000-0000-000000000000"
client_id = "00000000-0000-0000-0000-000000000000"

[modules]
enabled = ["calendar"]

[paths]
# token_cache = "C:/Users/you/.m365-mcp/token_cache.bin"   # default shown

[calendar]
time_zone = "America/Los_Angeles"
default_categories = ["My Schedule"]
default_reminder_minutes = 5
conventions = """
Free text for Claude, added to the server instructions and the event-writing tools'
descriptions: travel-buffer rules, how to give locations (name + full street address, never
the address in the name), and so on.
"""

[calendar.body]
# Each line is HTML-escaped, blank lines are dropped, lines are joined with
# line_separator and substituted for {lines}.
template = '<div style="font-size:11pt">{lines}</div>'
line_separator = "<br>"

# Only these people can be invited by calendar_update_attendees.
[[calendar.invitees]]
name = "Alex Example"
email = "alex@example.com"

[[calendar.invitees]]
name = "Sam Example"
email = "sam@example.com"
```

- **Desktop entry** (README): launch the venv's script directly, not `uv run`.

```json
"m365": {
  "command": "C:\\code\\m365-mcp\\.venv\\Scripts\\m365-mcp.exe",
  "args": ["serve"],
  "env": { "M365_MCP_SETTINGS": "C:\\code\\m365-mcp\\settings.local.toml" }
}
```

- **`uv run` vs. the venv's `m365-mcp.exe`.** The MCP docs show
  `uv --directory <project> run <script>`. Here that runs uv as a child of the packaged Claude
  app, so uv's own folders (its package cache under `%LOCALAPPDATA%\uv\cache` and managed Pythons
  under `%APPDATA%\uv\python`) can be redirected into the app's private copy. In step 1 a
  uv-managed Python download already broke this way.

  | | `uv run` | `.venv\Scripts\m365-mcp.exe` |
  |---|---|---|
  | AppData redirection | uv reads and writes its cache (and possibly a Python download) inside the app's private copy, separate from the cache your terminal uses | Never touches uv or AppData. Only the venv, which is in the project folder |
  | Startup | uv checks the lockfile and may re-sync the venv on every launch. A sync from inside Claude can install packages, or fail offline | Starts Python directly |
  | Stale code | Always in sync with `uv.lock` | Our own code is installed editable, so edits take effect on the next start. Dependency changes need `uv sync` in your terminal first |
  | Interpreter | Whatever uv resolves | Fixed when the venv was made (`C:\Python314`, outside AppData) |
  | Config | Needs uv's full path and `--directory` | Needs only the exe path |

  **Choice: the venv exe.** It keeps uv entirely out of the desktop app's process. The cost is
  running `uv sync` yourself after pulling dependency changes, which the README will say. If you
  ever want `uv run` instead, use `uv run --no-sync` with `UV_CACHE_DIR` pointing outside AppData.
  Step 5 checks the chosen entry in the real app.

- **Incremental scopes:** each module declares `SCOPES`; the server requests the union for enabled
  modules. Enabling a new module makes silent acquisition fail for the new scope, which triggers
  the interactive consent path in Q3. Invitations add no scope.

### Q6. Models: **Pydantic** (already a dependency of `mcp`)

- **Tool inputs** are typed parameters with `Annotated[..., Field(description=...)]`; nested inputs
  (`LocationInput`, `RecurrenceInput`) are small Pydantic models.
- **Tool outputs** are Pydantic models (`EventSummary`, `EventDetail`, `Category`,
  `AttendeeChange`), flattened and snake_case, e.g. `reminder_minutes: int | None` (None = off).
- **Graph side stays dicts.** Pure functions in `convert.py` map models ↔ Graph JSON: all-day
  dates, time zones (IANA, sent as-is), recurrence, location, body rendering, attendee merge.

### Q7. Testing

- **Unit tests:** `pytest` + `respx`. A fake token provider replaces MSAL. Fixtures are made-up
  JSON ("Example Pottery Class", `alex@example.com`), never your calendar or family.
- **Coverage focus:** `convert.py`, `graph.py` (paging, 429 + `Retry-After`, error mapping,
  headers, transactionId reuse on retry), the duplicate check (same subject + start found,
  different case/whitespace, same subject at another time, all-day vs timed, `allow_duplicate`
  bypass), update rules (all-day → timed, structured-location
  guard, occurrence ids accepted, attendee warning), attendee merge (occurrence refusal, add, remove, already present, not present,
  allowlist refusal, case-insensitive matching, PATCH body contains only `attendees`), settings,
  scope union.
- **Tool-level tests** call the registered tools through the SDK's in-memory client, so the schema
  Claude sees is tested too.
- **Live smoke test:** `scripts/smoke.py`, run by hand, never by pytest. It creates events titled
  `[m365-mcp smoke] …`, exercises create / update (incl. all-day → timed) / copy_location /
  recurrence, and deletes only the events it created. It never invites anyone; invitations are
  checked by hand in step 12 with an address you control.

### Q8. Tool descriptions

Say *when* to use the tool and when to use the connector instead; state defaults; give one
concrete example for anything easy to get wrong. Anything that emails people says so and tells
Claude to confirm first. Drafts are in §3.

Because some clients drop the server instructions (§0.15), the tools that write events
(`calendar_create_event`, and `calendar_update_event` in step 10) carry their own context:
- a sentence telling Claude to prefer them over the connector's `outlook_create_event` /
  `outlook_update_event` for events on the user's own calendar;
- the user's time zone and the `conventions` text from `settings.local.toml`, appended at
  registration (`with_user_context` in `tools.py`). Nothing personal is in the repo; tests use
  made-up conventions.
Read-only tools don't repeat the conventions.

---

## 2. Files and folders

```
m365-mcp/
  pyproject.toml            # uv project, src layout, mcp==2.3.0, entry point m365-mcp
  uv.lock
  README.md                 # app registration, login, desktop config entry, settings
  settings.example.toml
  docs/
    plan.md                 # this file
    graph-notes.md          # Graph behaviour confirmed live (step 6, step 12)
  scripts/
    smoke.py                # manual live test
  src/m365_mcp/
    __init__.py
    __main__.py             # CLI: serve (default) | login | logout | whoami
    settings.py             # load/validate TOML into Pydantic settings
    auth.py                 # MSAL app, encrypted cache, silent → interactive, scope union
    graph.py                # GraphClient, GraphError, paging, retry
    server.py               # build MCPServer, load enabled modules, build instructions
    modules/
      __init__.py           # module protocol: NAME, SCOPES, register(server, ctx)
      calendar/
        __init__.py         # NAME="calendar", SCOPES=[...], register()
        settings.py         # CalendarSettings: validates the [calendar] section
        models.py           # Pydantic inputs/outputs
        convert.py          # model <-> Graph JSON, time zones, recurrence, all-day, body
        service.py          # Graph calls + rules (read-before-write, guards, attendee merge)
        tools.py            # tool functions + descriptions (thin layer over service)
  tests/
    conftest.py             # fake token provider, respx router, settings fixture
    fixtures/               # made-up Graph JSON
    test_settings.py
    test_auth.py
    test_graph.py
    calendar/
      test_settings.py
      test_models.py
      test_convert.py
      test_tools.py         # search + get, error mapping
      test_create.py        # create, duplicate check, tool descriptions
      test_update.py        # update rules, occurrences/series, location guard, categories
      test_copy_location.py # raw copy, recurring targets, guard, description
```

- **Module loading:** `server.py` imports `m365_mcp.modules.<name>` for each enabled name with
  `importlib`, so adding `tasks` means adding a folder and enabling it, with no edits elsewhere.
- Dev tooling: `ruff` (lint + format), `pytest`, and `deptry` (undeclared or unused
  dependencies) as dev dependencies. Build backend `uv_build`. Each runtime dependency is added
  in the step that first imports it, so every commit passes `deptry`.

---

## 3. Phase 1 tools

Names carry a module prefix (`calendar_…`). Every tool returns structured output. Graph errors
come back as `ToolError` with Graph's code and message.

### Shared types

- **EventTime (input):** `date_time: str` local wall time, no offset, e.g. `"2026-03-14T09:00"`;
  `time_zone: str | None` IANA name, defaults to the settings time zone.
- **LocationInput:** `display_name: str`; `address: {street, city, state, postal_code,
  country_or_region}` (all optional); `coordinates: {latitude, longitude}` (optional). A name +
  full address is enough for Outlook's place card and directions; coordinates add nothing visible.
- **RecurrenceInput** (create only):
  `pattern: "daily" | "weekly" | "absolute_monthly" | "relative_monthly" | "absolute_yearly" | "relative_yearly"`;
  `interval: int = 1`; `days_of_week: list[weekday] | None`;
  `week_of_month: "first" | "second" | "third" | "fourth" | "last" | None` (relative patterns);
  `day_of_month: int | None` (absolute patterns); `month: int | None` (yearly);
  `ends: {on_date: "YYYY-MM-DD"} | {after_occurrences: int} | null` (omitted or null = no end).
  The server derives `range.startDate` and `firstDayOfWeek`.
- **Location (output):** `display_name`, `address` (or null), `coordinates` (or null),
  `is_structured: bool`.
- **Attendee (output):** `name`, `email`, `type` (`required` / `optional`), `response`
  (`none` / `accepted` / `declined` / `tentativelyAccepted` / …).
- **EventSummary (output):** `id`, `subject`, `start` / `end` (`{date_time, time_zone}`),
  `is_all_day`, `location`, `categories`, `reminder_minutes` (null = off), `show_as`, `type`
  (`single` / `occurrence` / `exception` / `series_master`), `series_master_id`,
  `attendee_count`, `web_link`.
- **EventDetail (output):** EventSummary plus `body_html`, `recurrence` (RecurrenceInput shape, or
  null), `is_organizer`, `attendees: list[Attendee]`, `warnings: list[str]`. **Revised
  2026-12-13:** `attendees` and `attendee_count` leave out the organizer, and EventDetail adds
  `organizer: {name, email}` (null without an address), so invitations from other people
  still show who sent them. EventSummary has no organizer field.

### 3.1 `calendar_list_categories`

- **Input:** none.
- **Output:** `list[{name, color}]`, color as a friendly name ("Red", "Blue", …).
- **Description:** "List the Outlook categories defined for this mailbox (name and color). Use
  this to find the exact category names before setting categories on an event."
- Annotations: read-only.

### 3.2 `calendar_search_events`

- **Input:** `start_date: "YYYY-MM-DD"`, `end_date: "YYYY-MM-DD"` (inclusive, max 2 years);
  `text: str | None` (a phrase, matched as a case-insensitive substring of the subject or
  location name);
  `has_structured_location: bool | None`; `limit: int = 50` (max 200).
- **Output:** `{events: list[EventSummary], truncated: bool}`.
- **Description:** "Find events on your own calendar in a date range, with optional text that
  matches the subject or location name. Returns categories, reminder and structured location
  (address/coordinates), which `outlook_calendar_search` doesn't show. Recurring series appear as
  individual occurrences: use `series_master_id` to change the whole series, or an occurrence's
  own id to change just that occurrence. Prefer a narrow date range or text, since a wide range
  easily hits the limit. To find a resolved location to reuse, search past events by place name
  with `has_structured_location: true`."
- Annotations: read-only.

### 3.3 `calendar_get_event`

- **Input:** `event_id: str` (ids from this server or the M365 connector both work).
- **Output:** EventDetail.
- **Description:** "Get one event's full details: body, structured location, recurrence pattern,
  categories, reminder and attendees with their responses. Use before updating an event when you
  need its current values."
- Annotations: read-only.

### 3.4 `calendar_create_event`

- **Input:** `subject`; `start: EventTime`, `end: EventTime` (separate zones allowed); or for
  all-day: `is_all_day: true` with `start_date` / `end_date` (`YYYY-MM-DD`, end inclusive);
  `location: LocationInput | None`; `categories: list[str] | None` (default from settings);
  `reminder_minutes: int | None` (default from settings; `0` = at start); `reminder_off: bool`;
  `show_as: "free" | "tentative" | "busy" | "oof" | "workingElsewhere"` (default busy);
  `body_lines: list[str] | None`; `recurrence: RecurrenceInput | None`;
  `allow_duplicate: bool = false`. No attendees.
- **Behaviour:**
  1. **Duplicate check** (skipped if `allow_duplicate`): query `calendarView` for a one-minute
     window at the new event's start (for all-day events, that date) and look for an event
     whose subject matches (trimmed, case-insensitive) and whose start is the same instant (for
     all-day events, the same date and also all-day). For a recurring event, the check uses the
     first occurrence's start. If one is found, nothing is created, and the result returns that
     event with a warning.
  2. Create with a fresh `transactionId` per call (reused by `graph.py` on retry). Renders
     `body_lines` with the settings template.
- **Output:** `{created: bool, event: EventDetail, warnings: list[str]}`. When `created` is
  false, `event` is the existing event and `warnings` says why, e.g. "An event 'Pottery Class'
  already starts at 2026-03-14 09:00 America/Los_Angeles (id …). Nothing was created. Pass
  allow_duplicate: true to create another." Other warnings (unknown category) appear here too.
- **Description:** "Create an event on your own calendar with categories, a reminder, a
  structured location (address and/or coordinates) and optional recurrence. It never sends
  invitations; to invite family members, finish the event first and then use
  `calendar_update_attendees`. Start and end take local time plus an IANA time zone and may
  differ (a flight from `America/New_York` to `America/Los_Angeles`). All-day events take dates
  with an inclusive end date: a single day is `start_date = end_date`. Pass the body as
  `body_lines`, one fact per line, with no HTML; the server formats it. If categories or reminder
  are omitted, the user's defaults apply. Recurrence example, third Sunday of every month:
  `{pattern: "relative_monthly", days_of_week: ["sunday"], week_of_month: "third"}`. If an event
  with the same subject and start already exists, nothing is created and the existing event is
  returned with `created: false`; tell the user, and only retry with `allow_duplicate: true` if
  they confirm they want a second copy."
- Annotations: not read-only, not destructive, not idempotent.

### 3.5 `calendar_update_event`

- **Input:** `event_id`; any of the create fields except `recurrence` (omitted = unchanged);
  `categories` replaces the list, and `add_categories` / `remove_categories` edit it;
  `replace_structured_location: bool = false`. No attendees.
- **Behaviour:** reads the event first. Accepts single events, series masters, and occurrence or
  exception ids (D7, revised): a PATCH to an occurrence id changes only that occurrence (Graph
  makes it an exception); the series master id changes every occurrence. The result says which
  was changed. If the event is all-day and new timed start/end are given, the PATCH sends
  `isAllDay: false` with the new start and end in the same request (and the reverse for timed →
  all-day). If the current location is structured and the new location has only a display name,
  it refuses unless `replace_structured_location` is true. If the event has attendees, the result
  includes a warning that they were sent an update.
- **Output:** EventDetail. **Revised in step 10:** `{scope, changed, event: EventDetail,
  warnings}`, like `CreateResult`: `scope` is `event` / `occurrence` / `series` (what was
  changed), `changed` lists the fields sent (empty when nothing needed changing, in which case
  nothing is written).
- **Also in step 10:** times change as a whole (both `start` and `end`, or `start_date`
  with an optional `end_date`); `is_all_day` is implied by which are given, and a lone
  `is_all_day` or `end` is refused before reaching Graph. A series master's start must stay on
  its current date. Changing its time is refused, listing the dates of moved/changed and
  deleted occurrences that would be undone, unless `reset_exceptions: true` (then the
  result warns with the same list); a series without them changes silently (graph-notes).
  The PATCH response's id is used for the read-back.
- **Description:** "Change fields on an existing event on your own calendar; anything you leave
  out stays as it is. Handles turning an all-day placeholder into a timed event: just pass the new
  start and end. For a recurring event, pass an occurrence's own id to change just that one
  occurrence (for example to move it, or change its show-as, location or categories), or its
  `series_master_id` to change the whole series. To delete a single occurrence, use the
  Microsoft 365 connector's `outlook_delete_event` with the occurrence's id. If the event already
  has attendees,
  every change emails them an update, so make all edits before inviting people. Won't replace an
  address/coordinates location with plain text unless `replace_structured_location` is true."
- Annotations: not read-only, not destructive, idempotent.

### 3.6 `calendar_copy_location`

- **Input:** `source_event_id`, `target_event_id`, `replace_structured_location: bool = false`.
- **Behaviour:** GET the source's `location` and PATCH the target with that **raw Graph object**
  unchanged (`locationUri`, `locationType`, `uniqueId`, `uniqueIdType` included). It never
  round-trips through the `Location` model, which drops those fields; the spike proved only the
  raw copy.
- **Output:** `{target: EventSummary, copied: Location}`. **Revised in step 11:** `{scope,
  copied: bool, location: Location, target: EventSummary, warnings}`, like `UpdateResult`:
  `scope` is `event` / `occurrence` / `series` (D7: an occurrence id changes only that
  occurrence, a series master id the whole series), `copied` is false when the target already
  had exactly that location (nothing written). The source is read with `$select=subject,location`
  only. A target whose location has an address/coordinates is refused unless
  `replace_structured_location`; the source and target can't be the same event; a source with
  no location is refused; attendees (other than the organizer) get the same warning as update.
  The description prefers it over retyping or the connector's `outlook_update_event`, and
  carries the time zone and conventions (`with_user_context`), since conventions cover
  locations.
- **Description:** "Copy the full location (name, address, coordinates and Outlook's place link)
  from one event to another, so it shows the same place card with directions. Use it to reuse a
  place Outlook resolved before; for a new place, pass a name and full address to
  create/update instead. Find a source with `calendar_search_events` and
  `has_structured_location: true`."
- Annotations: not read-only, not destructive, idempotent.

### 3.7 `calendar_update_attendees`

- **Input:** `event_id`; `add: list[str]` and `remove: list[str]`, each entry an email address or
  a name from the allowlist (case-insensitive); `attendee_type: "required" | "optional" =
  "required"` for added people. At least one of `add` / `remove` must be non-empty.
- **Behaviour:**
  1. Resolve every entry in `add` and `remove` against `[[calendar.invitees]]`. If any entry
     doesn't match, refuse the whole call with no changes:
     "Not on the invite allowlist: bob@example.com. Only these people can be invited: Alex
     Example, Sam Example." Removal uses the same allowlist, so this tool only ever emails family
     members.
  2. GET the event. Refuse if `is_organizer` is false (only the organizer can invite), and refuse
     occurrence/exception ids (D7).
  3. Merge: keep every current attendee as-is (anyone else on the event, their type and
     response), append adds that aren't already present, drop removes that are present. Skip
     no-ops and report them.
  4. If nothing changes, return without writing. Otherwise PATCH with a body containing **only**
     `attendees` (the full merged list), so Graph notifies only the changed attendees.
  5. GET again and return the final list.
- **Output:** `{event: EventSummary, attendees: list[Attendee], invited: list[str],
  removed: list[str], unchanged: list[str]}`. **Revised in step 12:** adds `scope`
  (`event` / `series`) and `warnings`, like the other write tools. Entries read
  `Name <address>`; an unchanged one says why (`: already invited` / `: not on the event`).
  `attendees` leaves out the organizer, like every output.
- **Decided in step 12:** the allowlist is checked before the event is read, so a refusal
  costs no Graph call; adding and removing the same person in one call is refused; the
  organizer's own address can't be added or removed (refused, even if it's on the
  allowlist); an attendee already on the event keeps their type and response (adding them
  again doesn't change optional to required); removing drops every entry with that
  address; the read-back warns if someone added is missing or someone removed is still
  there.
- **Description:** "Invite family members to an event on your own calendar, or remove them.
  Always use this tool for invitations. Never set attendees with the Microsoft 365 connector's
  `outlook_create_event` or `outlook_update_event`, because only this tool checks the user's
  invite allowlist and leaves other attendees untouched. Each
  person added gets an invitation email, and each person removed gets a cancellation email, sent
  from your mailbox. Before calling, show the user the event (subject, date) and the exact
  people to add or remove, and wait for them to confirm. Only people on the user's invite
  allowlist can be added or removed; anyone else is refused. Other attendees already on the event
  are left untouched. Do this as the last step: after people are invited, every change to the
  event emails them an update."
- Annotations: not read-only, destructive (sends email), idempotent, open-world.
- **Revised in step 12:** the description also takes the time zone and conventions
  (`with_user_context`), names `series_master_id`, says an occurrence's own id is refused,
  and says the whole call is refused if anyone isn't on the allowlist. It doesn't list
  the allowlist's names (they're personal; a refusal lists them).

---

## 4. Steps (one reviewable commit each)

1. **Scaffold.** `uv init --package`, Python 3.12, src layout, `mcp==2.3.0`, `httpx`, `msal`,
   `msal-extensions`; `pytest`/`respx`/`ruff` dev deps; `__main__.py` with a `serve` stub
   (MCPServer with no tools); README skeleton. Check: `uv run m365-mcp --help`, `uv run pytest`.
2. **Settings.** `settings.py` (shared sections: `auth`, `modules`, `paths`) and
   `modules/calendar/settings.py` (the `[calendar]` section, validated by the module itself, so a
   new module brings its own settings without touching shared code). `settings.example.toml`
   (including body format and invitee allowlist), env-var lookup, validation errors that name the
   bad key. Tests.
3. **Graph client.** Adds `httpx`. `graph.py` with injected token provider, headers, paging,
   retry, `GraphError`. Tests with respx.
4. **Auth + CLI.** Adds `msal`, `msal-extensions`. `auth.py` (encrypted cache, silent →
   interactive, scope union, refuse reserved scopes), `login` / `logout` / `whoami`. Unit tests with MSAL faked. README: app registration.
   *You:* register the app, fill `settings.local.toml`, run `m365-mcp login` and `whoami`.
5. **Server + first tool.** `server.py` (module loader, instructions), calendar module skeleton,
   `calendar_list_categories`. README: desktop config entry (the venv's `m365-mcp.exe`, not
   `uv run`; see Q5), with `M365_MCP_SETTINGS` set to the absolute path of
   `settings.local.toml`. `serve` logs the settings path and its source at startup. *You:* add the
   entry, restart Claude, ask it to list categories, and confirm in the server log that:
   - it started from `.venv`;
   - settings came from `M365_MCP_SETTINGS`, not the current directory;
   - it found the token cache under `%USERPROFILE%\.m365-mcp\`.
   *Found in step 5:* the packaged app reads
   `%LOCALAPPDATA%\Claude-Data\claude_pzs8sxrjxfjjc\claude_desktop_config.json` (shown by
   Settings → Desktop app → Extensions → Edit config), not `%APPDATA%\Claude\` as Anthropic's
   docs say. The file also holds the app's own preferences and the app rewrites it, so: quit the
   app first, then add `mcpServers` as a top-level key.
   `serve` also logs to `%USERPROFILE%\.m365-mcp\server.log`, so the check doesn't depend on
   where the packaged app keeps its own MCP logs. The MSAL app is created on first token use
   (creating it fetches the tenant's OpenID configuration), so startup needs no network.
6. **Graph spike (no product code).** A throwaway script against a test event with no attendees,
   to confirm: all-day → timed PATCH; IANA zones accepted or not; map pin from copied location
   and from typed address/coordinates; calendarView paging. Results go in `docs/graph-notes.md`.
   **Id compatibility with the connector** (D1 dropped `delete_event` on this assumption): the
   script creates a test event through `GraphClient` (same `ImmutableId` header the tools use) and
   prints its id. *You* then ask Claude to read that id with the connector's `read_resource`
   / `outlook_calendar_search` and delete it with `outlook_delete_event`, and we confirm that both
   work on the same id. If they don't, D1 is revisited before step 7.
   *Results (2026-12-12), details in `docs/graph-notes.md`:*
   - all-day ↔ timed works only with `isAllDay`, `start` and `end` in one PATCH;
   - IANA zones work in event times and `Prefer: outlook.timezone`, and Outlook displays them
     correctly, so there is no IANA → Windows mapping (§0.8);
   - name + full address gives a full place card with or without coordinates, and copying a
     resolved location reproduces its card (§0.4);
   - calendarView pages default to 10 and honour `$top`;
   - the connector reads, finds and deletes events by this server's ids, so D1 holds.
7. **Calendar models + convert.** `models.py`, `convert.py` (time zones as IANA names, all-day,
   recurrence, location, body rendering). Heavy unit tests.
8. **Search + get.** `calendar_search_events`, `calendar_get_event`. From here on,
   `ConversionError` (input that's valid alone but not together, such as end before start)
   reaches Claude as a `ToolError` with its message, like Graph and sign-in errors.
9. **Create.** `calendar_create_event` (duplicate check + `allow_duplicate`, defaults,
   transactionId, category check, body, recurrence). Repeat the step 6 id check with an event
   made by the real `calendar_create_event` tool, deleted through the connector.
   The duplicate check compares subject and start only, never reminders: Outlook clears
   `isReminderOn` on a one-off event when its reminder is dismissed (series occurrences keep
   theirs), so past single events read back with `reminder_minutes: null`. Nothing in this
   server "fixes" reminders on past events.
10. **Update.** `calendar_update_event` (read-before-write, all-day conversion, location guard,
    category add/remove, occurrence and series edits per D7 (revised), attendee warning). Its
    description says to prefer it over the connector's `outlook_update_event` and carries the
    time zone and conventions, like create (Q8).
    Live check (the connector reports success even for ids that don't exist, so each result is
    confirmed by reading the calendar back):
    1. Create a test series with `calendar_create_event` (no attendees, reminders off, free).
    2. Edit one occurrence by its own id (move it and change its show-as); confirm that one
       became an exception with the new values and every other occurrence is unchanged.
    3. Delete a different occurrence with the connector's `outlook_delete_event`; confirm only
       that occurrence is gone and the series master and other occurrences remain.
    4. Delete the series and confirm nothing is left.
    The `calendar_search_events` description already says an occurrence's own id changes just
    that occurrence; once this step lands that's true of this server too, so check the wording
    still matches the final behaviour.
    *Results (2026-12-13), details in `docs/graph-notes.md`:* steps 1–4 behaved as planned (the
    occurrence kept its id as it became an exception). An extra check, changing the series
    master's time on the same date, moved every occurrence but **reset the series**: the
    exception lost its changes and the deleted occurrence came back. The tool now warns about
    this in its description and result. The search description still matches; it now names
    `calendar_update_event`.
    *After review (2026-12-13):* warning after the fact became a guard with
    `reset_exceptions`. Checked live on a second test series: the guard finds moved and
    deleted occurrences in one GET, refuses without writing, and proceeds with the flag; a
    series-wide show-as, location or category change leaves one-off changes alone.
11. **Copy location.** `calendar_copy_location`, copying the raw Graph location object (§3.6).
    Live test source: your "Pickle at the Palms" event on 9 Nov 2026, the one of 19 with a
    structured location.
    *Results (2026-12-13), details in `docs/graph-notes.md`:* PATCHing the raw object copied
    all seven `location` fields exactly onto a single event, one occurrence (only that one
    changed, and became an exception) and a series master (every occurrence took it). A repeat
    copy wrote nothing, and the source was unchanged.
12. **Attendees.** `calendar_update_attendees` (allowlist, organizer check, merge, attendees-only
    PATCH; single events and series masters only, occurrence/exception ids refused with the
    series master id, per D7). Unit tests for every merge case. *You:* put an address you control on the allowlist and
    check by hand that the invite, a second add (no duplicate email to the first person), and a
    removal behave as expected. Results go in `docs/graph-notes.md`.
    *Notes for step 12, from steps 10–11 (2026-12-13):*
    - **Merge on the raw Graph list, not the model.** `attendees` and `attendee_count` in
      every output now leave out the organizer (`convert.other_attendees`), and the
      connector's `outlook_create_event` lists the organizer as an attendee. The merge must
      start from the event's raw `attendees` JSON and keep every entry it doesn't add or
      remove, the organizer's included, or the PATCH would drop it. Refusing to add or
      remove the organizer's own address is reasonable; decide and test it.
    - **Already in place:** `[[calendar.invitees]]` is parsed and checked for duplicates
      (`modules/calendar/settings.py`, `Invitee`); search and get select `organizer` and
      `isOrganizer`; `EventDetail.organizer` shows who organized an event; the
      create/update/copy descriptions already point to `calendar_update_attendees`.
    - **Description:** like create/update/copy (§0.15–§0.17, Q8): prefer it over the
      connector's attendee fields, confirm recipients with the user first, and append the time
      zone and conventions with `with_user_context`. Annotations: destructive (sends email).
    - **Retries resend the PATCH.** `graph.py` retries PATCH on 429/503/504 and network errors
      (4 attempts within 45 s). Repeating an attendees-only PATCH with the same full list
      should send no second email, since nothing changed between them: **UNVERIFIED**, so
      watch for duplicate emails in the manual check, or don't retry this PATCH on network
      errors. **Checked live:** a repeated PATCH sent no second email; normal retries stay.
    - **Series masters:** whether changing a master's attendees touches its exceptions (they
      can hold their own attendee lists) is **UNVERIFIED**. Check it in the manual test with a
      series that has a moved occurrence, the same way step 10 checked time changes.
      **Checked live:** it does. The exception takes the change and keeps its move, and each
      person added or removed gets one email for the series plus one per exception.
    - **Live checks:** test events still follow CLAUDE.md (`[m365-mcp …]`, far future, free,
      no reminders). Only the user's own controlled address goes on the allowlist for the
      manual invite test, and only the user runs that test.
    *Done in step 12 (2026-12-13):* the tool as in §3.7 (decisions and revisions marked
    there). The merge is `convert.merge_attendees` (pure); `service.update_attendees`
    resolves the allowlist, applies the guards and sends `{"attendees": …}` only. The PATCH
    keeps the client's normal retries (network errors included) until the manual check
    shows whether a repeated attendees-only PATCH sends a second email; the two
    **UNVERIFIED** points above are still open, and the results go in `graph-notes.md`.
    *Manual check (2026-12-13), details in `graph-notes.md`:* invite, a second add (no
    email), removal, a repeated PATCH (one email) and a series master with a moved
    occurrence all behaved as planned. On a series, each person added or removed also gets
    one email per exception, so the description says so and, on a series with exceptions,
    the result warns with the count (read from the master's expanded
    `exceptionOccurrences`).
13. **Smoke test + README finish.** `scripts/smoke.py`, run it live together, finish the README
    (including the note that the connector isn't bound by the allowlist).
    *Done (2026-12-13):* `smoke.py` calls the real tools in-process through `mcp.Client`.
    Events are `[m365-mcp smoke] …` in March 2027 (free, no reminder, no attendees); it
    never calls `calendar_update_attendees`. Checks: create (defaults, structured location,
    body, duplicate refusal), all-day → timed, copy_location from a smoke-created source
    (and a repeat that writes nothing), one occurrence of a series, and the series
    time-change guard with and without `reset_exceptions`. It reads back every change,
    deletes only the ids it created (Graph `DELETE`, since the server has no delete
    tool), confirms each reads back as deleted and none are left, and prints PASS/FAIL
    and counts only. A preflight refuses to start if smoke events already exist;
    `smoke.py cleanup` removes leftovers. It sets logging to WARNING before the server is
    built, so no request lines are printed. The README is rewritten for setting up from
    scratch. *You:* run it live and send the output.
    *Live run (2026-12-13):* 20 checks, 20 passed, 0 failed, including the series and
    guard checks; cleanup left no smoke events (`graph-notes.md`).

Each step lands with `pytest`, `ruff check`, `ruff format --check` and `deptry .` all passing;
I stop after each for your review.

**Progress** (all pushed to `origin/main`):

| Step | Commit(s) |
|---|---|
| 1 Scaffold | `ef5a5cb` |
| 2 Settings | `1d2b156`, `722e374` |
| 3 Graph client | `996d4d8`, `0b520d1` |
| 4 Auth + CLI | `d3cabdb`, `2a8da8a` |
| 5 Server + first tool | `58240ba`, `86fadbe` |
| 6 Graph spike | `b7501f2`, `b028c8d`, `b3653dd` (spike events cleaned up) |
| 7 Models + convert | `0428f31` |
| 8 Search + get | `19ceeae`, `c01d355` |
| 9 Create | `40b1ef1`, `536007b`, `80f0042` |
| 10 Update | `6c5ffdf`, `bd9b76b`, `09c4a92` |
| 11 Copy location | `e355e66`; follow-ups `a9f21c0`, `362e6ea` (attendees without the organizer, `EventDetail.organizer`, Graph retries: 4 attempts within a 45 s deadline) |
| 12 Attendees | `2aed7d2`, `35bfc8c` (manual invite check, per-exception email warning) |
| 13 Smoke + README | `4e98edb`; live run recorded (this commit): 20/20 passed |

## 5. Deferred (not phase 1)

- Editing an existing series' recurrence pattern. (Editing a single occurrence moved into
  phase 1: D7, revised.)
- `calendar_id` for non-default calendars.
- Geocoding an address into coordinates (needs an Azure Maps key).
- WAM broker sign-in.
- Recurrence helpers and event templates (from the brief's nice-to-haves).

## 6. Phase 2 candidates

Gaps found by using the server from chats (started 2026-12-14). These are reminders, not
decisions or a build order beyond the first three items. §5 stays the list of ideas set aside during
phase 1.

1. **Tasks** (new `tasks/` module, D3; wanted first). Reminders that aren't tied to a time are
   kept as calendar events today. An event can't be marked done, so nothing shows what is
   overdue. Tasks (Microsoft To Do, the same tasks Outlook shows) have a status.
   - Start with three tools. `tasks_search`: by list, status, due date range or text, with an
     easy way to ask for overdue. `tasks_create`: title, notes, due date, reminder, list,
     importance, categories. `tasks_update`: change any of those, or mark complete or reopen.
   - The tools need list names and ids (`/me/todo/lists`): accept a list by name and use the
     default list when none is given.
   - Due is a date, not a time. The reminder is a separate date and time, so the tools should
     take them separately, in the user's time zone.
   - Needs `Tasks.ReadWrite` (checked 2026-12-17: the least-privileged delegated permission for
     updating a task), so signing in again. It doesn't reach mail or calendar.
   - No delete tool at first: marking complete covers most of it. Recurring tasks, checklist
     steps and task conventions or defaults in the local settings are later decisions.
   - Then move existing task-like events over, one at a time and confirmed: create the task
     first, then delete the event with the connector.
   - **UNVERIFIED:** whether a task's reminder appears in Outlook's Reminders window (try one by
     hand before building), how due dates behave across time zones, which filters the list call
     supports, and whether calendar categories carry over to tasks.
2. **Mark emails as read or unread** (first `mail/` module, D3). The connector can move mail to
   Deleted Items but has no tool for read status, so mail it deletes stays unread.
   - Likely `PATCH /me/messages/{id}` with only `isRead`.
   - Needs `Mail.ReadWrite`, which also allows editing, moving and deleting mail, so the limit
     has to be in the code: the tool sets `isRead` and nothing else. Adding the scope means
     signing in again.
   - Deleting stays with the connector. Mark as read first, then delete: the connector's message
     id changed when it moved the mail.
   - **UNVERIFIED:** the least-privileged permission, and whether message ids from the
     connector's search work with this server's immutable-id header.
3. **Invitations with no response needed** (wanted). Outlook's "Request responses" option: for
   events that only share information, such as a family member's flight, invitees shouldn't be
   asked to respond. No tool sets it today, so invitations ask for a response by default.
   - Event property `responseRequested` (boolean, default true). Add it to
     `calendar_create_event` and `calendar_update_event`, and return it from
     `calendar_get_event`.
   - Set it before inviting anyone: the attendee PATCH must contain only `attendees` (Q2), and
     changing it afterwards would email everyone an update.
   - Decide whether `calendar_update_attendees` should also take it, as a separate PATCH sent
     before the attendee one when the event has no attendees yet.
   - **UNVERIFIED:** what invitees see when it is false, in Outlook and other mail apps.
4. **Change an existing series' recurrence pattern.** Already in §5; came up again in use.
5. **Delete events.** The connector covers this and D1 decided against a tool, so only if using
   the connector for it becomes a nuisance.
6. **Handle an invitation in one step.** The connector can accept, decline or tentatively accept
   (`outlook_respond_to_event`), but that changes only the event and emails the organizer.
   Unlike Outlook's Accept button, it leaves the invite email in the inbox, and the event's
   category, show-as and reminder need a separate update. One tool could do it all: respond,
   set those fields, then mark the email read and move it to Deleted Items.
   - Came up with invites that only share someone's plans: accept, categorize, show as free, no
     reminder.
   - Moving mail goes beyond the `isRead`-only limit in item 2, so decide that first. Without it,
     the tool could still respond, set the event fields and mark the email read.
   - Responding emails the organizer, so it stays confirm-first, with an option not to send.
   - **UNVERIFIED:** how to find the invite email for an event.
7. **Reply to and send emails with attachments** (`mail/` module, with item 2). The connector's
   `outlook_send_draft` refuses any draft that has attachments, and a reply to an email with
   inline images (screenshots, a signature logo) carries them as attachments, so that reply
   can't be sent from a chat. The workaround, a new email with the same subject, loses the
   quoted original and may not group into the conversation.
   - Likely `POST /me/messages/{id}/createReply` (or `createReplyAll`), a PATCH for the
     recipients and text, then `POST /me/messages/{id}/send`.
   - Needs `Mail.Send` as well as `Mail.ReadWrite`, so the server could send email as the user.
     The limits have to be in the code: confirm-first, showing the exact recipients, and
     probably an allowlist like the one for invitations.
   - Smaller alternative: a tool that only removes attachments from a draft, so the connector
     can send it. Needs no `Mail.Send`, but the quoted images are lost.
   - Replying within a conversation comes first. Attaching new files is a separate decision.
   - **UNVERIFIED:** that quoted inline images and threading survive, and whether draft ids
     work across the connector and this server.
8. **Stop asking for a street address on every location** (small, wording only). The schema
   already makes `address` optional, but the tool descriptions tell Claude to give a full street
   address. For familiar places or a sports field it adds nothing, and Claude ends up looking
   addresses up. Whether to include one is the user's choice, so it belongs in `conventions`.
   - Say instead: the name is enough; add an address when the user or their conventions call for
     it, and Outlook then shows the place card with directions.
   - Places to change: `calendar_create_event`'s description, the `location` field on
     `calendar_update_event`, `LocationInput.address`, the end of `calendar_copy_location`'s
     description, and the README's location notes.
   - `settings.example.toml` has the same rule in its sample conventions. Show the address as a
     choice there.
   - Keep the guard that stops a name-only location from replacing one with an address, but
     reword its error: it tells Claude to give the full street address first, when a plain name
     may be what the user wants.

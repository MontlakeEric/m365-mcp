# Graph behaviour confirmed live

What Microsoft Graph v1.0 actually did against a real Exchange Online mailbox,
for the points [plan.md](plan.md) marked **UNVERIFIED**. Run with
`scripts/spike_graph.py` (step 6, 2026-12-12) on test events titled
`[m365-mcp spike] …` with no attendees. No real calendar contents are recorded
here.

## All-day ↔ timed PATCH (plan §0.5)

| PATCH body on an all-day event | Result |
|---|---|
| `isAllDay: false` + `start` + `end` together | **OK**. Event becomes 09:00–10:00 Pacific. |
| `isAllDay: false` only | **400** `ErrorInvalidRequest`: "Missing parameters: Event.Start." Unchanged. |
| `start` + `end` only (still all-day) | **400** `ErrorInvalidRequest`: "The Event.Start property for an all-day event needs to be set to midnight." Unchanged. |
| Timed → all-day: `isAllDay: true` + midnight `start`/`end` | **OK**. |

**Rule for `calendar_update_event`:** whenever `isAllDay`, `start` or `end`
changes, send all three together. A failed PATCH leaves the event unchanged.

## Time zones (plan §0.8)

- **IANA names are accepted in `dateTimeTimeZone`.** Creating with
  `timeZone: "America/Los_Angeles"` worked. The POST response echoed the IANA
  name, and `originalStartTimeZone` is stored as `America/Los_Angeles`.
- **IANA names are accepted in `Prefer: outlook.timezone`.** calendarView with
  `outlook.timezone="America/Los_Angeles"` returned times labelled with that
  IANA name; with `"Pacific Standard Time"`, the same times labelled with the
  Windows name.
- Without the `Prefer` header, times come back in UTC (all-day events too: as
  `00:00 UTC`, not converted).
- `supportedTimeZones(TimeZoneStandard=microsoft.graph.timeZoneStandard'Iana')`
  lists 553 zones (alias = IANA name); the default (Windows) list has 143.

**Consequence:** the planned IANA → Windows mapping (via `supportedTimeZones`)
isn't needed for Graph to accept times. `convert.py` can send the IANA name
from settings or the tool input as-is, and the client can send
`Prefer: outlook.timezone` with the settings' IANA zone. Outlook on the web
shows the IANA-zone test event at 09:00–10:00, alongside the one created with
the Windows name.

## Locations and map pins (plan §0.4)

### How Outlook stores a place it resolved

A test event where you picked a business from Outlook on the web's location
suggestions (`[m365-mcp spike] location source`) is stored as:

- `locationType: default`, `uniqueIdType: private`, `uniqueId` = the display
  name, the same as a typed location. It is not `localBusiness`/`bing`.
- `locationUri` = a Bing local-business URL
  (`https://www.bingapis.com/api/v6/localbusinesses/<id>`).
- Full `address` and `coordinates`.
- `locations` holds the same object plus `addedBy: ""`.

So the only things that mark it as resolved are `locationUri`, `address` and
`coordinates`; no field holds anything a typed location can't. (Older events
in this mailbox do carry `localBusiness`/`bing`; they were probably created by
a different Outlook client.)

### Copying a location (`copy_location`)

- **Resolved source (copy 2):** POSTing the source's `location` object as-is
  gives a `location` identical in every field, `locationUri` included. In
  `locations`, the only difference is that the copy has no `addedBy` key
  (the source has `addedBy: ""`). **Outlook shows the copy with the same card
  as the source** (address, Directions).
- **Older `localBusiness`/`bing` source (copy 1):** stored unchanged too,
  `locationType` and `uniqueIdType` included, although the docs call
  `locationType` read-only. Its source was most likely a typed name from an
  invitation, so its "No address" card in Outlook says nothing about copying.

### Typed locations

| Sent | Stored | Outlook on the web card |
|---|---|---|
| Name + full address + coordinates | `default`/`private`, `locationUri: ""`, address and coordinates as sent | Full place card: name, address as a link, Directions |
| Name + full address, no coordinates | `default`/`private`, `locationUri: ""`, address as sent, `coordinates: {}` | Full place card: address and Directions (only the chip's initials avatar is missing) |

Graph does not geocode: an address sent without coordinates stays without
coordinates.

### Design consequence

- **Main path:** a typed name + full address. Coordinates are optional; they
  change nothing visible.
- **Reuse:** `calendar_copy_location` copies the whole object from an event
  Outlook resolved.
- No geocoding in phase 1.

## calendarView paging

- Default page size is **10**. `$top` is honoured (5 → 5 items per page).
- `@odata.nextLink` carries `startDateTime`, `endDateTime`, `$select`, `$top`
  and adds `$skip`. So the client's rule (follow nextLink as-is, don't
  re-send params) is right.
- A full year of this calendar is about 700 occurrences. With `$top=50` that's
  15 pages, so search should use a larger `$top` (100 or more) to stay well
  under `get_all`'s 20-page cap.

## Event ids shared with the Microsoft 365 connector (D1)

An event created through `GraphClient` (with `Prefer: IdType="ImmutableId"`):

- `read_resource` on `calendar:///events/<id>` returned it, with the same
  `id`.
- `outlook_calendar_search` returned all spike events with exactly the ids
  this server got back.
- `outlook_delete_event` with that id deleted it: it moved to Deleted Items
  and was no longer in calendarView.

**D1 holds:** ids are interchangeable, so leaving `delete_event` to the
connector works.

Two details:

- The connector's delete reports success even for an id that isn't in the
  calendar, so its success alone doesn't prove a match. Here calendarView
  confirmed the event was gone.
- After the delete, `GET /me/events/<id>` returned **400
  `RequestBroker--ParseUri`**, not 404. Error mapping should treat that code on
  a known-good id as "not found (deleted)".

### Repeated with `calendar_create_event` (step 9, 2026-12-12)

An event created by the real tool (default category and reminder from
settings, name + address location, `body_lines` body):

- the connector's `read_resource` returned it by the same id, with the body,
  location and category intact; Exchange wraps the body in its own
  `<html>` and adds line breaks after each `<br>`;
- a second identical `calendar_create_event` call returned that event with
  `created: false` instead of creating another;
- `outlook_delete_event` deleted it, after which `calendar_search_events`
  no longer found it and `calendar_get_event` returned the "No event with
  id" message.

## Occurrences, exceptions and series edits (D7 revised, step 10, 2026-12-13)

Checked with `calendar_update_event` on a test series (`[m365-mcp step10]
series`, weekly on Wednesdays from 2027-01-20, 4 occurrences, free, no
reminder, no attendees), each result confirmed with `calendar_search_events`:

- **PATCH on an occurrence id** (moved 27 Jan 09:00 to 28 Jan 10:00 and set
  `showAs: tentative`): only that one became `type: exception` with the new
  values; the other three occurrences and the master were unchanged. **Its
  id did not change** when it became an exception: the PATCH response, the
  read-back and calendarView all gave the id it had as an occurrence.
- **Connector `outlook_delete_event` on another occurrence id** (3 Feb): only
  that occurrence disappeared from calendarView; the master (recurrence still
  `numbered`, 4) and the other occurrences, exception included, remained.
- **PATCH on the series master's time, same date** (09:00 → 08:00): every
  occurrence moved to 08:00, **and the series was reset**: the exception went
  back to an ordinary occurrence on 27 Jan with the series' values (free, not
  tentative), and the deleted 3 Feb occurrence came back. All four
  occurrences kept their earlier ids. Exchange does this to all one-off
  changes when a series' time changes; see the next section for how
  `calendar_update_event` guards against it.
- **Connector `outlook_delete_event` on the master id** removed the whole
  series: nothing titled `[m365-mcp` was left in calendarView for two years
  from today, and `calendar_get_event` on the master id returned "No event
  with id".

### Detecting one-off changes, and which series edits reset them (2026-12-13)

On a second test series (`[m365-mcp step10b] series`, same pattern), with
27 Jan moved to 28 Jan 10:00 + tentative and 3 Feb deleted with the
connector:

- **One GET on the master finds both:**
  `GET /me/events/{master}?$select=…,cancelledOccurrences,originalStart&$expand=exceptionOccurrences`.
  Both are v1.0 per the docs (`cancelledOccurrences` needs `$select`;
  `exceptionOccurrences` is a relationship that needs `$expand`; both only on
  a series master).
  - `cancelledOccurrences` holds one string per deleted occurrence,
    `OID.<master id>.2027-02-03`: the original date, no time. It was `[]`
    before the delete and again after a reset.
  - The expanded exceptions **take the outer `$select`**: a nested
    `exceptionOccurrences($select=…)` came back with `end` and
    `originalStart` null, and with no nested `$select` they had exactly the
    outer fields. So `originalStart` goes in the outer `$select` (the master
    has none of its own).
  - `originalStart` is a DateTimeOffset in the `Prefer: outlook.timezone`
    zone, e.g. `2027-01-27T09:00:00-08:00`; the exception's `start` is its
    new time.
- **Series-wide `showAs`, `location` and `categories` don't reset
  anything** (each PATCHed separately on the master, then read back): the
  exception kept its move and `tentative`, the cancellation stayed, and the
  other occurrences took the new value. The location and categories also
  reached the exception, whose own changes didn't include them. Only a
  time change resets. Subject, body and reminder changes on a master are
  still **UNVERIFIED**.
- A category name that isn't in the master list was stored on the events
  and **not** added to the master list.
- **The guard, live:** a series time change without `reset_exceptions` was
  refused, listing "occurrence of 2027-01-27 09:00 (moved to 2027-01-28
  10:00); deleted occurrence of 2027-02-03", and a read-back showed nothing
  changed. With `reset_exceptions: true` it went through with a warning
  listing the same two, and `cancelledOccurrences` and the exceptions were
  empty afterwards. On the now-clean series, a time change without the flag
  went through with no warning. The series was deleted with the connector,
  and nothing titled `[m365-mcp` remained.

## The organizer as an attendee (2026-12-13)

Events made with the connector's `outlook_create_event` list the organizer
in `attendees` too (checked on a real event: one attendee, whose address
matched `organizer.emailAddress.address` exactly). Updating such an event
sent no update email, so `calendar_update_event` reads `organizer` and warns
about attendee updates only for attendees other than the organizer
(addresses compared case-insensitively).

## Copying a location with PATCH (step 11, 2026-12-13)

`calendar_copy_location` from the real resolved event of 9 Nov 2026 (read
with `$select=subject,location` only; values not recorded here) to test
events titled `[m365-mcp step11] …` on 2027-01-20:

- **PATCH works like the spike's POST.** Sending the source's `location`
  object as-is gave a target `location` identical in all seven fields
  (`displayName`, `locationType`, `uniqueId`, `uniqueIdType`, `locationUri`,
  `address`, `coordinates`), compared as raw Graph JSON.
- **One occurrence as the target** (2nd of a 3-week series): only that
  occurrence took the location and became an exception; the other
  occurrences and the master kept no location.
- **The series master as the target:** the master and every occurrence,
  that exception included, then had the identical location.
- A second copy to the same target found the location already identical and
  wrote nothing. The source's location was unchanged afterwards.
- Both test events were deleted with the connector, and `calendar_get_event`
  returned "No event with id" for each; nothing titled `[m365-mcp` remained.

Follow-up: a claude.ai chat still told the user an attendee "may have been
emailed" after `calendar_copy_location`, reading `attendee_count: 1` from
search/get (the tool itself returned no warning; checked against the same
event). `attendee_count` and `attendees` in every output now leave out the
organizer too, so search and get select `organizer`. Read back live: the
user's two events with only themselves as attendee now show
`attendee_count: 0`.

## Transient failures (2026-12-13)

From `server.log` during a claude.ai chat, `calendar_search_events`
(one calendarView GET each):

- 12:28:12: **503** on all 3 attempts (waits 1 s and 2 s): the retries ran
  out after about 3 s.
- 12:28:16: 503; the retry took ~29 s and got another 503; the third
  attempt hit the client's **30 s read timeout** and, being the last,
  failed. Claude's own retry a moment later worked.

So GET network errors were already retried; the outage outlasted three
attempts. `graph.py` now makes 4 attempts (waits 1, 2, 4 s) and logs each
retry at INFO with no URL. The old retry lines were WARNINGs carrying the
request path (no query string) and, for network errors, the exception text.

## Invitations with `calendar_update_attendees` (step 12, 2026-12-13)

Checked by the user from a claude.ai chat with the tools, inviting only an
address they control, on test events titled `[m365-mcp step12] …` on
2027-01-20 (free, no reminder). Emails counted at the invitee's mailbox and
in the organizer's Sent Items.

- **Invite:** one invitation email. `calendar_get_event` then showed
  `attendee_count: 1` (organizer left out). The invitee accepted.
- **Second add of the same person:** reported as "already invited" under
  `unchanged` with the "no one was emailed" warning, nothing written, no
  email; the response still read `accepted`.
- **Removal:** one cancellation email; `attendee_count` back to 0.
- **A repeated attendees-only PATCH sends no second email.** A script sent
  the same `{"attendees": […]}` body (the invitee added) twice in a row, as
  a retry after a lost response would: both left one attendee entry, and
  exactly one invitation arrived. So the PATCH keeps `graph.py`'s normal
  retries, network errors included.
- **Series master with a moved occurrence** (weekly from 20 Jan, 3
  occurrences, 27 Jan moved to Thu 28 Jan 10:00), run twice with the same
  results:
  - the moved occurrence's own id was refused with the master id, and
    nothing changed;
  - **adding via the master sent 2 invitations**, one for the series and one
    for the exception. The exception got the attendee and stayed on 28 Jan
    10:00 (an attendee change on the master doesn't reset exceptions). The
    invitee's calendar matched: 20 Jan, 28 Jan 10:00 (shown as a changed
    occurrence), 3 Feb, nothing on 27 Jan;
  - **removing via the master sent 2 cancellations**, the series' and one
    for the 28 Jan occurrence. The exception lost the attendee too and
    stayed on 28 Jan;
  - the organizer's Sent Items held 2 invitations and 2 cancellations.

So on a series, each person added or removed gets one email for the series
plus one per exception. The tool's description says so, and on a series with
exceptions its result warns with the count.

All test events were deleted with the connector; a search for `[m365-mcp`
over Jan–Mar 2027 found nothing.

## Live smoke test (step 13, 2026-12-13)

`scripts/smoke.py`, run by the user against the real mailbox with the real
tools (in-process through `mcp.Client`): **20 passed, 0 failed**. The 20
checks: preflight (1), create with defaults, structured location, body and
duplicate refusal (6), all-day → timed (2), `calendar_copy_location` from a
smoke-created source, repeat and source unchanged (3), series creation, one
occurrence moved and the series time-change guard with and without
`reset_exceptions` (6), and cleanup read-back (2). It confirms on live Graph
what step 10 found: an occurrence edit becomes an exception, a series
time change is refused while one exists and resets it when allowed. Every
`[m365-mcp smoke]` event was deleted and read back as gone; none were left
in March 2027. Nobody was invited.

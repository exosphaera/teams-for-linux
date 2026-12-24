# Local calendar API and MCP server (`app/te/`)

The fork's main-process side: the signed-in user's **default calendar**,
offered to a local agent over a unix socket, and a stdio MCP server that
fronts it. It reuses upstream's `GraphApiClient` (`app/graphApi/`), which
takes its token from the running Teams session.

| File | Role |
| --- | --- |
| `app/te/localApi.js` | the socket, the protocol, the five methods |
| `app/te/calendarGuard.js` | the write guard, pure functions |
| `scripts/te-mcp.js` | the stdio MCP server, a thin client of the socket |

The delta in upstream files is one line in `app/index.js`, after the Graph
client is constructed.

## The rule

**No event with an invitee is ever created or modified.** The user is the
one who invites, never the agent. The guard runs in the app, not in the MCP
server, and fails closed: whatever it cannot establish, it refuses.

| Request | Refused when |
| --- | --- |
| `calendar.create`, `calendar.update` | the event or patch has any key outside `subject`, `body`, `start`, `end`, `location`, `isAllDay`, `showAs`, `sensitivity`, `categories`, `isReminderOn`, `reminderMinutesBeforeStart`. So `attendees` (even empty), `isOnlineMeeting`, `onlineMeeting`, `organizer`, `recurrence` and anything unknown are refused, and the message names the key |
| `calendar.update`, `calendar.delete` | the event, read first with `$select=id,attendees,isOrganizer,type,seriesMasterId`, has **any attendee**; or `isOrganizer` is not `true` (a meeting someone else sent); or that read fails for any reason |
| `calendar.get`, `calendar.update`, `calendar.delete` | the id is not an opaque single path segment (`A-Z a-z 0-9 _ - =` only: no `/`, `?`, `#`, `.`, `%`) |
| anything else | there is no method to forward, accept, decline or cancel, nor any call that makes Graph send mail |

Known limit: the pre-read and the write are two requests. An attendee added
in Outlook between the two is not seen.

## What is not exposed

Mail, chat messages, files, people search, shared or other calendars, a
generic Graph request, and the token: none of them has a method, and the
method list is closed (`calendar.list`, `calendar.get`, `calendar.create`,
`calendar.update`, `calendar.delete`). There is no HTTP or TCP listener.

## Enabling

Off by default. The socket opens only when **both** are set, in the app's
profile directory (`~/.config/teams-for-linux/` for the installed package):

1. `config.json` — upstream's own option: `{"graphApi": {"enabled": true}}`
2. `te.json` — the fork's opt-in, beside it: `{"localApi": true}`

Then restart the app. `te.json` is a file rather than an environment
variable because a packaged app started from its desktop launcher does not
see the shell's environment; and it is its own file rather than a new option
in `app/config/options.js` because that file's generated documentation has a
drift guard in CI, and an edit there would conflict at every upstream merge.

The socket is `$XDG_RUNTIME_DIR/teams-for-linux-te.sock`, mode `0600`, in a
directory that is itself private to the user. A stale socket is replaced at
start, and it is removed at quit. If `XDG_RUNTIME_DIR` is unset the API does
not start and says so in one log line; it never falls back to `/tmp`.

## Protocol

Newline-delimited JSON, one object per line, at most 1 MiB a line.

```text
-> {"id": 1, "method": "calendar.list", "params": {"start": "2026-01-12T00:00:00Z", "end": "2026-01-19T00:00:00Z"}}
<- {"id": 1, "result": {"events": [...], "truncated": false}}
<- {"id": 1, "error": {"code": "refused", "message": "Refused: ..."}}
```

| Method | Params | Result |
| --- | --- | --- |
| `calendar.list` | `{start, end}` ISO 8601 | `{events, truncated}`: the calendar view, all pages, a compact field set per event; times in UTC |
| `calendar.get` | `{id}` | the full Graph event |
| `calendar.create` | `{event}` | the created event |
| `calendar.update` | `{id, patch}` | the updated event |
| `calendar.delete` | `{id}` | `{deleted: true}` |

Error codes: `parse_error`, `invalid_request`, `unknown_method`,
`invalid_params`, `refused` (the guard), `graph_error` (Graph's own message),
`internal`.

By hand:

```sh
printf '%s\n' '{"id":1,"method":"calendar.list","params":{"start":"2026-01-12T00:00:00Z","end":"2026-01-13T00:00:00Z"}}' \
  | nc -U -q 2 "$XDG_RUNTIME_DIR/teams-for-linux-te.sock"
```

## MCP server

`scripts/te-mcp.js` is one Node file without dependencies. It holds no token
and enforces nothing: it connects to the socket for each call and returns the
app's answer, a refusal included, as the tool result. Tools: `calendar_list`,
`calendar_get`, `calendar_create`, `calendar_update`, `calendar_delete`.

In Claude Desktop's `claude_desktop_config.json`, with the path of this
checkout:

```json
{
  "mcpServers": {
    "teams-calendar": {
      "command": "node",
      "args": ["/path/to/teams-for-linux/scripts/te-mcp.js"]
    }
  }
}
```

The app must be running and signed in. The server speaks the stateless MCP
revision `2026-07-28` (`server/discover`, per-request `_meta`) and the
`initialize` handshake of the earlier revisions down to `2024-11-05`. If the
host starts it without `XDG_RUNTIME_DIR`, it looks in `/run/user/<uid>`.

## Logging

This module logs the method name and the outcome code, nothing else: never
a subject, a body, an attendee, an id or a time. Upstream's `GraphApiClient`
logs each request's path at **debug** level, and for a single event that
path contains the event id.

## Tests

`tests/unit/teCalendarGuard.test.js`, `teLocalApi.test.js` (a fake client,
a real socket in a temporary directory, no Electron) and `teMcp.test.js`
(the real script over stdio against a fake socket server).

Not covered by any test: a signed-in run. That the session's token carries
`Calendars.ReadWrite`, and that Graph answers these requests as expected,
is verified by hand on a machine with the app signed in.

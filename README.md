# alarm-gas

The back side of the Alarm app. It keeps alarms in a Google Sheets
sheet and fires them from a clock trigger.

## How it works

- One sheet is the alarm list. There is no header row.
  - Column A: the date and time to fire.
  - Columns B to K: up to 10 commands to run at that time.
  - A command is a path on the home command API (for example
    `/hue/lights/off`) or a full URL.
- `myFunction` runs every minute from a time-driven trigger.
  - If the time is within 1 minute of now, it sends the commands
    one by one, then deletes the row.
  - If the time has already passed, it deletes the row without
    sending anything. The sheet cleans itself up.

## Web API (doGet)

Call the web app URL with these parameters.

| Name | Meaning |
| --- | --- |
| `time` | `HH:MM` or `HH:MM:SS` means today. `YYYYMMDD-HH:MM` means that date and time. |
| `cmd` | One command. Repeat this parameter for more commands (max 10). |
| `text` | Old style speech text. If `cmd` is empty and `text` is set, one default speech command is saved instead. |
| `callback` | Old style JSONP callback name. |

Rules:

- If a row with the same date and time exists, the new request
  overwrites that row.
- A past date or time is an error.
- More than 10 commands is an error.
- The answer is JSON: `{"ok":true,...}` or
  `{"ok":false,"error":"..."}`. Apps Script web apps cannot set an
  HTTP status code, so errors are only in the JSON body.

Example:

```
.../exec?time=20270109-07:30&cmd=/hue/lights/on&cmd=/switchbot-command/-d/XXX/-c/turnOn
```

## Setup

1. Open the Apps Script project bound to the "Alarm" sheet.
2. In the project settings, set these script properties. Their
   values are private, so they are not in this repository.
   - `API_BASE_URL`: base URL of the home command API.
   - `DEFAULT_SPEECH_PATH`: path prefix of the speech command used
     for old style text alarms, ending with `/-s/`.
   - `SYNC_TOKEN` (optional): a long-lived token for a trusted
     machine client (the time-table sync) to manage recurring rules
     via the `list_rules` / `set_rule` / `delete_rule` actions. Send
     it as `sync_token` in the JSON body. It cannot touch one-shot
     alarms or share sessions and does not expire; set the same value
     in the client script's properties.
   - `URLFETCH_STATS_TOKEN` (optional): a dedicated stats-only
     token for reading the UrlFetch consumption counts via
     `GET ?action=urlfetch_stats&token=<URLFETCH_STATS_TOKEN>`
     (or the same action/token in the doPost JSON body), without
     a live owner session. It opens nothing else and fails
     closed while unset; owner authentication over doPost keeps
     working.
   - Presence integration (optional, pushed from presence-gas): set
     `PRESENCE_PUSH_TOKEN` (the shared secret presence-gas sends as
     `push_token` to the `presence_event` action after every
     recorded write) to enable the automations for `PRESENCE_PERSON`
     (default `freddiefujiwara`). The check works on the pushed
     state; `PRESENCE_GAS_URL` (the presence-gas `/exec` URL) and
     `PRESENCE_API_TOKEN` (its API token) are still used for a
     reconciliation read at most once an hour, so a lost push heals
     by itself. A few minutes
     after the person arrives home following an absence of at least
     30 minutes, the tatami speaker says "社用携帯を所定の位置に
     置いてください" once (speech prefix: `PRESENCE_SPEECH_PATH`,
     falling back to `DEFAULT_SPEECH_PATH`). Five minutes after the
     person leaves home, the commands in
     `PRESENCE_TATAMI_OFF_COMMANDS` (a JSON array, or one command
     per line — copy the three off commands of the existing 04:50
     rule) run once. On arrival, the room temperature from
     `PRESENCE_TEMP_URL` (the air-condition status endpoint the
     home page reads) also decides the tatami air conditioner,
     using the thresholds written in the sheet and carried in the
     same feed: at or below `hot_buttom` the
     `PRESENCE_TATAMI_AC_HEAT_COMMAND` runs, at or above
     `cool_up` the `PRESENCE_TATAMI_AC_COOL_COMMAND` runs, and
     in between nothing runs. A temperature reading older than
     30 minutes, or a feed without usable setting values, counts
     as unknown and nothing runs. When the properties are
     unset or presence-gas cannot be read, nothing fires and the
     alarms work as before. The check runs inside `myFunction`
     (every minute) and can also be bound to its own trigger as
     `checkPresence`.
   - Homecoming announcement (optional, reads presence-gas and
     calendar-gas): set `CALENDAR_GAS_URL` (the calendar-gas
     `/exec` URL) and `CALENDAR_API_TOKEN` to let the presence
     check also judge whether the person is heading home from
     work. A work leave at/after 16:30 JST on a day with a work
     arrival becomes a candidate; 60 minutes later, if the person
     is still away, the calendar digest decides the announcement
     time (daytime commitments hold it until they end, an evening
     plan shifts it to the plan's end + 30 minutes, and a time
     at/after 22:30 JST cancels it). The living-room speaker then
     says "パパがもうすぐ帰ってきます" once per day, through the
     command prefix in `HOMECOMING_SPEECH_PATH`. With
     `HOMECOMING_DRY_RUN` (`1` or `true`) the judgement runs in
     full and records each step in the presence state's history,
     but nothing is ever spoken — the observation mode. When the
     calendar cannot be read, nothing is announced.
   - Staging only (optional): `SPREADSHEET_ID` opens that
     spreadsheet instead of the container one, `SHEET_PREFIX`
     (e.g. `stg`) moves this copy's data into prefixed sheets of
     the same spreadsheet (`stg`, `stg_rules`, `stg_share_sessions`),
     and `DRY_RUN` (`1` or `true`) logs command URLs instead of
     calling them. Leave all three unset in production.
3. Set `.clasp.json` to that project's script ID.
4. Run `npm install`, `npm run build`, and `npm run deploy`
   (clasp push) to send `dist/` to the project.
5. Deploy as a web app (execute as you, access: anyone, anonymous).
6. Add a time-driven trigger: `myFunction`, every minute.

GitHub Actions (Node CI) can build and deploy on push when the
repository secrets `CLASPRC_JSON` and `DEPLOYMENT_ID` are set.

## Test

```
npm test
```

Unit tests mock the Apps Script services (SpreadsheetApp,
UrlFetchApp, ContentService, LockService) and check the time
parsing, the API rules (past time, overwrite, the 10 command
limit, the legacy text fallback, JSONP), and the trigger logic
(fire, clean up, keep, legacy rows, delete order).

## Admin API for the alarm frontend

`doPost` accepts a JSON body with a Google ID token (`idToken`).
The ID token is verified locally as an RS256 JWT against Google's published signing keys: the `GOOGLE_JWKS_JSON` script property first, then an embedded public-key snapshot. UrlFetch is spent only when a token arrives with an unknown `kid` (key rotation), to fetch `https://www.googleapis.com/oauth2/v3/certs` once and cache it in `GOOGLE_JWKS_JSON`; if that fetch fails, verification fails closed. There is no tokeninfo call, so sign-in keeps working while the UrlFetch quota is exhausted. Its email must be listed in the
`AVAILABLE_GMAILS` script property (`GOOGLE_OAUTH_CLIENT_ID` is the
expected audience). Actions: `list`, `set`, `delete`. The anonymous
`doGet` above stays as it is for the existing home page.

Recurring rules (`list_rules` / `set_rule` / `delete_rule`) accept an
optional `exceptions` list of dates (`YYYY-MM-DD` or `YYYYMMDD`): a
rule does not fire on those dates. The `set_rule_exceptions` action
(`{ id, exceptions }`) replaces one rule's exception dates in place
without recreating the rule. Exception dates are stored in the rules
sheet's `exceptions` column (comma-separated `YYYYMMDD`); sheets laid
out before that column existed are migrated in place on first use.
The cell is always written with a plain-text number format: as a
number, Sheets would interpret `20261127,20261128` as a
thousands-separated value and the dates would be lost on read-back.
The every-minute trigger prunes exception dates that have passed
(today and future dates stay), so the cell does not grow forever.
The `update_rule` action (`{ id, ... }`) rewrites one rule in place:
any of `time`, `weekdays` / `exclude_weekdays`, `until`, `exceptions`
and `commands` / `text` may be given, omitted fields keep their
values, and `last_fired` is reset only when the time of day changes.

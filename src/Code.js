// alarm-gas
//
// A small alarm scheduler backed by a Google Sheets sheet.
// A time-driven trigger runs myFunction() every minute. When a row's
// datetime is close to now, the row's commands are sent to the home
// command API one by one, and the row is removed. Rows whose
// datetime has already passed are removed without firing,
// so the sheet cleans itself up.
//
// The API base URL and the default speech command prefix live in
// script properties, not in this public source code:
//   API_BASE_URL        Base URL of the home command API.
//   DEFAULT_SPEECH_PATH Path prefix of the speech command used for
//                       legacy text alarms, ending with "/-s/".
//
// Optional properties separate a staging copy of this script from
// production. All are unset in production, where nothing changes:
//   SPREADSHEET_ID Opens that spreadsheet instead of the container
//                  spreadsheet, so a standalone staging copy keeps
//                  all of its data (one-shots on the active sheet,
//                  plus the rules / share sheets) in its own file.
//   SHEET_PREFIX   This environment's sheet prefix. With "stg", the
//                  one-shot alarms live in a sheet named "stg" and
//                  the rules / share sheets are "stg_rules" /
//                  "stg_share_sessions" in the opened spreadsheet.
//                  Without it, one-shots use the active sheet and
//                  the sheets are "rules" / "share_sessions".
//   DRY_RUN        "1" or "true": log command URLs instead of
//                  calling them, so no real device is touched.
//
// Presence integration (reads presence-gas; all optional, and when
// unset or unreachable nothing below changes the existing behaviour):
//   PRESENCE_GAS_URL    The presence-gas web app URL (its /exec).
//   PRESENCE_API_TOKEN  The presence-gas API token.
//   PRESENCE_PUSH_TOKEN Shared secret for the presence_event push
//                       action: presence-gas sends it as push_token
//                       after every recorded write, and only pushes
//                       carrying it are adopted. PRESENCE_GAS_URL /
//                       PRESENCE_API_TOKEN are still used for the
//                       hourly reconciliation read.
//   PRESENCE_PERSON     Who to watch (default "freddiefujiwara").
//   PRESENCE_SPEECH_PATH Speech command prefix for the tatami-room
//                       speaker, ending with "/-s/". Falls back to
//                       DEFAULT_SPEECH_PATH when unset.
//   PRESENCE_TATAMI_OFF_COMMANDS The "tatami power off" commands run
//                       after a home leave: a JSON array of command
//                       strings, or one command per line. Copy the
//                       three off commands of the existing 04:50 rule
//                       (tatami light off, tatami air conditioner off,
//                       circulator off). Device identifiers live only
//                       in this property, never in this source code.
//   PRESENCE_TEMP_URL   URL of the room-temperature feed used for
//                       the arrival air-conditioner decision: the
//                       air-condition status endpoint (the JSONP
//                       export the home page reads, with a callback
//                       parameter). Its latest conditions entry
//                       supplies the temperature and its timestamp,
//                       and its setting values supply the thresholds
//                       (heat at or below "hot_buttom", cool at or
//                       above "cool_up" — the thresholds written in
//                       the sheet, as the owner directed).
//   PRESENCE_TATAMI_AC_HEAT_COMMAND / PRESENCE_TATAMI_AC_COOL_COMMAND
//                       The single home-API commands that start the
//                       tatami air conditioner on heating / cooling
//                       (the switchbot-custom "Hot" / "Cool" commands
//                       the alarm page already sends). Device
//                       identifiers live only in these properties.
//
// Homecoming announcement (reads presence-gas and calendar-gas; all
// optional, and when unset or unreachable nothing is announced):
//   CALENDAR_GAS_URL    The calendar-gas web app URL (its /exec).
//   CALENDAR_API_TOKEN  The calendar-gas API token.
//   HOMECOMING_SPEECH_PATH Speech command prefix for the living-room
//                       (Nest) speaker, ending with "/-s/". Used only
//                       when the announcement actually fires.
//   HOMECOMING_DRY_RUN  "1" or "true": run the whole judgement and
//                       record what would have been announced in the
//                       PRESENCE_STATE history, but never speak. The
//                       observation phase runs with this set.
//
// Sheet layout (the sheet is machine-managed; there is no header row):
//   Column A:     datetime to fire (a Date value)
//   Columns B..K: up to 10 commands. A command is a path on the home
//                 command API (for example "/hue/lights/off")
//                 or a full URL.
//
// Web API (doGet): disabled. The legacy anonymous registration API
// was removed because it executed free-form home commands with no
// authentication; see the doGet stub below.
//
// Web API (doPost, JSON body, used by the alarm frontend):
//   Actions require a Google ID token in "idToken"; the token
//   is verified locally as an RS256 JWT against Google's published
//   keys (GOOGLE_JWKS_JSON script property, then an embedded
//   snapshot; UrlFetch is spent only on an unknown kid, to fetch
//   and cache the rotated JWKS) and its email must be in the
//   AVAILABLE_GMAILS script property (the same scheme as the other
//   private sites). The OAuth client ID used for verification is
//   GOOGLE_OAUTH_CLIENT_ID.
//   { action: "list" }   -> the registered alarms.
//   { action: "set", time, commands } or { ..., text }
//                        -> register (or overwrite) an alarm.
//   { action: "delete", time } -> remove the alarm for that minute.
//   { action: "list_rules" }   -> the recurring rules.
//   { action: "set_rule", time, weekdays | exclude_weekdays,
//     until?, exceptions?, commands | text }
//                        -> add a recurring rule (at most MAX_RULES).
//   { action: "set_rule_exceptions", id, exceptions }
//                        -> replace one rule's exception dates in place.
//   { action: "update_rule", id, time?, weekdays? | exclude_weekdays?,
//     until?, exceptions?, commands? | text? }
//                        -> rewrite one rule in place; omitted fields
//                           keep their values, and last_fired is reset
//                           only when the time of day changes.
//   { action: "delete_rule", id } -> remove one recurring rule.
//   { action: "issue_share" }  -> issue a temporary access link.
//   { action: "revoke_share" } -> revoke the active access links.
//   As an alternative to "idToken", the list/set/delete actions also
//   accept a "share_token" from an issued access link. A share token
//   has the same rights as the owner (it can register and delete
//   alarms); share-authenticated responses carry "_share.expires_at".
//
// Recurring rules live in a separate sheet named "rules" (created on
// demand, with a header row): id, time of day ("HH:MM"), weekdays
// (comma-separated active days, 0 = Sunday; empty means every day),
// until ("YYYYMMDD", empty means no end), last_fired ("YYYYMMDDHHMM"),
// exceptions (comma-separated "YYYYMMDD" dates on which the rule
// does not fire, empty means none), then up to 10 commands. The
// every-minute trigger fires a rule when today is an active day and
// not an exception date within the fire window, marks last_fired so
// it cannot fire twice, and deletes rules whose until date has passed.
//
// A request for a datetime that already exists overwrites that row.
// A request for a past datetime is rejected with an error.
// Note: Apps Script web apps cannot set an HTTP status code, so
// errors are reported in the JSON body: { "ok": false, "error": "..." }.

const MAX_COMMANDS = 10;
const FIRE_WINDOW_MS = 60 * 1000;

// --- UrlFetch consumption meter ---
// Counts UrlFetchApp.fetch / fetchAll calls per Pacific Time day
// (the Apps Script UrlFetch quota resets at midnight Pacific) in
// Script Properties under urlfetch_count_YYYY-MM-DD, keeping the
// most recent 14 days. Counts are batched in memory and flushed
// to Script Properties only occasionally (see flushUrlFetchCount_),
// so metering does not add a property write to every fetch.
// Metering never breaks the caller: every failure is swallowed,
// and metering itself uses no UrlFetch. It is best-effort and may
// undercount: an execution that fetches fewer than
// URLFETCH_FLUSH_MIN_PENDING_ times drops its pending counts at
// exit instead of paying a Script Properties get+set per
// execution (20,000 single-fetch executions would otherwise add
// roughly 40,000 property operations for metering alone), and a
// flush that cannot take the script lock drops its counts too.
// Read the counts back with action=urlfetch_stats (owner
// authentication, or the dedicated URLFETCH_STATS_TOKEN below).
const URLFETCH_COUNT_PREFIX_ = 'urlfetch_count_';
const URLFETCH_COUNT_KEEP_DAYS_ = 14;
const URLFETCH_FLUSH_THRESHOLD_ = 50;
// Entry-point exit and the 10-second interval flush write only
// when at least this many counts are pending (see the best-effort
// note above). The 50-pending flush and the flush before a stats
// read (low frequency) always write, whatever the pending count.
// Flush minimum is 1 (2026-12-28): with a minimum of 20, small
// executions dropped their counts, so recorded totals could not
// explain account-wide UrlFetch quota exhaustion (ai-gas #64).
const URLFETCH_FLUSH_MIN_PENDING_ = 1;
const URLFETCH_FLUSH_INTERVAL_MS_ = 10000;
let urlFetchCleanupDate_ = '';
// Counts accumulate in memory first; Script Properties are written
// only on flush (see flushUrlFetchCount_), so a burst of fetches in
// one execution costs one get+set per day instead of one per fetch.
let urlFetchPending_ = {};
let urlFetchPendingTotal_ = 0;
let urlFetchPendingSince_ = 0;

function urlFetchPacificDate_(now) {
  const date = now || new Date();
  try {
    const formatted = Utilities.formatDate(date, 'America/Los_Angeles', 'yyyy-MM-dd');
    if (/^\d{4}-\d{2}-\d{2}$/.test(formatted)) return formatted;
  } catch (err) { /* fall through to Intl */ }
  try {
    const formatted = new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit',
    }).format(date);
    if (/^\d{4}-\d{2}-\d{2}$/.test(formatted)) return formatted;
  } catch (err) { /* fall through to UTC */ }
  return date.toISOString().slice(0, 10);
}

// Writes the in-memory pending counts to Script Properties: one
// get+set per pending day (normally a single day), plus the 14-day
// cleanup at most once per execution. Called when the pending
// total reaches URLFETCH_FLUSH_THRESHOLD_, when a fetch arrives at
// least URLFETCH_FLUSH_INTERVAL_MS_ after the first pending count
// (with minPending = URLFETCH_FLUSH_MIN_PENDING_, so a handful of
// counts is kept in memory instead of written), before
// urlFetchStats_ reads (no minPending: a stats read is low
// frequency, so it always flushes), and from
// flushUrlFetchCountOnExit_ at the exit of the main entry points.
// The get+set runs under LockService.getScriptLock() so concurrent
// executions cannot read the same current value and overwrite each
// other's addition. tryLock waits only briefly: metering must not
// stall the caller, so a flush that cannot take the lock drops
// its pending counts rather than retrying or writing unlocked.
// Where LockService is unavailable (unit tests), the write goes
// ahead unlocked instead of breaking.
function flushUrlFetchCount_(minPending) {
  try {
    if (!urlFetchPendingTotal_) return;
    if (minPending && urlFetchPendingTotal_ < minPending) return;
    const pending = urlFetchPending_;
    urlFetchPending_ = {};
    urlFetchPendingTotal_ = 0;
    urlFetchPendingSince_ = 0;
    let lock = null;
    let lockAcquired = false;
    if (typeof LockService !== 'undefined' && LockService
        && typeof LockService.getScriptLock === 'function') {
      try {
        lock = LockService.getScriptLock();
      } catch (err) {
        // Lock service present but failing: drop the counts
        // instead of writing unlocked and risking an overwrite.
        return;
      }
    }
    if (lock && typeof lock.tryLock === 'function') {
      let alreadyHeld = false;
      try {
        alreadyHeld = typeof lock.hasLock === 'function' && lock.hasLock();
      } catch (err) { alreadyHeld = false; }
      if (!alreadyHeld) {
        let acquired = false;
        try { acquired = lock.tryLock(500); } catch (err) { acquired = false; }
        if (!acquired) return; // drop pending; never stall the caller
        lockAcquired = true;
      }
      // alreadyHeld: the caller already holds the script lock, so
      // this execution is exclusive already. Do not release a lock
      // this flush did not take (tryLock is a no-op then, and
      // releaseLock would drop the caller's lock early).
    }
    try {
      const props = PropertiesService.getScriptProperties();
      const dates = Object.keys(pending).sort();
      dates.forEach((date) => {
        const key = URLFETCH_COUNT_PREFIX_ + date;
        const current = parseInt(props.getProperty(key), 10);
        props.setProperty(key, String((Number.isFinite(current) ? current : 0) + pending[date]));
      });
      const today = dates[dates.length - 1];
      if (urlFetchCleanupDate_ !== today) {
        urlFetchCleanupDate_ = today;
        const cutoff = new Date(today + 'T00:00:00Z');
        cutoff.setUTCDate(cutoff.getUTCDate() - (URLFETCH_COUNT_KEEP_DAYS_ - 1));
        const cutoffKey = URLFETCH_COUNT_PREFIX_ + cutoff.toISOString().slice(0, 10);
        const all = props.getProperties ? props.getProperties() : {};
        Object.keys(all || {}).forEach((k) => {
          if (/^urlfetch_count_\d{4}-\d{2}-\d{2}$/.test(k) && k < cutoffKey) {
            try { props.deleteProperty(k); } catch (err) { /* ignore */ }
          }
        });
      }
    } finally {
      if (lockAcquired) {
        try { lock.releaseLock(); } catch (err) { /* ignore */ }
      }
    }
  } catch (err) { /* metering must never break the caller */ }
}

// Entry-point exit flush: write only when at least
// URLFETCH_FLUSH_MIN_PENDING_ counts are pending; below that, drop
// them. Best-effort undercount, on purpose: most executions fetch
// once or twice, and a Properties get+set for each of those would
// cost about two property operations per fetch metered.
function flushUrlFetchCountOnExit_() {
  try {
    if (urlFetchPendingTotal_ >= URLFETCH_FLUSH_MIN_PENDING_) {
      flushUrlFetchCount_();
      return;
    }
    urlFetchPending_ = {};
    urlFetchPendingTotal_ = 0;
    urlFetchPendingSince_ = 0;
  } catch (err) { /* metering must never break the caller */ }
}

function recordUrlFetch_(count) {
  try {
    const n = Number(count);
    if (!Number.isFinite(n) || n <= 0) return;
    const now = Date.now();
    if (urlFetchPendingTotal_ > 0 && urlFetchPendingSince_
        && now - urlFetchPendingSince_ >= URLFETCH_FLUSH_INTERVAL_MS_) {
      // Interval flush, but only once enough counts are pending;
      // below that they stay in memory and keep accumulating.
      flushUrlFetchCount_(URLFETCH_FLUSH_MIN_PENDING_);
    }
    const today = urlFetchPacificDate_();
    if (!urlFetchPendingTotal_) urlFetchPendingSince_ = now;
    urlFetchPending_[today] = (urlFetchPending_[today] || 0) + n;
    urlFetchPendingTotal_ += n;
    if (urlFetchPendingTotal_ >= URLFETCH_FLUSH_THRESHOLD_) {
      flushUrlFetchCount_();
    }
  } catch (err) { /* metering must never break the caller */ }
}

function meteredFetch_(url, params) {
  recordUrlFetch_(1);
  return params === undefined ? UrlFetchApp.fetch(url) : UrlFetchApp.fetch(url, params);
}

function meteredFetchAll_(requests) {
  recordUrlFetch_(Array.isArray(requests) ? requests.length : 0);
  return UrlFetchApp.fetchAll(requests);
}

function urlFetchStats_() {
  flushUrlFetchCount_();
  const counts = {};
  try {
    const props = PropertiesService.getScriptProperties();
    const all = props.getProperties ? props.getProperties() : {};
    Object.keys(all || {}).sort().forEach((k) => {
      const match = /^urlfetch_count_(\d{4}-\d{2}-\d{2})$/.exec(k);
      if (!match) return;
      const value = parseInt(all[k], 10);
      counts[match[1]] = Number.isFinite(value) ? value : 0;
    });
  } catch (err) { /* return whatever was collected */ }
  return { ok: true, counts };
}


const getProperty_ = (name) => {
  const value = PropertiesService.getScriptProperties().getProperty(name);
  if (!value) {
    throw new Error(`script property ${name} is not set`);
  }
  return value;
};

const apiBaseUrl_ = () => getProperty_('API_BASE_URL');
const apiToken_ = () => getProperty_('HOME_API_TOKEN');
const defaultSpeechPath_ = () => getProperty_('DEFAULT_SPEECH_PATH');

// --- Environment separation (see the header comment) ---

const optionalProperty_ = (name) => {
  const value = PropertiesService.getScriptProperties().getProperty(name);
  return value ? String(value).trim() : '';
};

export const spreadsheet_ = () => {
  const id = optionalProperty_('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
};

export const sheetPrefix_ = () => optionalProperty_('SHEET_PREFIX');

export const isDryRun_ = () => {
  const value = optionalProperty_('DRY_RUN').toLowerCase();
  return value === '1' || value === 'true';
};

// The one-shot alarms sheet: the active sheet of the opened
// spreadsheet (the container spreadsheet in production, the
// SPREADSHEET_ID file in a standalone copy). A prefixed environment
// instead uses its own named sheet, created on first use.
export const getAlarmSheet_ = () => {
  const prefix = sheetPrefix_();
  if (!prefix) {
    return spreadsheet_().getActiveSheet();
  }
  const spreadsheet = spreadsheet_();
  let sheet = spreadsheet.getSheetByName(prefix);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(prefix);
  }
  return sheet;
};

export const rulesSheetName_ = () => {
  const prefix = sheetPrefix_();
  return prefix ? `${prefix}_rules` : RULES_SHEET_NAME;
};

export const shareSheetName_ = () => {
  const prefix = sheetPrefix_();
  return prefix ? `${prefix}_share_sessions` : SHARE_SHEET_NAME;
};

export const ownerSheetName_ = () => {
  const prefix = sheetPrefix_();
  return prefix ? `${prefix}_owner_sessions` : OWNER_SHEET_NAME;
};

const pad2_ = (n) => String(n).padStart(2, '0');

// A value from outside (a request body field, a sheet cell) as text:
// strings pass through, numbers and booleans stringify as String()
// always did, and anything else (arrays, plain objects, values whose
// toString is not callable) reads as empty instead of throwing or
// leaking "[object Object]".
const cellText_ = (value) => {
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  return '';
};

// "HH:MM", "HH:MM:SS" -> today at that time.
// "YYYYMMDD-HH:MM" (seconds optional) -> that date and time.
// Anything else -> null.
export const parseTarget_ = (value, now) => {
  if (typeof value !== 'string') return null;
  const v = value.trim();
  let m = v.match(/^(\d{4})(\d{2})(\d{2})-(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (m) {
    const year = +m[1];
    const month = +m[2];
    const day = +m[3];
    const hour = +m[4];
    const minute = +m[5];
    const second = +(m[6] || 0);
    if (month < 1 || month > 12 || day < 1 || day > 31) return null;
    if (hour > 23 || minute > 59 || second > 59) return null;
    const d = new Date(year, month - 1, day, hour, minute, second);
    if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) {
      return null;
    }
    return d;
  }
  m = v.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (m) {
    const hour = +m[1];
    const minute = +m[2];
    const second = +(m[3] || 0);
    if (hour > 23 || minute > 59 || second > 59) return null;
    return new Date(now.getFullYear(), now.getMonth(), now.getDate(), hour, minute, second);
  }
  return null;
};

export const formatTarget_ = (d) =>
  `${d.getFullYear()}${pad2_(d.getMonth() + 1)}${pad2_(d.getDate())}-${pad2_(d.getHours())}:${pad2_(d.getMinutes())}`;

// Same wall-clock minute (seconds are ignored for identity).
export const sameMinute_ = (a, b) =>
  a.getFullYear() === b.getFullYear() &&
  a.getMonth() === b.getMonth() &&
  a.getDate() === b.getDate() &&
  a.getHours() === b.getHours() &&
  a.getMinutes() === b.getMinutes();

// What a text-less alarm says after the time: a nudge to get moving.
export const EMPTY_TEXT_SUFFIX_ = '時間ですよ。時間ですよ。そろそろ時間ですよ。';

// The speech text the old version built: "7時30分です。<text>".
// With no text, the suffix above follows the time instead.
export const buildSpeechText_ = (target, text) =>
  `${target.getHours() % 12 || 12}時${target.getMinutes() ? target.getMinutes() + '分' : 'ちょうど'}です。${text ? text : EMPTY_TEXT_SUFFIX_}`;

// encodeURIComponent throws on a lone surrogate, and a JSON string
// escape can carry one into a request text; speak a replacement
// character instead (well-formed pairs pass through untouched).
const speakableText_ = (text) =>
  text.replace(
    /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g,
    '\uFFFD'
  );

// A speech command (path on the home command API) for legacy text.
export const defaultSpeechCommand_ = (target, text) =>
  defaultSpeechPath_() + encodeURIComponent(speakableText_(buildSpeechText_(target, text)));

const respond_ = (e, payload) => {
  const output = ContentService.createTextOutput();
  const callback = e && e.parameter ? e.parameter.callback : undefined;
  if (typeof callback !== 'undefined') {
    // Legacy JSONP shape, kept for the old frontend: cb&&cb({...});
    output.setMimeType(ContentService.MimeType.JAVASCRIPT);
    output.setContent(callback + '&&' + callback + '(' + JSON.stringify(payload) + ');');
  } else {
    output.setMimeType(ContentService.MimeType.JSON);
    output.setContent(JSON.stringify(payload));
  }
  return output;
};

// The legacy anonymous doGet registration was removed: it let anyone
// who knew the /exec URL register arbitrary home-API commands (device
// control, speaker text, arbitrary URL fetches) with no credential at
// all. Registration is only available through the authenticated
// doPost API below. doGet stays as a stub so old callers get a clear
// error instead of a silent success. The one exception is the
// read-only UrlFetch counts: action=urlfetch_stats with the
// dedicated URLFETCH_STATS_TOKEN (see validateUrlFetchStatsToken_)
// answers here, like the other GAS projects, so a collector needs
// no live owner session. The token opens nothing else.
export const doGet = (e) => {
  try { return doGet_(e); } finally { flushUrlFetchCountOnExit_(); }
};
const doGet_ = (e) => {
  const params = (e && e.parameter) || {};
  if (params.action === 'urlfetch_stats' && validateUrlFetchStatsToken_(params.token)) {
    return jsonOut_(urlFetchStats_());
  }
  return respond_(e, {
    ok: false,
    error: 'doGet registration is disabled; use the authenticated API',
  });
};

// Write one alarm row, overwriting the row for the same minute when
// one already exists.
export const upsertAlarm_ = (target, commands) => {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getAlarmSheet_();
    const values = sheet.getDataRange().getValues();
    const now = new Date();
    let rowIndex = -1;
    values.forEach((row, i) => {
      const d = normalizeCellDate_(row[0], now);
      if (d && sameMinute_(d, target)) rowIndex = i;
    });
    const rowValues = [target].concat(commands);
    if (rowIndex >= 0) {
      sheet.getRange(rowIndex + 1, 1, 1, MAX_COMMANDS + 1).clearContent();
      sheet.getRange(rowIndex + 1, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }
  } finally {
    lock.releaseLock();
  }
};

// The registered alarms as [{ target, commands }], oldest first.
// Rows whose first cell is not a readable date are skipped.
export const readAlarms_ = () => {
  const sheet = getAlarmSheet_();
  const values = sheet.getDataRange().getValues();
  const now = new Date();
  const alarms = [];
  values.forEach((row) => {
    const target = normalizeCellDate_(row[0], now);
    if (!target) return;
    const commands = row
      .slice(1)
      .map((c) => String(c == null ? '' : c).trim())
      .filter((c) => c.length > 0);
    alarms.push({ target, commands });
  });
  alarms.sort((a, b) => a.target.getTime() - b.target.getTime());
  return alarms;
};

// Remove the alarm row for the target minute. Returns true when a
// row was removed.
export const deleteAlarm_ = (target) => {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getAlarmSheet_();
    const values = sheet.getDataRange().getValues();
    const now = new Date();
    for (let i = 0; i < values.length; i++) {
      const d = normalizeCellDate_(values[i][0], now);
      if (d && sameMinute_(d, target)) {
        sheet.deleteRow(i + 1);
        return true;
      }
    }
    return false;
  } finally {
    lock.releaseLock();
  }
};

// --- Authentication for doPost (same scheme as the other private
// sites: verify the Google ID token, then check the allowlist) ---

const allowedEmails_ = () =>
  (getProperty_('AVAILABLE_GMAILS') || '')
    .split(',')
    .map((v) => v.trim().toLowerCase())
    .filter((v) => v.length > 0);


// --- Google ID token (JWT) local verification ---
// Google recommends verifying ID tokens locally with its published
// keys instead of calling tokeninfo on every sign-in (tokeninfo is
// a debugging aid). Doing so also keeps sign-in working while the
// account-wide UrlFetch quota is exhausted: the keys come from the
// GOOGLE_JWKS_JSON script property (about 1 KB), then from the
// embedded snapshot below, and UrlFetch is spent only when a token
// arrives with an unknown kid (key rotation), in which case the
// fresh JWKS is fetched once and saved back to the property. If
// that fetch fails, verification fails closed; there is no
// tokeninfo fallback.
const GOOGLE_JWKS_URL_ = 'https://www.googleapis.com/oauth2/v3/certs';
const GOOGLE_ISSUERS_ = ['accounts.google.com', 'https://accounts.google.com'];
// Public keys only (fetched 2026-12-28 JST), so a fresh deploy can
// verify sign-ins before GOOGLE_JWKS_JSON is seeded and even while
// UrlFetch is exhausted. Rotation is handled by the fetch above.
const EMBEDDED_GOOGLE_JWKS_ = {
  keys: [
    {
      kid: '943a3a5d7d919625a454e489b75c29adab57acba',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: 'pIpnzA2ezyEERJSxiqpLBmMeIqATH-V6iuBtKIibXEyYovujrx8niqTeO6RIyXT6uDUUv0V2kJ8V_iWYFxzXY1BqK9IfcAmjg0XUDoyTVkoyLsF0gj299LH-zw5vCvy8jmamFIZKAbKcQ5hpHvSittM1vl-6vVL-i2GxyGbMA9aY6Hq15NylS1t7ELTYfQimlnvxcb7_DM0cuS5U1SfbCZMCpKhh0nrSlYds240oxpCJOV2rBahs_Ea5c7tezS1nwVC9W_E-bR9TF6BHkC_fv-E8DcWfkI_6geaJzBhINNxBfjx-w1-WUp2Jz3YYFWEfeQjxMqu-Fg6cGxwk7V16uQ',
    },
    {
      kid: '9e7b714e8bfb4ef03bac2570eb322bfb7d686ee9',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: '7O_xgke58DhpSDJRmIMm-u4fcgxyybcqhkKLHesjVvRuhcxYWFUDkb4elTCgEZGH35JXHK0BDZzA1IDuNdum6wnHFC9emCtE0j781ZPVdpK40qBB_tCk05iJrBaeL92Ep4AznwgCUI0ETQkZHnRcHDn2u-XDlABu1a9nfi3ZNL-JYZEBioielRWvIST64Q7EADp8VglvLQTTNcIYXYSoySBlI4YLipMwJYlw49Skac2IunodvJB6z8Z8VcZKvM87uC00CZMfi6ZuIN7Qjval66BIgamM4sJ6W6aUHDFfCiDOuEQtsXo5ItWg70fItLeTpss1_pJdxkM0nzfx6ccmQQ',
    },
  ],
};

function base64UrlDecode_(text) {
  if (typeof text !== 'string' || !/^[A-Za-z0-9_-]*$/.test(text)) return null;
  if (text.length % 4 === 1) return null;
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
  const bytes = [];
  let buffer = 0;
  let bits = 0;
  for (let i = 0; i < text.length; i++) {
    buffer = (buffer << 6) | alphabet.indexOf(text[i]);
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      bytes.push((buffer >> bits) & 0xff);
    }
  }
  return bytes;
}

function decodeJwtJson_(part) {
  const bytes = base64UrlDecode_(part);
  if (!bytes) return null;
  try {
    const escaped = bytes
      .map((byte) => '%' + ('0' + byte.toString(16)).slice(-2))
      .join('');
    const parsed = JSON.parse(decodeURIComponent(escaped));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch (err) {
    return null;
  }
}

function parseJwks_(raw) {
  let parsed = raw;
  if (typeof raw === 'string') {
    try {
      parsed = JSON.parse(raw);
    } catch (err) {
      return [];
    }
  }
  const keys = parsed && Array.isArray(parsed.keys) ? parsed.keys : [];
  return keys.filter((key) => key
    && key.kty === 'RSA'
    && (key.use === undefined || key.use === 'sig')
    && (key.alg === undefined || key.alg === 'RS256')
    && typeof key.kid === 'string' && key.kid
    && typeof key.n === 'string' && key.n
    && typeof key.e === 'string' && key.e);
}

function findJwk_(keys, kid) {
  return keys.find((key) => key.kid === kid) || null;
}

// Returns { key } on success. On an unknown kid whose JWKS fetch
// fails, returns { key: null, unavailable: true } plus the thrown
// error when the fetch itself threw, so each caller can keep its
// own return/throw semantics. Verification always fails closed:
// there is no tokeninfo fallback.
function googleSigningKey_(kid) {
  let props = null;
  try {
    props = PropertiesService.getScriptProperties();
  } catch (err) {
    props = null;
  }
  if (props) {
    const stored = findJwk_(parseJwks_(props.getProperty('GOOGLE_JWKS_JSON')), kid);
    if (stored) return { key: stored };
  }
  const embedded = findJwk_(parseJwks_(EMBEDDED_GOOGLE_JWKS_), kid);
  if (embedded) return { key: embedded };
  // Unknown kid: the keys have rotated. Fetch the current JWKS
  // once (the only UrlFetch this verification ever spends) and
  // cache it in the script property for later sign-ins.
  let res;
  try {
    res = meteredFetch_(GOOGLE_JWKS_URL_, { muteHttpExceptions: true });
  } catch (err) {
    return { key: null, unavailable: true, error: err };
  }
  if (!res || res.getResponseCode() !== 200) {
    return { key: null, unavailable: true };
  }
  const text = res.getContentText();
  const keys = parseJwks_(text);
  if (!keys.length) return { key: null, unavailable: true };
  if (props && typeof props.setProperty === 'function') {
    try {
      props.setProperty('GOOGLE_JWKS_JSON', text);
    } catch (err) { /* caching is best-effort; the key still verifies */ }
  }
  return { key: findJwk_(keys, kid) };
}

function bytesToBigInt_(bytes) {
  let value = BigInt(0);
  for (const byte of bytes) value = value * BigInt(256) + BigInt(byte);
  return value;
}

function bigIntToBytes_(value, length) {
  const bytes = new Array(length).fill(0);
  let rest = value;
  for (let i = length - 1; i >= 0 && rest > BigInt(0); i--) {
    bytes[i] = Number(rest % BigInt(256));
    rest /= BigInt(256);
  }
  return rest === BigInt(0) ? bytes : null;
}

function modPow_(base, exponent, modulus) {
  let result = BigInt(1);
  let factor = base % modulus;
  let exp = exponent;
  while (exp > BigInt(0)) {
    if (exp % BigInt(2) === BigInt(1)) result = (result * factor) % modulus;
    exp /= BigInt(2);
    if (exp > BigInt(0)) factor = (factor * factor) % modulus;
  }
  return result;
}

// RS256 = RSASSA-PKCS1-v1_5 with SHA-256. The expected encoded
// message is built in full and compared byte for byte, so padding
// tricks have nowhere to hide.
const SHA256_DIGEST_INFO_PREFIX_ = [
  0x30, 0x31, 0x30, 0x0d, 0x06, 0x09, 0x60, 0x86, 0x48, 0x01,
  0x65, 0x03, 0x04, 0x02, 0x01, 0x05, 0x00, 0x04, 0x20,
];

function verifyRs256_(signingInput, signature, key) {
  const modulusBytes = base64UrlDecode_(key.n);
  const exponentBytes = base64UrlDecode_(key.e);
  if (!modulusBytes || !exponentBytes) return false;
  if (signature.length !== modulusBytes.length) return false;
  const modulus = bytesToBigInt_(modulusBytes);
  const exponent = bytesToBigInt_(exponentBytes);
  const signatureValue = bytesToBigInt_(signature);
  if (modulus <= BigInt(0) || exponent <= BigInt(0) || signatureValue >= modulus) {
    return false;
  }
  const encoded = bigIntToBytes_(
    modPow_(signatureValue, exponent, modulus),
    modulusBytes.length,
  );
  if (!encoded) return false;
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    signingInput,
    Utilities.Charset.UTF_8,
  ).map((byte) => byte & 0xff);
  const tail = SHA256_DIGEST_INFO_PREFIX_.concat(digest);
  const paddingLength = modulusBytes.length - tail.length - 3;
  if (paddingLength < 8) return false;
  const expected = [0x00, 0x01]
    .concat(new Array(paddingLength).fill(0xff))
    .concat([0x00], tail);
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= encoded[i] ^ expected[i];
  return diff === 0;
}

// Splits and decodes a JWT without trusting it yet. Returns null
// for anything that is not a three-part RS256 token with a kid.
function parseIdTokenJwt_(idToken) {
  if (typeof idToken !== 'string' || !idToken) return null;
  const parts = idToken.split('.');
  if (parts.length !== 3) return null;
  const header = decodeJwtJson_(parts[0]);
  const payload = decodeJwtJson_(parts[1]);
  const signature = base64UrlDecode_(parts[2]);
  if (!header || !payload || !signature || !signature.length) return null;
  if (header.alg !== 'RS256' || typeof header.kid !== 'string' || !header.kid) {
    return null;
  }
  return {
    header,
    payload,
    signature,
    signingInput: parts[0] + '.' + parts[1],
  };
}

// Throws an Error when the token is missing, invalid, or not allowed.
// The token is verified locally as an RS256 JWT (see the JWKS notes
// above); no tokeninfo call is made.
export const verifyIdToken_ = (idToken) => {
  if (!idToken) throw new Error('missing id token');
  const clientId = getProperty_('GOOGLE_OAUTH_CLIENT_ID');
  const parsed = parseIdTokenJwt_(idToken);
  if (!parsed) throw new Error('token verification failed');
  const { header, payload, signature, signingInput } = parsed;
  if (!GOOGLE_ISSUERS_.includes(payload.iss)) {
    throw new Error('invalid iss');
  }
  if (payload.aud !== clientId) throw new Error('invalid aud');
  const nowSeconds = Math.floor(Date.now() / 1000);
  if (typeof payload.exp !== 'number' || payload.exp <= nowSeconds - 60) {
    throw new Error('token expired');
  }
  if ((payload.nbf !== undefined
      && (typeof payload.nbf !== 'number' || payload.nbf > nowSeconds + 60))
    || (payload.iat !== undefined
      && (typeof payload.iat !== 'number' || payload.iat > nowSeconds + 300))) {
    throw new Error('token verification failed');
  }
  if (payload.email_verified !== true && payload.email_verified !== 'true') {
    throw new Error('email not verified');
  }
  const email = String(payload.email || '').toLowerCase();
  if (!email) throw new Error('missing email');
  if (!allowedEmails_().includes(email)) throw new Error('forbidden email');
  const found = googleSigningKey_(header.kid);
  if (found.error) throw found.error;
  if (!found.key || !verifyRs256_(signingInput, signature, found.key)) {
    throw new Error('token verification failed');
  }
  return email;
};

// --- Temporary share sessions (temporary access links) ---
// A logged-in owner can issue a URL token that grants the same access
// as the owner for SHARE_TTL_SECONDS without a Google account (the
// link is handed to a trusted agent to operate the alarms). Sessions
// are stored in a dedicated sheet in this spreadsheet (token hashes
// only, never raw tokens), which doubles as an audit log. The alarm
// code only ever reads the first sheet, so the share sheet is never
// exposed as alarm data.

const SHARE_SHEET_NAME = 'share_sessions';
// One month, so the owner can hand the link over well in advance.
const SHARE_TTL_SECONDS = 30 * 24 * 60 * 60;
const SHARE_HEADERS = [
  'token_hash',
  'issued_at',
  'expires_at',
  'revoked_at',
  'access_count',
  'last_accessed_at',
];

export const getSessionSheet_ = (name) => {
  const spreadsheet = spreadsheet_();
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    sheet.appendRow(SHARE_HEADERS);
  }
  return sheet;
};

export const hashShareToken_ = (token) =>
  Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token))
    .map((byte) => ((byte % 256) + 256) % 256)
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('');

export const readSessionRows_ = (name) => {
  const sheet = getSessionSheet_(name);
  const values = sheet.getDataRange().getValues();
  return { sheet, values };
};

export const shareCellIso_ = (value) => {
  if (!value) {
    return '';
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value);
};

export const revokeActiveSessions_ = (name, nowIso) => {
  const { sheet, values } = readSessionRows_(name);
  values.forEach((row, index) => {
    if (index === 0) {
      return;
    }
    const revokedAt = shareCellIso_(row[3]);
    const expiresAt = shareCellIso_(row[2]);
    if (!revokedAt && expiresAt && expiresAt > nowIso) {
      sheet.getRange(index + 1, 4).setValue(nowIso);
    }
  });
};

export const revokeActiveShareSessions_ = (nowIso) =>
  revokeActiveSessions_(shareSheetName_(), nowIso);

export const issueSession_ = (name, tokenKey, { revokePrevious = true } = {}) => {
  const now = new Date();
  const nowIso = now.toISOString();
  const expiresIso = new Date(now.getTime() + SHARE_TTL_SECONDS * 1000).toISOString();
  if (revokePrevious) {
    revokeActiveSessions_(name, nowIso);
  }
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  getSessionSheet_(name).appendRow([hashShareToken_(token), nowIso, expiresIso, '', 0, '']);
  return {
    [tokenKey]: token,
    issued_at: nowIso,
    expires_at: expiresIso,
    ttl_seconds: SHARE_TTL_SECONDS,
  };
};

export const issueShareSession_ = () => issueSession_(shareSheetName_(), 'share_token');

export const revokeShareSession_ = () => {
  revokeActiveShareSessions_(new Date().toISOString());
  return { revoked: true };
};

export const validateSessionToken_ = (name, token) => {
  if (typeof token !== 'string' || !token) {
    return null;
  }
  const hash = hashShareToken_(token);
  const { sheet, values } = readSessionRows_(name);
  const nowIso = new Date().toISOString();
  for (let index = 1; index < values.length; index += 1) {
    const row = values[index];
    if (row[0] !== hash) {
      continue;
    }
    if (shareCellIso_(row[3])) {
      return null;
    }
    const expiresAt = shareCellIso_(row[2]);
    if (!expiresAt || expiresAt <= nowIso) {
      return null;
    }
    sheet.getRange(index + 1, 5).setValue(Number(row[4] || 0) + 1);
    sheet.getRange(index + 1, 6).setValue(nowIso);
    return { expires_at: expiresAt };
  }
  return null;
};

export const validateShareToken_ = (token) =>
  validateSessionToken_(shareSheetName_(), token);

// --- Owner sessions (long-lived sign-in) ---
// Google ID tokens expire after about an hour, which used to drop the
// owner back at the sign-in gate. After a Google sign-in the frontend
// exchanges the ID token for one of these 30-day owner sessions (same
// storage scheme as share sessions, separate sheet) and uses it for
// all later calls. Owner sessions coexist across devices: issuing a new one
// does NOT revoke the others (unlike share links, where reissuing must
// invalidate the old link). The frontend revokes its own session on
// logout.

const OWNER_SHEET_NAME = 'owner_sessions';

export const issueOwnerSession_ = () =>
  issueSession_(ownerSheetName_(), 'session_token', { revokePrevious: false });

export const validateOwnerToken_ = (token) =>
  validateSessionToken_(ownerSheetName_(), token);

export const revokeOwnerSession_ = (token) => {
  if (typeof token === 'string' && token) {
    const hash = hashShareToken_(token);
    const { sheet, values } = readSessionRows_(ownerSheetName_());
    const nowIso = new Date().toISOString();
    values.forEach((row, index) => {
      if (index > 0 && row[0] === hash && !shareCellIso_(row[3])) {
        sheet.getRange(index + 1, 4).setValue(nowIso);
      }
    });
  }
  return { revoked: true };
};

// Owner proof for owner-only actions: a valid Google ID token, or a
// live owner session token (the post-sign-in steady state).
export const requireOwnerAuth_ = (body) => {
  if (body.session_token && validateOwnerToken_(body.session_token)) {
    return;
  }
  verifyIdToken_(body.idToken);
};

// --- Machine sync token ---
// A single long-lived token for machine-to-machine rule sync: the
// time-table script mirrors its sheet into recurring rules here, so
// firing lives in one place while the sheet stays private to that
// script (this project never reads it). The token lives only in the
// SYNC_TOKEN script property, never in code, and is scoped to the
// rule actions below — it cannot touch one-shot alarms or share
// sessions, and it does not expire like a share session.

const SYNC_ACTIONS_ = ['list_rules', 'set_rule', 'delete_rule'];

export const validateSyncToken_ = (token) => {
  if (typeof token !== 'string' || !token) {
    return false;
  }
  const expected = getProperty_('SYNC_TOKEN');
  return !!expected && token === expected;
};

// --- UrlFetch stats token ---
// A dedicated stats-only token (URLFETCH_STATS_TOKEN script
// property, same pattern as statusboard-gas): a collector holding
// only that token can read action=urlfetch_stats (doGet
// ?action=urlfetch_stats&token=... or the doPost body) without a
// live owner session / ID token. It opens nothing else, no other
// token (share / sync) substitutes for it, and it fails closed
// while the property is unset. Owner authentication over doPost
// keeps working as before.
export const validateUrlFetchStatsToken_ = (token) => {
  if (typeof token !== 'string' || !token) {
    return false;
  }
  const expected = optionalProperty_('URLFETCH_STATS_TOKEN');
  return !!expected && token === expected;
};

// Commands for a doPost "set" body: an explicit commands array wins;
// otherwise fall back to one speech command (text may be empty).
export const collectBodyCommands_ = (body, target) => {
  let cmds = [];
  if (Array.isArray(body.commands)) {
    cmds = body.commands.map((c) => cellText_(c).trim()).filter((c) => c.length > 0);
  }
  if (cmds.length === 0) {
    const text = body.text ? cellText_(body.text).trim() : '';
    cmds = [defaultSpeechCommand_(target, text)];
  }
  return cmds;
};

// Only a string id, or a number (Sheets stores a bare id as a
// number), names a rule; anything else is not an id at all, so an
// array wrapping an id cannot name that rule by coercion.
export const bodyRuleId_ = (body) =>
  typeof body.id === 'string'
    ? body.id.trim()
    : typeof body.id === 'number'
      ? String(body.id)
      : '';

const jsonOut_ = (payload) => {
  const output = ContentService.createTextOutput();
  output.setMimeType(ContentService.MimeType.JSON);
  output.setContent(JSON.stringify(payload));
  return output;
};

const authError_ = (err) => {
  const message = (err && err.message) || 'unauthorized';
  return jsonOut_({ ok: false, status: message === 'forbidden email' ? 403 : 401, error: message });
};

export const doPost = (e) => {
  try { return doPost_(e); } finally { flushUrlFetchCountOnExit_(); }
};
const doPost_ = (e) => {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '');
  } catch (err) {
    return jsonOut_({ ok: false, error: 'invalid JSON body' });
  }
  if (body === null) {
    // A JSON "null" body parses fine but has no fields to read.
    body = {};
  }

  // The dedicated stats token reads the UrlFetch counts and
  // nothing else; every other caller goes through the auth below.
  if (body.action === 'urlfetch_stats' && validateUrlFetchStatsToken_(body.token)) {
    return jsonOut_(urlFetchStats_());
  }

  // Exchanging a Google ID token for a 30-day owner session is how a
  // sign-in starts; revoking the session is how it ends (logout).
  if (body.action === 'exchange_session') {
    try {
      verifyIdToken_(body.idToken);
    } catch (err) {
      return authError_(err);
    }
    return jsonOut_({ ok: true, ...issueOwnerSession_() });
  }
  if (body.action === 'revoke_session') {
    return jsonOut_({ ok: true, ...revokeOwnerSession_(body.session_token) });
  }

  // Presence pushes from presence-gas carry their own shared token
  // (PRESENCE_PUSH_TOKEN) instead of a session; the handler only
  // updates the local presence state.
  if (body.action === 'presence_event') {
    return jsonOut_(handlePresencePush_(body));
  }

  // Issuing and revoking access links requires owner proof (the
  // Google ID token, or the owner session from it); a share token
  // cannot mint more share tokens.
  if (body.action === 'issue_share' || body.action === 'revoke_share') {
    try {
      requireOwnerAuth_(body);
    } catch (err) {
      return authError_(err);
    }
    const result = body.action === 'issue_share' ? issueShareSession_() : revokeShareSession_();
    return jsonOut_({ ok: true, ...result });
  }

  // The remaining actions accept the owner's ID token, the owner
  // session exchanged from it, a share token from an issued access
  // link (owner-equivalent), or — for the rule actions only — the
  // machine sync token.
  let shareSession = null;
  let syncAuth = false;
  if (body.sync_token) {
    if (!validateSyncToken_(body.sync_token)) {
      return jsonOut_({ ok: false, status: 401, error: 'sync token invalid' });
    }
    if (!SYNC_ACTIONS_.includes(body.action)) {
      return jsonOut_({ ok: false, status: 403, error: 'sync token may only manage rules' });
    }
    syncAuth = true;
  } else if (body.session_token) {
    if (!validateOwnerToken_(body.session_token)) {
      return jsonOut_({ ok: false, status: 401, error: 'session expired or invalid' });
    }
  } else if (body.share_token) {
    shareSession = validateShareToken_(body.share_token);
    if (!shareSession) {
      return jsonOut_({ ok: false, status: 401, error: 'share session expired or invalid' });
    }
  } else {
    try {
      verifyIdToken_(body.idToken);
    } catch (err) {
      return authError_(err);
    }
  }
  const out = (payload) =>
    shareSession
      ? { ...payload, _share: { expires_at: shareSession.expires_at } }
      : syncAuth
        ? { ...payload, _sync: true }
        : payload;

  if (body.action === 'urlfetch_stats') {
    // Owner authentication only: a share session (access link) or
    // the sync token must not read the consumption counts. The sync
    // token is already refused above by SYNC_ACTIONS_.
    if (shareSession) {
      return jsonOut_({ ok: false, status: 403, error: 'owner authentication required' });
    }
    return jsonOut_(out(urlFetchStats_()));
  }

  if (body.action === 'list') {
    return jsonOut_(
      out({
        ok: true,
        alarms: readAlarms_().map((a) => ({ time: formatTarget_(a.target), commands: a.commands })),
      })
    );
  }

  if (body.action === 'delete' || body.action === 'set') {
    const now = new Date();
    const target = parseTarget_(body.time || '', now);
    if (!target) {
      return jsonOut_({ ok: false, error: 'invalid time format: use HH:MM or YYYYMMDD-HH:MM' });
    }
    if (body.action === 'delete') {
      return jsonOut_(out({ ok: true, deleted: deleteAlarm_(target) ? 1 : 0 }));
    }
    if (target.getTime() <= now.getTime()) {
      return jsonOut_({ ok: false, error: 'time is in the past' });
    }
    const commands = collectBodyCommands_(body, target);
    if (commands.length > MAX_COMMANDS) {
      return jsonOut_({ ok: false, error: `too many commands: max is ${MAX_COMMANDS}` });
    }
    upsertAlarm_(target, commands);
    return jsonOut_(out({ ok: true, time: formatTarget_(target), commands: commands.length }));
  }

  if (body.action === 'list_rules') {
    return jsonOut_(out({ ok: true, rules: readRules_().map(serializeRule_) }));
  }

  if (body.action === 'delete_rule') {
    const id = bodyRuleId_(body);
    if (!id) {
      return jsonOut_({ ok: false, error: 'missing rule id' });
    }
    return jsonOut_(out({ ok: true, deleted: deleteRule_(id) ? 1 : 0 }));
  }

  if (body.action === 'set_rule_exceptions') {
    const id = bodyRuleId_(body);
    if (!id) {
      return jsonOut_({ ok: false, error: 'missing rule id' });
    }
    const exceptions = parseExceptionsInput_(body.exceptions);
    if (exceptions === null) {
      return jsonOut_({ ok: false, error: 'invalid exceptions: use YYYY-MM-DD dates' });
    }
    const rule = updateRuleExceptions_(id, exceptions);
    if (!rule) {
      return jsonOut_({ ok: false, error: 'rule not found' });
    }
    return jsonOut_(out({ ok: true, rule: serializeRule_(rule) }));
  }

  if (body.action === 'update_rule') {
    const id = bodyRuleId_(body);
    if (!id) {
      return jsonOut_({ ok: false, error: 'missing rule id' });
    }
    let rule;
    try {
      rule = updateRuleFromBody_(id, body);
    } catch (err) {
      return jsonOut_({ ok: false, error: err.message });
    }
    if (!rule) {
      return jsonOut_({ ok: false, error: 'rule not found' });
    }
    return jsonOut_(out({ ok: true, rule: serializeRule_(rule) }));
  }

  if (body.action === 'set_rule') {
    const time = parseTimeOfDay_(body.time || '');
    if (!time) {
      return jsonOut_({ ok: false, error: 'invalid time format: use HH:MM' });
    }
    let weekdays;
    if (body.exclude_weekdays != null) {
      const excluded = parseWeekdays_(body.exclude_weekdays);
      if (!excluded) {
        return jsonOut_({ ok: false, error: 'invalid exclude_weekdays: use day numbers 0-6' });
      }
      weekdays = ALL_WEEKDAYS_.filter((d) => !excluded.includes(d));
      if (weekdays.length === 0) {
        return jsonOut_({ ok: false, error: 'no active weekdays left' });
      }
    } else {
      weekdays = parseWeekdays_(body.weekdays);
      if (!weekdays) {
        return jsonOut_({ ok: false, error: 'invalid weekdays: use day numbers 0-6' });
      }
    }
    const until = parseDateKey_(body.until);
    if (until === null) {
      return jsonOut_({ ok: false, error: 'invalid until date: use YYYYMMDD' });
    }
    if (until && until < formatDateKey_(new Date())) {
      return jsonOut_({ ok: false, error: 'until date is in the past' });
    }
    const exceptions = parseExceptionsInput_(body.exceptions);
    if (exceptions === null) {
      return jsonOut_({ ok: false, error: 'invalid exceptions: use YYYY-MM-DD dates' });
    }
    const target = new Date();
    target.setHours(time.hour, time.minute, 0, 0);
    const commands = collectBodyCommands_(body, target);
    if (commands.length > MAX_COMMANDS) {
      return jsonOut_({ ok: false, error: `too many commands: max is ${MAX_COMMANDS}` });
    }
    const rule = {
      id: Utilities.getUuid(),
      hour: time.hour,
      minute: time.minute,
      weekdays,
      until,
      exceptions,
      lastFired: '',
      commands,
    };
    try {
      addRule_(rule);
    } catch (err) {
      return jsonOut_({ ok: false, error: err.message });
    }
    return jsonOut_(out({ ok: true, rule: serializeRule_(rule) }));
  }

  return jsonOut_({ ok: false, error: 'unknown action' });
};

// Fire one row's command cells: convert each cell to a URL, gather
// any legacy speech texts into one default speech command in front,
// and call the home command API once per command.
export const fireCells_ = (target, cells) => {
  const urls = [];
  const legacyTexts = [];
  cells.forEach((c) => {
    const url = toUrl_(c);
    if (url) urls.push(url);
    else legacyTexts.push(c);
  });
  if (legacyTexts.length > 0) {
    // Old-format row ([time, text]): speak it like the old version.
    urls.unshift(apiBaseUrl_() + defaultSpeechCommand_(target, legacyTexts.join(' ')));
  }
  const dryRun = isDryRun_();
  urls.slice(0, MAX_COMMANDS).forEach((url) => {
    if (dryRun) {
      Logger.log('[DRY_RUN] ' + url);
      return;
    }
    const options = {
      muteHttpExceptions: true,
      method: 'get',
    };
    if (url.startsWith(apiBaseUrl_())) {
      options.headers = { 'X-Api-Token': apiToken_() };
    }
    const res = meteredFetch_(url, options);
    Logger.log(url + ' -> ' + res.getResponseCode());
  });
};

// --- Recurring rules ---
// A rule fires at a fixed time of day on its active weekdays, with an
// optional end date and optional exception dates. Rules are stored in
// their own sheet so the one-shot sheet keeps its self-cleaning shape.

const RULES_SHEET_NAME = 'rules';
const MAX_RULES = 256;
const ALL_WEEKDAYS_ = [0, 1, 2, 3, 4, 5, 6];
const RULES_HEADERS = ['id', 'time', 'weekdays', 'until', 'last_fired', 'exceptions', 'commands'];

// Sheets created before the exceptions column existed have "commands"
// in the header cell where "exceptions" now belongs. Insert the
// column once, in place, so stored rows keep their meaning; a header
// that already names the column (or a sheet with no rows at all) is
// left alone.
export const ensureRulesLayout_ = (sheet) => {
  const values = sheet.getDataRange().getValues();
  if (values.length === 0) return;
  if (cellText_(values[0][5]).trim() === 'commands') {
    sheet.insertColumnBefore(6);
    sheet.getRange(1, 6).setValue('exceptions');
  }
};

export const getRulesSheet_ = () => {
  const spreadsheet = spreadsheet_();
  const name = rulesSheetName_();
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    sheet.appendRow(RULES_HEADERS);
  } else {
    ensureRulesLayout_(sheet);
  }
  return sheet;
};

// "HH:MM" (seconds optional) -> { hour, minute } or null.
export const parseTimeOfDay_ = (value) => {
  if (typeof value !== 'string') return null;
  const m = value.trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return null;
  const hour = +m[1];
  const minute = +m[2];
  const second = +(m[3] || 0);
  if (hour > 23 || minute > 59 || second > 59) return null;
  return { hour, minute };
};

export const formatTimeOfDay_ = (hour, minute) => `${pad2_(hour)}:${pad2_(minute)}`;

export const formatDateKey_ = (d) =>
  `${d.getFullYear()}${pad2_(d.getMonth() + 1)}${pad2_(d.getDate())}`;

export const formatDateTimeKey_ = (d) =>
  `${formatDateKey_(d)}${pad2_(d.getHours())}${pad2_(d.getMinutes())}`;

// Weekdays input (array of day numbers, or a comma-separated string)
// -> a sorted unique array, or null when a value is not a day number.
// An empty input means every day.
export const parseWeekdays_ = (value) => {
  if (value == null || value === '') return ALL_WEEKDAYS_.slice();
  let items;
  if (Array.isArray(value)) {
    items = value;
  } else if (typeof value === 'string' || typeof value === 'number') {
    items = String(value).split(',');
  } else {
    return null;
  }
  const days = [];
  for (const item of items) {
    if (typeof item === 'string' && item.trim() === '') continue;
    // Only a day number, or its string form, counts as a day: a bare
    // Number() would invent days from true (1) or false/null/[] (0).
    const n =
      typeof item === 'number'
        ? item
        : typeof item === 'string'
          ? Number(item)
          : NaN;
    if (!Number.isInteger(n) || n < 0 || n > 6) return null;
    if (!days.includes(n)) days.push(n);
  }
  if (days.length === 0) return ALL_WEEKDAYS_.slice();
  return days.sort((a, b) => a - b);
};

// An "until" cell or input -> "YYYYMMDD", or '' when empty. Returns
// null for a value that is not a real date. Accepts "YYYYMMDD",
// "YYYY-MM-DD", a Date, or an 8-digit number (Sheets may store the
// bare digits as a number).
export const parseDateKey_ = (value) => {
  if (value == null || value === '') return '';
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : formatDateKey_(value);
  }
  if (typeof value !== 'string' && typeof value !== 'number') return null;
  const digits = String(value).replace(/\D/g, '');
  if (!/^\d{8}$/.test(digits)) return null;
  const year = +digits.slice(0, 4);
  const month = +digits.slice(4, 6);
  const day = +digits.slice(6, 8);
  const d = new Date(year, month - 1, day);
  if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) {
    return null;
  }
  return digits;
};

// A stored last_fired cell -> "YYYYMMDDHHMM" (or the legacy
// date-only "YYYYMMDD" written by older versions). Anything
// unparseable reads as never fired ("").
export const parseLastFired_ = (value) => {
  if (value == null || value === '') return '';
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? '' : formatDateTimeKey_(value);
  }
  if (typeof value !== 'string' && typeof value !== 'number') return '';
  const digits = String(value).replace(/\D/g, '');
  if (!/^\d{8}(\d{4})?$/.test(digits)) return '';
  if (parseDateKey_(digits.slice(0, 8)) === null) return '';
  if (digits.length === 12) {
    const hour = +digits.slice(8, 10);
    const minute = +digits.slice(10, 12);
    if (hour > 23 || minute > 59) return '';
  }
  return digits;
};

// An exceptions cell -> a sorted array of "YYYYMMDD" date keys.
// Accepts a comma-separated string, a single Date (Sheets may turn
// one bare date into a date value), an 8-digit number, or an array
// of any of those. Entries that are not real dates are dropped: the
// cell is user-editable, and a typo there must not make the whole
// rule unreadable.
export const parseExceptionDates_ = (value) => {
  if (value == null || value === '') return [];
  let items;
  if (Array.isArray(value)) {
    items = value;
  } else if (typeof value === 'string') {
    items = value.split(',');
  } else if (value instanceof Date || typeof value === 'number') {
    items = [value];
  } else {
    return [];
  }
  const keys = [];
  for (const item of items) {
    if (typeof item === 'string' && item.trim() === '') continue;
    const key = parseDateKey_(item);
    if (key && !keys.includes(key)) keys.push(key);
  }
  return keys.sort();
};

// The set_rule / set_rule_exceptions "exceptions" input -> a sorted
// array of "YYYYMMDD" keys, or null when any entry is not a real
// date (the API rejects a typo instead of silently dropping it).
export const parseExceptionsInput_ = (value) => {
  if (value == null || value === '') return [];
  let items;
  if (Array.isArray(value)) {
    items = value;
  } else if (typeof value === 'string') {
    items = value.split(',');
  } else if (typeof value === 'number') {
    items = [value];
  } else {
    return null;
  }
  const keys = [];
  for (const item of items) {
    if (typeof item === 'string' && item.trim() === '') continue;
    const key = parseDateKey_(item);
    if (!key) return null;
    if (!keys.includes(key)) keys.push(key);
  }
  return keys.sort();
};

// A rule row's time cell: a "HH:MM" string, or a Date (Sheets turns
// "7:30" into a time value on a 1899 date; only the clock matters).
export const parseRuleTimeCell_ = (value) => {
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return null;
    return { hour: value.getHours(), minute: value.getMinutes() };
  }
  return parseTimeOfDay_(cellText_(value));
};

// One rules-sheet row -> a rule object, or null when the row is not a
// readable rule (blank rows are handled by the caller).
export const rowToRule_ = (row) => {
  const id = cellText_(row[0]).trim();
  if (!id) return null;
  const time = parseRuleTimeCell_(row[1]);
  if (!time) return null;
  const weekdays = parseWeekdays_(row[2]);
  if (!weekdays) return null;
  const until = parseDateKey_(row[3]);
  if (until === null) return null;
  const lastFired = parseLastFired_(row[4]);
  const exceptions = parseExceptionDates_(row[5]);
  const commands = row
    .slice(6)
    .map((c) => cellText_(c).trim())
    .filter((c) => c.length > 0);
  return { id, hour: time.hour, minute: time.minute, weekdays, until, lastFired, exceptions, commands };
};

export const serializeRule_ = (rule) => ({
  id: rule.id,
  time: formatTimeOfDay_(rule.hour, rule.minute),
  weekdays: rule.weekdays,
  until: rule.until || null,
  // Dates ("YYYYMMDD") on which the rule does not fire.
  exceptions: rule.exceptions || [],
  // Exposed so callers can confirm when a rule actually fired
  // ("YYYYMMDDHHMM"; rows last fired by older versions hold the
  // date-only "YYYYMMDD". Null when it never fired.)
  last_fired: rule.lastFired || null,
  commands: rule.commands,
});

// The stored rules, in sheet order. Malformed rows are skipped.
export const readRules_ = () => {
  const sheet = getRulesSheet_();
  const values = sheet.getDataRange().getValues();
  const rules = [];
  values.forEach((row, i) => {
    if (i === 0) return; // header
    const rule = rowToRule_(row);
    if (rule) rules.push(rule);
  });
  return rules;
};

// Write one rule's exceptions cell as plain text. The stored form
// is comma-separated "YYYYMMDD" keys, which Sheets would otherwise
// interpret on write as a thousands-separated number (the sheet is
// en_US): "20261127,20261128" came back as the float
// 2026112720261120.0, its digits no longer any real date, and both
// exception dates were lost. Forcing the plain-text format first
// keeps the cell the string that was written. (A single date
// survived only because an 8-digit number still parses as a date
// key on read.)
const setExceptionsCell_ = (sheet, rowNumber, exceptions) => {
  const cell = sheet.getRange(rowNumber, 6);
  cell.setNumberFormat('@');
  cell.setValue((exceptions || []).join(','));
};

// Append a rule. Throws when the rule limit has been reached.
export const addRule_ = (rule) => {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (readRules_().length >= MAX_RULES) {
      throw new Error(`too many rules: max is ${MAX_RULES}`);
    }
    const sheet = getRulesSheet_();
    sheet.appendRow([
      rule.id,
      formatTimeOfDay_(rule.hour, rule.minute),
      rule.weekdays.join(','),
      rule.until || '',
      '',
      (rule.exceptions || []).join(','),
      ...rule.commands,
    ]);
    // appendRow interprets cell text like user input, so rewrite
    // the exceptions cell of the appended row as plain text.
    setExceptionsCell_(sheet, sheet.getLastRow(), rule.exceptions);
  } finally {
    lock.releaseLock();
  }
};

// Remove the rule with this id. Returns true when one was removed.
export const deleteRule_ = (id) => {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getRulesSheet_();
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0] == null ? '' : values[i][0]).trim() === id) {
        sheet.deleteRow(i + 1);
        return true;
      }
    }
    return false;
  } finally {
    lock.releaseLock();
  }
};

// Replace one rule's exception dates in place (the rest of the rule,
// including last_fired, is untouched). Returns the updated rule, or
// null when no rule has this id.
export const updateRuleExceptions_ = (id, exceptions) => {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getRulesSheet_();
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0] == null ? '' : values[i][0]).trim() === id) {
        setExceptionsCell_(sheet, i + 1, exceptions);
        const rule = rowToRule_(values[i]);
        if (rule) rule.exceptions = exceptions.slice();
        return rule;
      }
    }
    return null;
  } finally {
    lock.releaseLock();
  }
};

// Rewrite one rule in place from an update_rule body. Fields the
// body omits keep their current values; validation mirrors set_rule
// and invalid input throws. last_fired is cleared only when the time
// of day changes, so an edited rule neither double-fires nor misses
// its new time today. Returns the updated rule, or null when no rule
// has this id (or the matching row no longer parses).
export const updateRuleFromBody_ = (id, body) => {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getRulesSheet_();
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0] == null ? '' : values[i][0]).trim() !== id) continue;
      const rule = rowToRule_(values[i]);
      if (!rule) return null;

      let hour = rule.hour;
      let minute = rule.minute;
      if (body.time != null && body.time !== '') {
        const time = parseTimeOfDay_(body.time);
        if (!time) throw new Error('invalid time format: use HH:MM');
        hour = time.hour;
        minute = time.minute;
      }

      let weekdays = rule.weekdays;
      if (body.exclude_weekdays != null) {
        const excluded = parseWeekdays_(body.exclude_weekdays);
        if (!excluded) {
          throw new Error('invalid exclude_weekdays: use day numbers 0-6');
        }
        weekdays = ALL_WEEKDAYS_.filter((d) => !excluded.includes(d));
        if (weekdays.length === 0) throw new Error('no active weekdays left');
      } else if (body.weekdays !== undefined) {
        weekdays = parseWeekdays_(body.weekdays);
        if (!weekdays) {
          throw new Error('invalid weekdays: use day numbers 0-6');
        }
      }

      let until = rule.until;
      if (body.until !== undefined) {
        until = parseDateKey_(body.until);
        if (until === null) {
          throw new Error('invalid until date: use YYYYMMDD');
        }
        if (until && until < formatDateKey_(new Date())) {
          throw new Error('until date is in the past');
        }
      }

      let exceptions = rule.exceptions || [];
      if (body.exceptions !== undefined) {
        exceptions = parseExceptionsInput_(body.exceptions);
        if (exceptions === null) {
          throw new Error('invalid exceptions: use YYYY-MM-DD dates');
        }
      }

      let commands = rule.commands;
      if (body.commands !== undefined || body.text !== undefined) {
        if (Array.isArray(body.commands)) {
          commands = body.commands
            .map((c) => cellText_(c).trim())
            .filter((c) => c.length > 0);
          if (commands.length === 0) {
            throw new Error('commands must not be empty');
          }
        } else {
          const target = new Date();
          target.setHours(hour, minute, 0, 0);
          commands = collectBodyCommands_(body, target);
        }
        if (commands.length > MAX_COMMANDS) {
          throw new Error(`too many commands: max is ${MAX_COMMANDS}`);
        }
      }

      const rowNumber = i + 1;
      const timeChanged = hour !== rule.hour || minute !== rule.minute;
      sheet.getRange(rowNumber, 2).setValue(formatTimeOfDay_(hour, minute));
      sheet.getRange(rowNumber, 3).setValue(weekdays.join(','));
      sheet.getRange(rowNumber, 4).setValue(until);
      if (timeChanged) sheet.getRange(rowNumber, 5).setValue('');
      setExceptionsCell_(sheet, rowNumber, exceptions);
      const width = Math.max(rule.commands.length, commands.length);
      for (let c = 0; c < width; c++) {
        sheet.getRange(rowNumber, 7 + c).setValue(commands[c] || '');
      }
      return {
        id: rule.id,
        hour,
        minute,
        weekdays,
        until,
        lastFired: timeChanged ? '' : rule.lastFired,
        exceptions,
        commands,
      };
    }
    return null;
  } finally {
    lock.releaseLock();
  }
};

// Fire the rules that are due today. Called from the every-minute
// trigger: a rule fires when today is one of its weekdays, today is
// not one of its exception dates, the clock is inside the fire
// window, and it has not fired today yet (last_fired guards against
// the two trigger runs inside the window). Rules past their until
// date are deleted, and exception dates that have passed are
// pruned from the cell so it does not grow forever.
export const processRules_ = (now) => {
  const spreadsheet = spreadsheet_();
  const sheet = spreadsheet.getSheetByName(rulesSheetName_());
  if (!sheet) return;
  ensureRulesLayout_(sheet);
  const values = sheet.getDataRange().getValues();
  const todayKey = formatDateKey_(now);
  const deleteRows = [];

  values.forEach((row, i) => {
    if (i === 0) return; // header
    const rule = rowToRule_(row);
    if (!rule) {
      const hasContent = row.some((c) => String(c == null ? '' : c).trim().length > 0);
      if (hasContent) deleteRows.push(i + 1); // unreadable row: clean up
      return;
    }
    if (rule.until && todayKey > rule.until) {
      deleteRows.push(i + 1);
      return;
    }
    // Prune exception dates before today; today and future dates
    // stay. Written back as plain text via setExceptionsCell_, and
    // only when something was actually pruned, so the every-minute
    // run does not rewrite the cell needlessly.
    const keptExceptions = rule.exceptions.filter((key) => key >= todayKey);
    if (keptExceptions.length !== rule.exceptions.length) {
      setExceptionsCell_(sheet, i + 1, keptExceptions);
      rule.exceptions = keptExceptions;
    }
    if (!rule.weekdays.includes(now.getDay())) return;
    if (rule.exceptions.includes(todayKey)) return;
    if (rule.lastFired.startsWith(todayKey)) return;
    const target = new Date(now.getFullYear(), now.getMonth(), now.getDate(), rule.hour, rule.minute, 0);
    if (classify_(target, now) !== 'fire') return;
    fireCells_(target, rule.commands);
    sheet.getRange(i + 1, 5).setValue(formatDateTimeKey_(now));
  });

  deleteRows
    .sort((a, b) => b - a)
    .forEach((rowNumber) => sheet.deleteRow(rowNumber));
};

// A sheet cell -> Date (or null). Time-only values left by the old
// version come back with a year of 1899; those mean "today at that
// time", like the old code treated them.
export const cellToDate_ = (value) => {
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : value;
  }
  if (typeof value === 'string' && value.trim().length > 0) {
    const d = new Date(value);
    return isNaN(d.getTime()) ? null : d;
  }
  return null;
};

export const normalizeCellDate_ = (value, now) => {
  const d = cellToDate_(value);
  if (!d) return null;
  if (d.getFullYear() < 2000) {
    return new Date(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
      d.getHours(),
      d.getMinutes(),
      d.getSeconds()
    );
  }
  return d;
};

// A command cell -> full URL, or null when the cell is legacy speech
// text. Commands come in two forms:
// - path form:  "/switchbot-command/-d/X/-c/turnOff"
// - space form: "switchbot-command -d X -c turnOff" (what the alarm
//   page sends now; the first token is the ASCII command name, so
//   Japanese speech text is never mistaken for a command)
export const toUrl_ = (command) => {
  if (command.startsWith('http://') || command.startsWith('https://')) {
    return command;
  }
  if (command.startsWith('/')) {
    return apiBaseUrl_() + command;
  }
  const tokens = command.trim().split(/ +/).filter((t) => t.length > 0);
  if (tokens.length >= 2 && /^[A-Za-z0-9][A-Za-z0-9-]*$/.test(tokens[0])) {
    return apiBaseUrl_() + '/' + tokens.join('/');
  }
  return null;
};

// 'fire' inside the window, 'cleanup' after it, 'keep' before it.
export const classify_ = (target, now) => {
  const diff = target.getTime() - now.getTime();
  if (Math.abs(diff) <= FIRE_WINDOW_MS) return 'fire';
  return diff < 0 ? 'cleanup' : 'keep';
};

// --- Presence integration (presence-gas push) ---
// Three automations watch one person's presence in the home (see
// the header comment for the script properties). presence-gas
// pushes the person's latest state to the "presence_event" doPost
// action after every recorded write, and the every-minute check
// works on the pushed snapshot kept in the presence state; a
// reconciliation read of presence-gas runs at most once an hour so
// a lost push heals by itself. (The check used to read presence-gas
// every minute; the push replaced that to stay far below the
// account-wide UrlFetch daily quota.)
//
//   1. Welcome-home speech: a few minutes after the person arrives
//      home following an absence of at least 30 minutes, the tatami
//      speaker says PRESENCE_ARRIVE_MESSAGE_ once for that arrival.
//   2. Tatami air conditioner: a few minutes after the person
//      arrives home, the room temperature decides whether the
//      tatami air conditioner starts on heating or cooling (see
//      the case 2 section below for the temperature source).
//   3. Tatami power off: five minutes after the person leaves home
//      (with no later arrival), the tatami off commands run once for
//      that leave. This also covers Saturdays and other irregular
//      departures that the weekday 04:50 rule does not.
//
// Common principle: when no usable presence state is known, the
// check reads as "unknown" and nothing fires — the existing alarm
// behaviour is untouched. Handled events are remembered in the
// PRESENCE_STATE script property (the latest event, the one before
// it, a short log of adopted events, and the since values already
// notified / handled), so each event fires at most once even though
// the check runs every minute. The absence length is derived from
// the adopted event log, then from the presence events list when
// presence-gas serves it, and finally from the events this script
// has tracked itself; an arrival whose preceding absence cannot be
// established does not speak.

export const PRESENCE_ARRIVE_MESSAGE_ = '社用携帯を所定の位置に置いてください';
// Speak only once the arrival is at least this old, so the person is
// actually inside (and a flapping arrival does not speak at once).
export const PRESENCE_ARRIVE_DELAY_SEC_ = 180;
// ... and only after an absence at least this long, so a short trip
// out (taking the rubbish out, a quick errand) stays silent.
export const PRESENCE_ARRIVE_MIN_ABSENCE_SEC_ = 30 * 60;
// An arrival older than this is stale news; never speak for it.
export const PRESENCE_ARRIVE_MAX_AGE_SEC_ = 60 * 60;
// Run the off commands once the leave is at least this old (a later
// arrival replaces the latest event, which cancels the off by
// itself, because only the latest event is ever acted on).
export const PRESENCE_LEAVE_DELAY_SEC_ = 5 * 60;
// A leave older than this is stale news; never fire for it.
export const PRESENCE_LEAVE_MAX_AGE_SEC_ = 2 * 60 * 60;

const PRESENCE_STATE_KEY_ = 'PRESENCE_STATE';

// The reconciliation read of presence-gas runs at most this often;
// pushes keep the state fresh in between, so this only has to cover
// a lost push (or the first runs before any push was configured).
export const PRESENCE_FALLBACK_POLL_SEC_ = 60 * 60;
// How many adopted events the state keeps for the absence length.
const PRESENCE_EVENT_LOG_MAX_ = 30;

export const presencePerson_ = () => optionalProperty_('PRESENCE_PERSON') || 'freddiefujiwara';

export const presenceSpeechPath_ = () =>
  optionalProperty_('PRESENCE_SPEECH_PATH') || optionalProperty_('DEFAULT_SPEECH_PATH');

// The configured tatami off commands: a JSON array of command
// strings, or plain text with one command per line (a "|" also
// separates). Anything else reads as no commands.
export const parseOffCommands_ = (raw) => {
  const text = typeof raw === 'string' ? raw.trim() : '';
  if (!text) return [];
  if (text.startsWith('[')) {
    try {
      const parsed = JSON.parse(text);
      if (Array.isArray(parsed)) {
        return parsed.map((c) => cellText_(c).trim()).filter((c) => c.length > 0);
      }
    } catch (err) {
      // Not JSON after all: fall through to the line form.
    }
  }
  return text
    .split(/[\n|]/)
    .map((c) => c.trim())
    .filter((c) => c.length > 0);
};

export const tatamiOffCommands_ = () => parseOffCommands_(optionalProperty_('PRESENCE_TATAMI_OFF_COMMANDS'));

// One presence-gas GET -> the parsed JSON object, or null when the
// request fails, the status is not 200, the body is not an object,
// or presence-gas reported an error. Never throws.
export const fetchPresenceJson_ = (url) => {
  try {
    const res = meteredFetch_(url, { muteHttpExceptions: true, method: 'get' });
    if (res.getResponseCode() !== 200) return null;
    const data = JSON.parse(res.getContentText());
    if (!data || typeof data !== 'object' || data.error) return null;
    return data;
  } catch (err) {
    return null;
  }
};

export const presenceUrl_ = (base, params) => {
  const query = Object.keys(params)
    .map((k) => `${encodeURIComponent(k)}=${encodeURIComponent(params[k])}`)
    .join('&');
  return base + (base.includes('?') ? '&' : '?') + query;
};

// The person's current presence, or null ("unknown") when the
// presence properties are unset or the answer is unusable.
export const fetchPresence_ = () => {
  const base = optionalProperty_('PRESENCE_GAS_URL');
  const token = optionalProperty_('PRESENCE_API_TOKEN');
  if (!base || !token) return null;
  const data = fetchPresenceJson_(
    presenceUrl_(base, { token, person: presencePerson_() })
  );
  if (!data || typeof data.present !== 'boolean' || !data.since) return null;
  if (typeof data.ageSec !== 'number' || !isFinite(data.ageSec)) return null;
  return data;
};

// The person's recorded events (ascending), or null when
// presence-gas does not serve the list or it is unusable.
export const fetchPresenceEvents_ = () => {
  const base = optionalProperty_('PRESENCE_GAS_URL');
  const token = optionalProperty_('PRESENCE_API_TOKEN');
  if (!base || !token) return null;
  const data = fetchPresenceJson_(
    presenceUrl_(base, { token, person: presencePerson_(), events: '1' })
  );
  if (!data || !Array.isArray(data.events)) return null;
  return data.events;
};

// How long (in seconds) the person was away before the arrival at
// arriveSinceIso, from an ascending events list: the event right
// before that arrival must be a leave. Null when it cannot be told.
export const absenceSecondsFromEvents_ = (events, arriveSinceIso) => {
  if (!Array.isArray(events) || !arriveSinceIso) return null;
  const arriveMs = new Date(arriveSinceIso).getTime();
  if (isNaN(arriveMs)) return null;
  const sorted = events
    .map((ev) => ({ ...ev, ms: new Date(ev && ev.timestamp).getTime() }))
    .filter((ev) => !isNaN(ev.ms))
    .sort((a, b) => a.ms - b.ms);
  let idx = -1;
  sorted.forEach((ev, i) => {
    if (ev.ms <= arriveMs) idx = i;
  });
  if (idx < 0) return null;
  const arrival = sorted[idx];
  if (arrival.action !== 'arrive' || arrival.ms !== arriveMs) return null;
  const prev = sorted[idx - 1];
  if (!prev || prev.action !== 'leave') return null;
  return Math.round((arriveMs - prev.ms) / 1000);
};

// The same absence length from the events this script tracked
// itself: state.prevEvent is the distinct event seen just before
// the current one. Null when it cannot be told.
export const absenceSecondsFromState_ = (state, presence) => {
  const prev = state && state.prevEvent;
  if (!prev || prev.action !== 'leave' || !prev.since || !presence || !presence.since) {
    return null;
  }
  const diffMs = new Date(presence.since).getTime() - new Date(prev.since).getTime();
  if (isNaN(diffMs) || diffMs < 0) return null;
  return Math.round(diffMs / 1000);
};

// Case 1: speak for this arrival? (See the section comment.)
export const shouldNotifyArrive_ = (presence, absenceSec, notifiedSince) => {
  if (!presence) return false;
  if (presence.present !== true || presence.place !== 'home' || presence.action !== 'arrive') {
    return false;
  }
  if (notifiedSince && notifiedSince === presence.since) return false;
  if (presence.ageSec < PRESENCE_ARRIVE_DELAY_SEC_) return false;
  if (presence.ageSec > PRESENCE_ARRIVE_MAX_AGE_SEC_) return false;
  if (absenceSec == null || absenceSec < PRESENCE_ARRIVE_MIN_ABSENCE_SEC_) return false;
  return true;
};

// Case 3: run the tatami off commands for this leave?
export const shouldHandleLeave_ = (presence, handledSince) => {
  if (!presence) return false;
  if (presence.present !== false || presence.place !== 'home' || presence.action !== 'leave') {
    return false;
  }
  if (handledSince && handledSince === presence.since) return false;
  if (presence.ageSec < PRESENCE_LEAVE_DELAY_SEC_) return false;
  if (presence.ageSec > PRESENCE_LEAVE_MAX_AGE_SEC_) return false;
  return true;
};

// --- Case 2: tatami air conditioner on arrival ---
// A few minutes after the person arrives home, read the room
// temperature and start the tatami air conditioner on heating when
// it is cold, on cooling when it is hot, and not at all in between.
// There is no tatami-specific temperature sensor in the current
// setup: the only feed is the single SwitchBot meter whose readings
// the home server records every 10 minutes (the same latest
// conditions entry the home page status shows). That feed is read
// through PRESENCE_TEMP_URL so the source can be swapped without a
// code change. A reading older than PRESENCE_TEMP_MAX_AGE_SEC_ (or
// an unreadable feed) counts as "unknown" and nothing runs. The
// thresholds are the setting values carried in the same feed —
// the ones written in the sheet (heat at or below "hot_buttom",
// cool at or above "cool_up"), as the owner directed; a feed
// without usable setting values also counts as "unknown".

export const PRESENCE_TEMP_MAX_AGE_SEC_ = 30 * 60;

// The temperature feed body (plain JSON, or the JSONP form
// "cb&&cb({...});") -> { temperature, timeMs, heatBelow, coolAbove },
// or null when the latest conditions entry or the setting values
// cannot be read.
export const parseTemperatureFeed_ = (text) => {
  if (typeof text !== 'string') return null;
  const start = text.indexOf('{');
  const end = text.lastIndexOf('}');
  if (start < 0 || end <= start) return null;
  let data;
  try {
    data = JSON.parse(text.slice(start, end + 1));
  } catch (err) {
    return null;
  }
  const rows = data && data.conditions;
  if (!Array.isArray(rows) || rows.length === 0) return null;
  const latest = rows[rows.length - 1] || {};
  const temperature = Number(
    latest.Temperature != null ? latest.Temperature : latest.temperature
  );
  if (!isFinite(temperature)) return null;
  const timeMs = new Date(latest.Date != null ? latest.Date : latest.date).getTime();
  if (isNaN(timeMs)) return null;
  const setting = (data && data.setting) || {};
  const heatBelow = Number(setting.hot_buttom);
  const coolAbove = Number(setting.cool_up);
  if (!isFinite(heatBelow) || !isFinite(coolAbove)) return null;
  return { temperature, timeMs, heatBelow, coolAbove };
};

// The latest room temperature with its thresholds, or null
// ("unknown") when the feed is unset, unreadable, or stale.
export const fetchTatamiTemperature_ = (now) => {
  const url = optionalProperty_('PRESENCE_TEMP_URL');
  if (!url) return null;
  let text;
  try {
    const res = meteredFetch_(url, { muteHttpExceptions: true, method: 'get' });
    if (res.getResponseCode() !== 200) return null;
    text = res.getContentText();
  } catch (err) {
    return null;
  }
  const parsed = parseTemperatureFeed_(text);
  if (!parsed) return null;
  const ageSec = Math.round((now.getTime() - parsed.timeMs) / 1000);
  if (ageSec < -60 || ageSec > PRESENCE_TEMP_MAX_AGE_SEC_) return null;
  return {
    temperature: parsed.temperature,
    heatBelow: parsed.heatBelow,
    coolAbove: parsed.coolAbove,
    ageSec,
  };
};

// 'heat' at or below the heat threshold, 'cool' at or above the
// cool threshold, null in between (the sheet's start conditions).
export const decideTatamiAcMode_ = (temperature, thresholds) => {
  if (typeof temperature !== 'number' || !isFinite(temperature)) return null;
  if (!thresholds) return null;
  if (temperature <= thresholds.heatBelow) return 'heat';
  if (temperature >= thresholds.coolAbove) return 'cool';
  return null;
};

export const tatamiAcCommand_ = (mode) =>
  optionalProperty_(mode === 'heat' ? 'PRESENCE_TATAMI_AC_HEAT_COMMAND' : 'PRESENCE_TATAMI_AC_COOL_COMMAND');

export const loadPresenceState_ = () => {
  try {
    const raw = optionalProperty_(PRESENCE_STATE_KEY_);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (err) {
    return {};
  }
};

export const savePresenceState_ = (state) => {
  const props = PropertiesService.getScriptProperties();
  if (typeof props.setProperty !== 'function') return;
  props.setProperty(PRESENCE_STATE_KEY_, JSON.stringify(state));
};

// Adopt one presence event ({place, action, since}) as the latest:
// the previous latest becomes state.prevEvent, and the event joins
// the bounded log the absence length is derived from. An event
// whose since equals the current latest changes nothing (a repeat
// push of the same state is only a sync refresh). Used by the push
// handler and by the reconciliation read alike.
export const adoptPresenceEvent_ = (state, current) => {
  if (!current || !current.since) return;
  const event = { action: current.action, place: current.place, since: current.since };
  if (state.lastEvent && state.lastEvent.since === event.since) return;
  state.prevEvent = state.lastEvent || null;
  state.lastEvent = event;
  if (!Array.isArray(state.eventLog)) state.eventLog = [];
  const last = state.eventLog[state.eventLog.length - 1];
  if (!last || last.timestamp !== event.since) {
    state.eventLog.push({ timestamp: event.since, place: event.place, action: event.action });
    state.eventLog.sort(
      (a, b) => new Date(a.timestamp).getTime() - new Date(b.timestamp).getTime()
    );
    while (state.eventLog.length > PRESENCE_EVENT_LOG_MAX_) state.eventLog.shift();
  }
};

// The presence snapshot the every-minute check works on: the latest
// pushed state, with its age computed against now. Runs the hourly
// reconciliation read first when the state has not been refreshed
// (by a push or a read) for PRESENCE_FALLBACK_POLL_SEC_. States
// written before pushes existed have a lastEvent but no snapshot;
// it is adopted as the snapshot so nothing is lost in the switch.
// Returns null ("unknown") when no usable state is known. Mutates
// state; the caller saves it.
export const presenceSnapshot_ = (now, state) => {
  if (!state.pushed && state.lastEvent && state.lastEvent.since) {
    state.pushed = {
      present: state.lastEvent.action === 'arrive',
      place: state.lastEvent.place,
      action: state.lastEvent.action,
      since: state.lastEvent.since,
    };
  }
  const nowMs = now.getTime();
  const lastSyncMs = Math.max(state.lastPushMs || 0, state.lastPollMs || 0);
  if (nowMs - lastSyncMs >= PRESENCE_FALLBACK_POLL_SEC_ * 1000) {
    state.lastPollMs = nowMs;
    const fetched = fetchPresence_();
    if (fetched) {
      adoptPresenceEvent_(state, fetched);
      state.pushed = {
        present: fetched.present === true,
        place: fetched.place,
        action: fetched.action,
        since: fetched.since,
      };
    }
  }
  if (!state.pushed || !state.pushed.since) return null;
  const sinceMs = new Date(state.pushed.since).getTime();
  if (isNaN(sinceMs)) return null;
  return {
    present: state.pushed.present === true,
    place: state.pushed.place,
    action: state.pushed.action,
    since: state.pushed.since,
    ageSec: Math.max(0, Math.round((nowMs - sinceMs) / 1000)),
  };
};

// The presence_event push from presence-gas: it carries the
// person's resulting latest state after a recorded write (an
// append, a dedupe, or a flicker cancellation — the push always
// mirrors what a read would return). Only the push token is
// checked; the handler never fires anything itself, it only updates
// the local state the every-minute check already acts on. Events
// for other persons are acknowledged and ignored: only
// PRESENCE_PERSON is tracked here.
export const handlePresencePush_ = (body, now = new Date()) => {
  const expected = optionalProperty_('PRESENCE_PUSH_TOKEN');
  if (!expected || !body || body.push_token !== expected) {
    return { ok: false, status: 401, error: 'push token invalid' };
  }
  if (body.person !== presencePerson_()) {
    return { ok: true, ignored: true };
  }
  const place = typeof body.place === 'string' ? body.place.trim() : '';
  const action = body.event_action;
  const sinceMs = new Date(body.at).getTime();
  if (!place || (action !== 'arrive' && action !== 'leave') || isNaN(sinceMs)) {
    return { ok: false, error: 'invalid presence event' };
  }
  const since = new Date(sinceMs).toISOString();
  const state = loadPresenceState_();
  adoptPresenceEvent_(state, { place, action, since });
  state.pushed = { present: action === 'arrive', place, action, since };
  state.lastPushMs = Math.max(state.lastPushMs || 0, now.getTime());
  savePresenceState_(state);
  return { ok: true };
};

// One presence check. Returns a small status object for logging and
// tests; fires at most one speech and one off run per event. Never
// throws: any failure reads as "unknown" and changes nothing.
export const processPresence_ = (now) => {
  const state = loadPresenceState_();
  const presence = presenceSnapshot_(now, state);
  if (!presence) {
    // Save anyway: the snapshot may have recorded a reconciliation
    // attempt, and re-reading every minute while presence-gas is
    // unreachable would defeat the fallback interval.
    savePresenceState_(state);
    return { ok: false, reason: 'unknown' };
  }

  const result = { ok: true, action: presence.action, place: presence.place, fired: [] };

  if (shouldHandleLeave_(presence, state.handledLeaveSince)) {
    const commands = tatamiOffCommands_();
    if (commands.length === 0) {
      // Not configured yet: leave the event unhandled so it can
      // still fire if the commands are set within the window.
      Logger.log('[presence] leave seen but PRESENCE_TATAMI_OFF_COMMANDS is not set');
      result.skipped = 'off commands not configured';
    } else {
      fireCells_(now, commands);
      state.handledLeaveSince = presence.since;
      result.fired.push('tatami-off');
    }
  }

  // The arrival checks that do not need the events list come first,
  // so the list is only fetched for a plausible fresh arrival.
  const arrivalWindow =
    presence.present === true &&
    presence.place === 'home' &&
    presence.action === 'arrive' &&
    presence.ageSec >= PRESENCE_ARRIVE_DELAY_SEC_ &&
    presence.ageSec <= PRESENCE_ARRIVE_MAX_AGE_SEC_;
  const arrivalPlausible = arrivalWindow && state.notifiedArriveSince !== presence.since;
  if (arrivalPlausible) {
    let absenceSec = absenceSecondsFromEvents_(state.eventLog, presence.since);
    if (absenceSec == null) {
      absenceSec = absenceSecondsFromEvents_(fetchPresenceEvents_(), presence.since);
    }
    if (absenceSec == null) {
      absenceSec = absenceSecondsFromState_(state, presence);
    }
    result.absenceSec = absenceSec;
    if (shouldNotifyArrive_(presence, absenceSec, state.notifiedArriveSince)) {
      const speechPath = presenceSpeechPath_();
      if (!speechPath) {
        Logger.log('[presence] arrival seen but no speech path is set');
        result.skipped = 'speech path not configured';
      } else {
        // The text is URL-encoded here: raw Japanese in the command
        // URL is silently swallowed by the speaker (known trap).
        const command =
          speechPath + encodeURIComponent(speakableText_(PRESENCE_ARRIVE_MESSAGE_));
        fireCells_(now, [command]);
        state.notifiedArriveSince = presence.since;
        result.fired.push('arrive-speech');
      }
    }
  }

  // Case 2 (tatami air conditioner) shares the arrival window but
  // not the absence condition, and keeps its own handled marker so
  // the speech and the air conditioner are decided independently.
  // An unreadable temperature leaves the arrival undecided, so a
  // later check inside the window can still act on it.
  if (arrivalWindow && state.acArriveSince !== presence.since) {
    const reading = fetchTatamiTemperature_(now);
    if (!reading) {
      result.ac = 'temperature unknown';
    } else {
      const mode = decideTatamiAcMode_(reading.temperature, reading);
      result.acTemperature = reading.temperature;
      result.acMode = mode;
      if (!mode) {
        state.acArriveSince = presence.since; // comfortable: decided
      } else {
        const command = tatamiAcCommand_(mode);
        if (!command) {
          Logger.log('[presence] arrival AC ' + mode + ' command is not set');
          result.ac = 'ac command not configured';
        } else {
          fireCells_(now, [command]);
          state.acArriveSince = presence.since;
          result.fired.push(mode === 'heat' ? 'tatami-ac-heat' : 'tatami-ac-cool');
        }
      }
    }
  }

  // Homecoming announcement judgement (see the section below). It
  // shares this check's presence read and state, and keeps its own
  // sub-state; a failure here must not disturb the cases above.
  try {
    result.homecoming = processHomecoming_(now, presence, state);
  } catch (err) {
    Logger.log('[homecoming] check failed: ' + (err && err.message));
  }

  savePresenceState_(state);
  return result;
};

// --- Homecoming announcement ---
// When the person leaves work in the evening and is really heading
// home, the living-room (Nest) speaker tells the family once:
// "パパがもうすぐ帰ってきます". The hard part is telling a real
// departure from the frequent daytime walks (temporary leaves from
// work), so the judgement is staged:
//
//   - Only a work leave at/after the evening gate (16:30 JST) on a
//     day the person was seen arriving at work becomes a candidate.
//   - The candidate matures 60 minutes later; if the latest event
//     has moved on by then (back at work = it was a walk, arrived
//     home = no need), the candidate is cancelled instead.
//   - At maturation the calendar digest (calendar-gas) is read once:
//     daytime commitments running past the leave hold the
//     announcement until they end; an evening plan shifts it to
//     the plan's end + 30 minutes; a shifted time past the 22:30
//     JST cutoff cancels it for the day.
//   - At most one announcement per day. Any unreadable input
//     (presence or calendar) counts as "unknown" and nothing fires.
//
// The family-at-home check from the original design is deliberately
// absent: the wife's presence is not recorded anywhere, so it cannot
// be judged (the owner decided this). When nobody is home the
// announcement simply plays to an empty room.
//
// Observation phase: with HOMECOMING_DRY_RUN set, the judgement runs
// in full and every step (candidate, digest, would-be announcement,
// cancellation) is appended to a bounded history in the presence
// state and logged, but nothing is ever spoken. Decisions live in
// state.homecoming: { lastWorkArriveSince, candidate, announcedDate,
// observedLeaveSince, history }.

export const HOMECOMING_MESSAGE_ = 'パパがもうすぐ帰ってきます';
// Evening gate in JST minutes of day: a work leave earlier than
// this is daytime behaviour (walks, errands), never a candidate.
export const HOMECOMING_GATE_MINUTES_ = 16 * 60 + 30;
// A candidate matures this long after the leave: walks are back by
// then, a real commute is still on the way. The delay also sets
// the announcement's lead time: the commute takes about 90
// minutes, so maturing at 60 minutes announces roughly 30
// minutes before arrival (at 20 minutes the first live
// announcement came about an hour early; tuned on 2026-12-01).
export const HOMECOMING_CONFIRM_SEC_ = 60 * 60;
// After an evening plan ends, wait this long before announcing.
export const HOMECOMING_NIGHT_BUFFER_SEC_ = 30 * 60;
// Never announce at/after this JST time (the family is asleep).
export const HOMECOMING_CUTOFF_MINUTES_ = 22 * 60 + 30;
// A candidate older than this is stale news; drop it silently.
export const HOMECOMING_MAX_CANDIDATE_AGE_SEC_ = 3 * 60 * 60;
// Observation history covers long work leaves from this JST time.
export const HOMECOMING_OBSERVE_FROM_MINUTES_ = 15 * 60;
const HOMECOMING_HISTORY_MAX_ = 40;

export const homecomingDryRun_ = () => {
  const value = optionalProperty_('HOMECOMING_DRY_RUN').toLowerCase();
  return value === '1' || value === 'true';
};

// JST wall-clock parts of a Date. Asia/Tokyo is UTC+9 year-round,
// so this is exact in any runtime timezone (tests included).
export const jstParts_ = (date) => {
  const t = new Date(date.getTime() + 9 * 60 * 60 * 1000);
  const pad = (n) => String(n).padStart(2, '0');
  return {
    date: `${t.getUTCFullYear()}-${pad(t.getUTCMonth() + 1)}-${pad(t.getUTCDate())}`,
    minutes: t.getUTCHours() * 60 + t.getUTCMinutes(),
  };
};

// The epoch ms of a JST wall-clock time (minutes into the JST date).
export const jstTimeMs_ = (dateStr, minutes) => {
  const [y, m, d] = dateStr.split('-').map(Number);
  return Date.UTC(y, m - 1, d, 0, minutes - 9 * 60, 0, 0);
};

// The calendar digest for one date, or null ("unknown") when the
// calendar properties are unset, the read fails, or the answer is
// unusable. The digest carries no titles, only booleans and times.
export const fetchCalendarDigest_ = (dateStr) => {
  const base = optionalProperty_('CALENDAR_GAS_URL');
  const token = optionalProperty_('CALENDAR_API_TOKEN');
  if (!base || !token) return null;
  const data = fetchPresenceJson_(presenceUrl_(base, { token, date: dateStr }));
  if (!data || data.ok !== true || typeof data.hasNightPlan !== 'boolean') return null;
  return data;
};

// When to announce for a work leave, as epoch ms, from the digest.
// Null means never for this leave (a night plan ending so late that
// even the shifted time passes the cutoff).
export const homecomingAnnounceMs_ = (leaveMs, dateStr, digest) => {
  let ms = leaveMs + HOMECOMING_CONFIRM_SEC_ * 1000;
  const workEndMs = digest.lastWorkEventEnd
    ? new Date(digest.lastWorkEventEnd).getTime()
    : NaN;
  if (!isNaN(workEndMs) && workEndMs > ms) ms = workEndMs;
  if (digest.hasNightPlan) {
    const nightEndMs = digest.nightPlanEnd
      ? new Date(digest.nightPlanEnd).getTime()
      : NaN;
    if (isNaN(nightEndMs)) return null;
    ms = Math.max(ms, nightEndMs + HOMECOMING_NIGHT_BUFFER_SEC_ * 1000);
  }
  if (ms >= jstTimeMs_(dateStr, HOMECOMING_CUTOFF_MINUTES_)) return null;
  return ms;
};

// One homecoming judgement inside the presence check. Mutates
// state.homecoming; the caller saves the state. Never throws.
export const processHomecoming_ = (now, presence, state) => {
  const result = { announced: false };
  if (!presence || !presence.since) return result;
  const sinceMs = new Date(presence.since).getTime();
  if (isNaN(sinceMs)) return result;

  const hc =
    state.homecoming && typeof state.homecoming === 'object'
      ? state.homecoming
      : {};
  state.homecoming = hc;
  if (!Array.isArray(hc.history)) hc.history = [];
  const record = (entry) => {
    hc.history.push(entry);
    while (hc.history.length > HOMECOMING_HISTORY_MAX_) hc.history.shift();
    Logger.log('[homecoming] ' + JSON.stringify(entry));
  };

  const parts = jstParts_(new Date(sinceMs));
  const isWorkLeave =
    presence.place === 'work' && presence.action === 'leave' && presence.present === false;

  if (presence.place === 'work' && presence.action === 'arrive') {
    hc.lastWorkArriveSince = presence.since;
  }

  // The latest event moved on: an open candidate is cancelled (a
  // work arrival means it was a walk; anything else ends the trip
  // this candidate was about).
  if (hc.candidate && !(isWorkLeave && hc.candidate.leaveSince === presence.since)) {
    record({
      type: 'cancelled',
      leaveSince: hc.candidate.leaveSince,
      reason: `${presence.place}/${presence.action}`,
      at: now.toISOString(),
    });
    hc.candidate = null;
  }

  if (!isWorkLeave) return result;

  // Observation: one history entry per long work leave in the
  // evening hours, candidate or not, so the gate can be tuned from
  // real data after the fact.
  if (
    presence.ageSec >= HOMECOMING_CONFIRM_SEC_ &&
    parts.minutes >= HOMECOMING_OBSERVE_FROM_MINUTES_ &&
    hc.observedLeaveSince !== presence.since
  ) {
    hc.observedLeaveSince = presence.since;
    record({
      type: 'leave-observed',
      leaveSince: presence.since,
      gatePassed: parts.minutes >= HOMECOMING_GATE_MINUTES_,
      at: now.toISOString(),
    });
  }

  if (!hc.candidate && hc.announcedDate !== parts.date) {
    const arrivedToday =
      !!hc.lastWorkArriveSince &&
      jstParts_(new Date(hc.lastWorkArriveSince)).date === parts.date;
    if (arrivedToday && parts.minutes >= HOMECOMING_GATE_MINUTES_) {
      hc.candidate = { leaveSince: presence.since, leaveMs: sinceMs, date: parts.date };
      record({ type: 'candidate', leaveSince: presence.since, at: now.toISOString() });
    }
  }
  if (!hc.candidate) return result;
  const candidate = hc.candidate;

  // A candidate with a decided announcement time lives until that
  // time (plus a grace for the every-minute check to land); one
  // still waiting for its digest expires after the maximum age.
  const deadline =
    candidate.announceMs != null
      ? candidate.announceMs + HOMECOMING_CONFIRM_SEC_ * 1000
      : candidate.leaveMs + HOMECOMING_MAX_CANDIDATE_AGE_SEC_ * 1000;
  if (now.getTime() > deadline) {
    record({ type: 'expired', leaveSince: candidate.leaveSince, at: now.toISOString() });
    hc.candidate = null;
    return result;
  }

  // Read the digest once, when the candidate matures, so the answer
  // reflects the calendar as it stands then. An unreadable digest
  // just waits for the next check.
  if (!candidate.digestChecked) {
    if (now.getTime() - candidate.leaveMs < HOMECOMING_CONFIRM_SEC_ * 1000) {
      return result;
    }
    const digest = fetchCalendarDigest_(candidate.date);
    if (!digest) {
      result.waiting = 'calendar unknown';
      return result;
    }
    candidate.digestChecked = true;
    candidate.hasNightPlan = digest.hasNightPlan;
    candidate.announceMs = homecomingAnnounceMs_(candidate.leaveMs, candidate.date, digest);
    record({
      type: 'digest',
      leaveSince: candidate.leaveSince,
      hasNightPlan: digest.hasNightPlan,
      nightPlanEnd: digest.nightPlanEnd || null,
      lastWorkEventEnd: digest.lastWorkEventEnd || null,
      announceMs: candidate.announceMs,
      at: now.toISOString(),
    });
    if (candidate.announceMs == null) {
      hc.candidate = null;
      return result;
    }
  }

  if (now.getTime() < candidate.announceMs) return result;

  const dryRun = homecomingDryRun_();
  if (!dryRun) {
    const speechPath = optionalProperty_('HOMECOMING_SPEECH_PATH');
    if (!speechPath) {
      // Not configured yet: stay undecided so setting the path
      // within the candidate window can still announce.
      Logger.log('[homecoming] announcement due but HOMECOMING_SPEECH_PATH is not set');
      result.skipped = 'speech path not configured';
      return result;
    }
    const command =
      speechPath + encodeURIComponent(speakableText_(HOMECOMING_MESSAGE_));
    fireCells_(now, [command]);
  }
  record({
    type: 'announce',
    leaveSince: candidate.leaveSince,
    hasNightPlan: !!candidate.hasNightPlan,
    dryRun,
    at: now.toISOString(),
  });
  hc.announcedDate = candidate.date;
  hc.candidate = null;
  result.announced = true;
  result.dryRun = dryRun;
  return result;
};

// Standalone entry point for a dedicated time-driven trigger (for
// example every 5 minutes). myFunction also runs the same check
// every minute; the handled markers keep either path from firing
// an event twice.
export const checkPresence = () => {
  try { return checkPresence_(); } finally { flushUrlFetchCountOnExit_(); }
};
const checkPresence_ = () => processPresence_(new Date());

// Runs every minute from the time-driven trigger. The function name is
// kept from the old version so the existing trigger keeps working.
export const myFunction = () => {
  try { return myFunction_(); } finally { flushUrlFetchCountOnExit_(); }
};
const myFunction_ = () => {
  const sheet = getAlarmSheet_();
  const values = sheet.getDataRange().getValues();
  const now = new Date();
  const deleteRows = [];

  values.forEach((row, i) => {
    const cells = row
      .slice(1)
      .map((c) => String(c == null ? '' : c).trim())
      .filter((c) => c.length > 0);
    const target = normalizeCellDate_(row[0], now);
    if (!target && cells.length === 0) {
      return; // blank row: leave it alone
    }
    if (!target) {
      deleteRows.push(i + 1); // a row we cannot read: clean it up
      return;
    }
    const kind = classify_(target, now);
    if (kind === 'keep') return;

    if (kind === 'fire') {
      fireCells_(target, cells);
    }
    deleteRows.push(i + 1);
  });

  // Delete from the bottom up so row numbers do not shift.
  deleteRows
    .sort((a, b) => b - a)
    .forEach((rowNumber) => sheet.deleteRow(rowNumber));

  processRules_(now);

  // Presence automations (welcome-home speech, tatami power off).
  // A presence failure must never break the alarms above.
  try {
    processPresence_(now);
  } catch (err) {
    Logger.log('[presence] check failed: ' + (err && err.message));
  }
};

export { meteredFetch_, meteredFetchAll_, recordUrlFetch_, urlFetchPacificDate_, urlFetchStats_, flushUrlFetchCount_, flushUrlFetchCountOnExit_ };

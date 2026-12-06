import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  buildSpeechText_,
  classify_,
  defaultSpeechCommand_,
  doGet,
  doPost,
  fireCells_,
  getAlarmSheet_,
  isDryRun_,
  myFunction,
  parseDateKey_,
  parseExceptionDates_,
  parseExceptionsInput_,
  parseTarget_,
  parseTimeOfDay_,
  parseWeekdays_,
  processRules_,
  rulesSheetName_,
  shareSheetName_,
  sheetPrefix_,
  spreadsheet_,
  toUrl_,
} from "../src/Code.js";

// ---- Mocks for Google Apps Script globals ----
let sheetValues;
let appended;
let deletedRows;
let rangeSets;
let rangeClears;
let fetched;
let fetchedOptions;
let outputContent;
let outputMime;

const mockSheet = {
  getDataRange: vi.fn(() => ({ getValues: vi.fn(() => sheetValues) })),
  appendRow: vi.fn((row) => appended.push(row)),
  deleteRow: vi.fn((n) => deletedRows.push(n)),
  getRange: vi.fn(() => ({
    clearContent: vi.fn(() => rangeClears.push(1)),
    setValues: vi.fn((v) => rangeSets.push(v)),
  })),
};

global.SpreadsheetApp = {
  getActiveSheet: vi.fn(() => mockSheet),
  getActiveSpreadsheet: vi.fn(() => mockSpreadsheet),
  openById: vi.fn(() => mockSpreadsheet),
};

// ---- Share session mocks (mirror the health-gas test stubs) ----
let uuidCounter = 0;
let shareValues;
let shareSheetExists;
let shareInserted;

const mockShareSheet = {
  getDataRange: vi.fn(() => ({ getValues: vi.fn(() => shareValues) })),
  appendRow: vi.fn((row) => shareValues.push([...row])),
  getRange: vi.fn((row, col) => ({
    setValue: vi.fn((value) => {
      shareValues[row - 1][col - 1] = value;
    }),
  })),
};

let rulesValues;
let rulesSheetExists;
let rulesFormats;

const mockRulesSheet = {
  getDataRange: vi.fn(() => ({ getValues: vi.fn(() => rulesValues) })),
  appendRow: vi.fn((row) => rulesValues.push([...row])),
  deleteRow: vi.fn((n) => rulesValues.splice(n - 1, 1)),
  getLastRow: vi.fn(() => rulesValues.length),
  insertColumnBefore: vi.fn((col) => {
    rulesValues.forEach((row) => row.splice(col - 1, 0, ""));
  }),
  getRange: vi.fn((row, col) => ({
    setNumberFormat: vi.fn((format) => {
      rulesFormats.push([row, col, format]);
    }),
    setValue: vi.fn((value) => {
      rulesValues[row - 1][col - 1] = value;
    }),
  })),
};

let ownerValues;
let ownerSheetExists;

const mockOwnerSheet = {
  getDataRange: vi.fn(() => ({ getValues: vi.fn(() => ownerValues) })),
  appendRow: vi.fn((row) => ownerValues.push([...row])),
  getRange: vi.fn((row, col) => ({
    setValue: vi.fn((value) => {
      ownerValues[row - 1][col - 1] = value;
    }),
  })),
};

const mockSpreadsheet = {
  getActiveSheet: vi.fn(() => mockSheet),
  getSheetByName: vi.fn((name) => {
    if (name === "share_sessions") return shareSheetExists ? mockShareSheet : null;
    if (name === "owner_sessions") return ownerSheetExists ? mockOwnerSheet : null;
    if (name === "rules") return rulesSheetExists ? mockRulesSheet : null;
    return null;
  }),
  insertSheet: vi.fn((name) => {
    if (name === "rules") {
      rulesSheetExists = true;
      return mockRulesSheet;
    }
    if (name === "owner_sessions") {
      ownerSheetExists = true;
      return mockOwnerSheet;
    }
    shareSheetExists = true;
    shareInserted += 1;
    return mockShareSheet;
  }),
};

global.Utilities = {
  DigestAlgorithm: { SHA_256: "SHA_256" },
  computeDigest: vi.fn((algo, str) =>
    Array.from({ length: 32 }, (_, i) => String(str).charCodeAt(i % String(str).length) % 128)
  ),
  getUuid: vi.fn(
    () => `00000000-0000-4000-8000-${String(++uuidCounter).padStart(12, "0")}`
  ),
};

const shareHashOf = (token) =>
  Array.from({ length: 32 }, (_, i) => token.charCodeAt(i % token.length) % 128)
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("");
global.ContentService = {
  createTextOutput: vi.fn(() => ({
    setMimeType: vi.fn((m) => {
      outputMime = m;
    }),
    setContent: vi.fn((c) => {
      outputContent = c;
    }),
  })),
  MimeType: { JSON: "JSON", JAVASCRIPT: "JAVASCRIPT" },
};
global.LockService = {
  getScriptLock: vi.fn(() => ({ waitLock: vi.fn(), releaseLock: vi.fn() })),
};
let tokenInfo;
global.UrlFetchApp = {
  fetch: vi.fn((url, options) => {
    if (String(url).startsWith("https://oauth2.googleapis.com/tokeninfo")) {
      return {
        getResponseCode: () => tokenInfo.code,
        getContentText: () => JSON.stringify(tokenInfo.payload),
      };
    }
    fetched.push(url);
    fetchedOptions.push(options);
    return { getResponseCode: () => 200, getContentText: () => "OK" };
  }),
};
global.Logger = { log: vi.fn() };
global.PropertiesService = {
  getScriptProperties: vi.fn(() => ({
    getProperty: vi.fn(
      (name) =>
        ({
          API_BASE_URL: "http://home-api.example",
          DEFAULT_SPEECH_PATH: "/speak/-h/192.0.2.1/-v/60/-s/",
          AVAILABLE_GMAILS: "owner@example.com",
          GOOGLE_OAUTH_CLIENT_ID: "dummy-client-id",
          HOME_API_TOKEN: "dummy-home-api-token",
          SYNC_TOKEN: "test-sync-token",
        })[name] || null
    ),
  })),
};

beforeEach(() => {
  sheetValues = [];
  appended = [];
  deletedRows = [];
  rangeSets = [];
  rangeClears = [];
  fetched = [];
  fetchedOptions = [];
  outputContent = null;
  outputMime = null;
  uuidCounter = 0;
  shareSheetExists = true;
  shareInserted = 0;
  shareValues = [
    ["token_hash", "issued_at", "expires_at", "revoked_at", "access_count", "last_accessed_at"],
  ];
  ownerSheetExists = true;
  ownerValues = [
    ["token_hash", "issued_at", "expires_at", "revoked_at", "access_count", "last_accessed_at"],
  ];
  rulesSheetExists = true;
  rulesValues = [["id", "time", "weekdays", "until", "last_fired", "exceptions", "commands"]];
  rulesFormats = [];
  tokenInfo = {
    code: 200,
    payload: {
      iss: "https://accounts.google.com",
      aud: "dummy-client-id",
      exp: String(Math.floor(Date.now() / 1000) + 3600),
      email_verified: "true",
      email: "owner@example.com",
    },
  };
  vi.clearAllMocks();
});

const ev = (parameter, parameters) => ({ parameter, parameters: parameters || {} });
const resultJson = () => JSON.parse(outputContent);

describe("parseTarget_", () => {
  const now = new Date(2026, 10, 2, 1, 0, 0);
  it("reads HH:MM as today", () => {
    expect(parseTarget_("04:50", now)).toEqual(new Date(2026, 10, 2, 4, 50, 0));
  });
  it("reads H:MM:SS as today with seconds", () => {
    expect(parseTarget_("4:50:30", now)).toEqual(new Date(2026, 10, 2, 4, 50, 30));
  });
  it("reads YYYYMMDD-HH:MM", () => {
    expect(parseTarget_("20270109-10:25", now)).toEqual(new Date(2027, 0, 9, 10, 25, 0));
  });
  it("rejects impossible dates and times", () => {
    expect(parseTarget_("20270230-10:00", now)).toBeNull();
    expect(parseTarget_("25:00", now)).toBeNull();
    expect(parseTarget_("04:60", now)).toBeNull();
    expect(parseTarget_("tomorrow", now)).toBeNull();
    expect(parseTarget_("", now)).toBeNull();
  });
});

describe("speech helpers", () => {
  it("builds the legacy speech text", () => {
    expect(buildSpeechText_(new Date(2026, 10, 2, 7, 30), "おはよう")).toBe(
      "7時30分です。おはよう"
    );
    expect(buildSpeechText_(new Date(2026, 10, 2, 13, 0), "昼です")).toBe(
      "1時ちょうどです。昼です"
    );
  });
  it("nudges instead when the text is empty", () => {
    expect(buildSpeechText_(new Date(2026, 10, 2, 7, 30), "")).toBe(
      "7時30分です。時間ですよ。時間ですよ。そろそろ時間ですよ。"
    );
  });
  it("builds the default speech command", () => {
    const cmd = defaultSpeechCommand_(new Date(2026, 10, 2, 7, 30), "おはよう");
    expect(cmd.startsWith("/speak/-h/192.0.2.1/-v/60/-s/")).toBe(true);
    expect(decodeURIComponent(cmd.split("/-s/")[1])).toBe("7時30分です。おはよう");
  });
});



describe("doGet (anonymous registration removed)", () => {
  it("refuses a command registration and writes nothing", () => {
    const e = ev({ time: "29990101-04:50", cmd: "/hue/lights/off" }, { cmd: ["/hue/lights/off"] });
    doGet(e);
    expect(resultJson().ok).toBe(false);
    expect(resultJson().error).toContain("disabled");
    expect(appended).toHaveLength(0);
    expect(rangeSets).toHaveLength(0);
  });
  it("refuses a legacy text registration and writes nothing", () => {
    doGet(ev({ time: "29990101-04:50", text: "おはよう" }));
    expect(resultJson().ok).toBe(false);
    expect(appended).toHaveLength(0);
  });
  it("refuses even a bare request", () => {
    doGet(ev({}));
    expect(resultJson().ok).toBe(false);
    expect(appended).toHaveLength(0);
  });
});

describe("classify_ and toUrl_", () => {
  const now = new Date(2026, 10, 2, 4, 50, 0);
  it("classifies by the 1 minute window", () => {
    expect(classify_(new Date(2026, 10, 2, 4, 50, 30), now)).toBe("fire");
    expect(classify_(new Date(2026, 10, 2, 4, 49, 30), now)).toBe("fire");
    expect(classify_(new Date(2026, 10, 2, 4, 48, 0), now)).toBe("cleanup");
    expect(classify_(new Date(2026, 10, 2, 4, 52, 0), now)).toBe("keep");
  });
  it("maps commands to URLs", () => {
    expect(toUrl_("/hue/lights/off")).toBe("http://home-api.example/hue/lights/off");
    expect(toUrl_("https://example.com/x")).toBe("https://example.com/x");
    expect(toUrl_("おはよう")).toBeNull();
  });
  it("maps the space form to the same URL as the path form", () => {
    expect(toUrl_("switchbot-command -d X -c turnOff")).toBe(
      "http://home-api.example/switchbot-command/-d/X/-c/turnOff"
    );
    expect(toUrl_("hue lights off")).toBe("http://home-api.example/hue/lights/off");
  });
  it("does not mistake speech text for a space-form command", () => {
    expect(toUrl_("おはよう ございます")).toBeNull();
    expect(toUrl_("test")).toBeNull();
  });
});

describe("myFunction", () => {
  it("fires a due row's commands in order and deletes the row", () => {
    sheetValues = [[new Date(), "/hue/lights/off", "/switchbot-command/-d/X/-c/turnOff"]];
    myFunction();
    expect(fetched).toEqual([
      "http://home-api.example/hue/lights/off",
      "http://home-api.example/switchbot-command/-d/X/-c/turnOff",
    ]);
    expect(fetchedOptions.map((o) => o && o.headers)).toEqual([
      { "X-Api-Token": "dummy-home-api-token" },
      { "X-Api-Token": "dummy-home-api-token" },
    ]);
    expect(deletedRows).toEqual([1]);
  });
  it("fires a full external URL without the home API token header", () => {
    sheetValues = [[new Date(), "https://example.com/hook"]];
    myFunction();
    expect(fetched).toEqual(["https://example.com/hook"]);
    expect(fetchedOptions[0].headers).toBeUndefined();
    expect(deletedRows).toEqual([1]);
  });
  it("deletes an overdue row without firing", () => {
    sheetValues = [[new Date(Date.now() - 10 * 60 * 1000), "/hue/lights/off"]];
    myFunction();
    expect(fetched).toEqual([]);
    expect(deletedRows).toEqual([1]);
  });
  it("keeps a future row", () => {
    sheetValues = [[new Date(Date.now() + 10 * 60 * 1000), "/hue/lights/off"]];
    myFunction();
    expect(fetched).toEqual([]);
    expect(deletedRows).toEqual([]);
  });
  it("speaks a legacy [time, text] row with the default speech command", () => {
    const timeOnly = new Date();
    timeOnly.setFullYear(1899); // Sheets returns time-only cells like this
    sheetValues = [[timeOnly, "おはよう"]];
    myFunction();
    expect(fetched).toHaveLength(1);
    expect(fetched[0]).toContain("http://home-api.example/speak/-h/192.0.2.1/");
    expect(deletedRows).toEqual([1]);
  });
  it("handles mixed rows and deletes from the bottom up", () => {
    const due = new Date();
    const overdue = new Date(Date.now() - 30 * 60 * 1000);
    const future = new Date(Date.now() + 30 * 60 * 1000);
    sheetValues = [
      [overdue, "/a"],
      [future, "/b"],
      [due, "/c"],
    ];
    myFunction();
    expect(fetched).toEqual(["http://home-api.example/c"]);
    expect(deletedRows).toEqual([3, 1]);
  });
});

describe("doPost", () => {
  const post = (body) => doPost({ postData: { contents: JSON.stringify(body) } });
  const auth = { idToken: "dummy-token" };

  it("rejects a request without a valid token", () => {
    post({ action: "list" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
  });

  it("rejects an email that is not allowed", () => {
    tokenInfo.payload.email = "someone-else@example.com";
    post({ ...auth, action: "list" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(403);
  });

  it("rejects an expired token", () => {
    tokenInfo.payload.exp = String(Math.floor(Date.now() / 1000) - 60);
    post({ ...auth, action: "list" });
    expect(resultJson().ok).toBe(false);
  });

  it("lists the registered alarms, oldest first", () => {
    sheetValues = [
      [new Date(2999, 0, 1, 7, 30, 0), "/hue/lights/off"],
      [new Date(2999, 0, 1, 4, 50, 0), "/speak/x"],
      ["", ""],
    ];
    post({ ...auth, action: "list" });
    expect(resultJson()).toEqual({
      ok: true,
      alarms: [
        { time: "29990101-04:50", commands: ["/speak/x"] },
        { time: "29990101-07:30", commands: ["/hue/lights/off"] },
      ],
    });
  });

  it("registers an alarm with explicit commands", () => {
    post({ ...auth, action: "set", time: "29990101-04:50", commands: ["/a", " /b "] });
    expect(resultJson()).toEqual({ ok: true, time: "29990101-04:50", commands: 2 });
    expect(appended).toHaveLength(1);
    expect(appended[0].slice(1)).toEqual(["/a", "/b"]);
  });

  it("registers a speech alarm from text, or a time announcement without", () => {
    post({ ...auth, action: "set", time: "29990101-04:50", text: "おはよう" });
    expect(resultJson().ok).toBe(true);
    expect(decodeURIComponent(appended[0][1].split("/-s/")[1])).toBe("4時50分です。おはよう");
    post({ ...auth, action: "set", time: "29990101-05:00" });
    expect(resultJson().ok).toBe(true);
    expect(decodeURIComponent(appended[1][1].split("/-s/")[1])).toBe(
      "5時ちょうどです。時間ですよ。時間ですよ。そろそろ時間ですよ。"
    );
  });

  it("rejects a past time, too many commands, and unknown actions", () => {
    post({ ...auth, action: "set", time: "20200101-04:50", commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    const cmds = Array.from({ length: 11 }, (_, i) => `/c${i}`);
    post({ ...auth, action: "set", time: "29990101-04:50", commands: cmds });
    expect(resultJson().ok).toBe(false);
    post({ ...auth, action: "bogus" });
    expect(resultJson().ok).toBe(false);
    expect(appended).toHaveLength(0);
  });

  it("deletes the alarm for the given minute", () => {
    sheetValues = [
      [new Date(2999, 0, 1, 4, 50, 0), "/a"],
      [new Date(2999, 0, 1, 7, 30, 0), "/b"],
    ];
    post({ ...auth, action: "delete", time: "29990101-07:30" });
    expect(resultJson()).toEqual({ ok: true, deleted: 1 });
    expect(deletedRows).toEqual([2]);
    post({ ...auth, action: "delete", time: "29990101-09:00" });
    expect(resultJson()).toEqual({ ok: true, deleted: 0 });
  });

  it("rejects invalid JSON", () => {
    doPost({ postData: { contents: "not json" } });
    expect(resultJson().ok).toBe(false);
  });
});

describe("doPost share sessions", () => {
  const post = (body) => doPost({ postData: { contents: JSON.stringify(body) } });
  const auth = { idToken: "dummy-token" };
  const issueToken = () => {
    post({ ...auth, action: "issue_share" });
    return resultJson().share_token;
  };

  it("requires an ID token to issue a share session", () => {
    post({ action: "issue_share" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
    expect(shareValues).toHaveLength(1);
  });

  it("issues a 30-day share session and stores only its hash", () => {
    const before = Date.now();
    post({ ...auth, action: "issue_share" });
    const result = resultJson();
    expect(result.ok).toBe(true);
    expect(result.ttl_seconds).toBe(30 * 24 * 60 * 60);
    expect(result.share_token).toMatch(/^[0-9a-f]{64}$/);
    expect(Date.parse(result.expires_at) - before).toBeGreaterThan(29 * 24 * 60 * 60 * 1000);
    expect(Date.parse(result.expires_at) - before).toBeLessThanOrEqual(
      30 * 24 * 60 * 60 * 1000 + 5000
    );
    expect(shareValues).toHaveLength(2);
    expect(shareValues[1][0]).toBe(shareHashOf(result.share_token));
    expect(shareValues[1][0]).not.toBe(result.share_token);
    expect(shareValues[1][4]).toBe(0);
  });

  it("creates the share sheet with headers when it does not exist yet", () => {
    shareValues = [];
    shareSheetExists = false;
    post({ ...auth, action: "issue_share" });
    expect(resultJson().ok).toBe(true);
    expect(shareInserted).toBe(1);
    expect(shareValues[0]).toEqual([
      "token_hash",
      "issued_at",
      "expires_at",
      "revoked_at",
      "access_count",
      "last_accessed_at",
    ]);
    expect(shareValues).toHaveLength(2);
  });

  it("revokes the previous session when a new one is issued", () => {
    const first = issueToken();
    const second = issueToken();
    expect(first).not.toBe(second);
    expect(shareValues[1][3]).not.toBe("");
    expect(shareValues[2][3]).toBe("");
    post({ action: "list", share_token: first });
    expect(resultJson()).toEqual({
      ok: false,
      status: 401,
      error: "share session expired or invalid",
    });
  });

  it("lists alarms with a valid share token and counts the access", () => {
    const token = issueToken();
    sheetValues = [[new Date(2999, 0, 1, 4, 50, 0), "/speak/x"]];
    post({ action: "list", share_token: token });
    const result = resultJson();
    expect(result.ok).toBe(true);
    expect(result.alarms).toEqual([{ time: "29990101-04:50", commands: ["/speak/x"] }]);
    expect(result._share.expires_at).toBe(shareValues[1][2]);
    expect(shareValues[1][4]).toBe(1);
    expect(shareValues[1][5]).not.toBe("");
  });

  it("lets a share token register and delete alarms (owner-equivalent)", () => {
    const token = issueToken();
    post({ action: "set", share_token: token, time: "29990101-04:50", commands: ["/a"] });
    expect(resultJson().ok).toBe(true);
    expect(appended).toHaveLength(1);
    expect(appended[0].slice(1)).toEqual(["/a"]);
    sheetValues = [[new Date(2999, 0, 1, 4, 50, 0), "/a"]];
    post({ action: "delete", share_token: token, time: "29990101-04:50" });
    expect(resultJson()).toEqual({
      ok: true,
      deleted: 1,
      _share: { expires_at: shareValues[1][2] },
    });
    expect(deletedRows).toEqual([1]);
  });

  it("rejects an expired share token", () => {
    const token = "expired-token";
    shareValues.push([
      shareHashOf(token),
      new Date(Date.now() - 3600_000).toISOString(),
      new Date(Date.now() - 1800_000).toISOString(),
      "",
      0,
      "",
    ]);
    post({ action: "list", share_token: token });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
  });

  it("rejects a revoked share token", () => {
    const token = "revoked-token";
    shareValues.push([
      shareHashOf(token),
      new Date().toISOString(),
      new Date(Date.now() + 1800_000).toISOString(),
      new Date().toISOString(),
      0,
      "",
    ]);
    post({ action: "list", share_token: token });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
  });

  it("rejects an unknown share token", () => {
    post({ action: "list", share_token: "no-such-token" });
    expect(resultJson()).toEqual({
      ok: false,
      status: 401,
      error: "share session expired or invalid",
    });
  });

  it("revokes the active session via the revoke action", () => {
    const token = issueToken();
    post({ ...auth, action: "revoke_share" });
    expect(resultJson()).toEqual({ ok: true, revoked: true });
    post({ action: "list", share_token: token });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
  });

  it("does not let a share token issue more share sessions", () => {
    const token = issueToken();
    post({ action: "issue_share", share_token: token });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
    expect(shareValues).toHaveLength(2);
  });
});

describe("doPost owner sessions", () => {
  const post = (body) => doPost({ postData: { contents: JSON.stringify(body) } });
  const auth = { idToken: "dummy-token" };
  const exchange = () => {
    post({ ...auth, action: "exchange_session" });
    return resultJson();
  };

  it("exchanges a Google ID token for a 30-day owner session", () => {
    const before = Date.now();
    const result = exchange();
    expect(result.ok).toBe(true);
    expect(result.session_token).toMatch(/^[0-9a-f]{64}$/);
    expect(Date.parse(result.expires_at) - before).toBeGreaterThan(29 * 24 * 60 * 60 * 1000);
    expect(ownerValues).toHaveLength(2);
    expect(ownerValues[1][0]).toBe(shareHashOf(result.session_token));
    expect(ownerValues[1][0]).not.toBe(result.session_token);
  });

  it("keeps previous owner sessions valid when a new one is exchanged", () => {
    const first = exchange().session_token;
    const second = exchange().session_token;
    expect(first).not.toBe(second);
    expect(ownerValues).toHaveLength(3);
    expect(ownerValues[1][3]).toBe("");
    expect(ownerValues[2][3]).toBe("");
    post({ action: "list", session_token: first });
    expect(resultJson().ok).toBe(true);
    post({ action: "list", session_token: second });
    expect(resultJson().ok).toBe(true);
  });

  it("rejects the exchange when the ID token is invalid", () => {
    tokenInfo = { code: 400, payload: {} };
    post({ idToken: "bad", action: "exchange_session" });
    expect(resultJson().ok).toBe(false);
  });

  it("lets the owner session list and set alarms", () => {
    const { session_token } = exchange();
    sheetValues = [[new Date(2999, 0, 1, 4, 50, 0), "/speak/x"]];
    post({ action: "list", session_token });
    expect(resultJson().ok).toBe(true);
    post({ action: "set", session_token, time: "29990101-04:50", commands: ["/a"] });
    expect(resultJson().ok).toBe(true);
    expect(ownerValues[1][4]).toBe(2);
  });

  it("rejects an unknown or expired session token", () => {
    post({ action: "list", session_token: "nope" });
    expect(resultJson()).toEqual({
      ok: false,
      status: 401,
      error: "session expired or invalid",
    });
  });

  it("revokes the session on revoke_session (logout)", () => {
    const { session_token } = exchange();
    post({ action: "revoke_session", session_token });
    expect(resultJson()).toEqual({ ok: true, revoked: true });
    expect(ownerValues[1][3]).not.toBe("");
    post({ action: "list", session_token });
    expect(resultJson().ok).toBe(false);
  });

  it("lets an owner session issue and revoke share links", () => {
    const { session_token } = exchange();
    post({ action: "issue_share", session_token });
    expect(resultJson().ok).toBe(true);
    expect(resultJson().share_token).toMatch(/^[0-9a-f]{64}$/);
    post({ action: "revoke_share", session_token });
    expect(resultJson()).toEqual({ ok: true, revoked: true });
  });
});

describe("rule parsing helpers", () => {
  it("parses a time of day", () => {
    expect(parseTimeOfDay_("7:30")).toEqual({ hour: 7, minute: 30 });
    expect(parseTimeOfDay_("07:05:00")).toEqual({ hour: 7, minute: 5 });
    expect(parseTimeOfDay_("24:00")).toBeNull();
    expect(parseTimeOfDay_("7:60")).toBeNull();
    expect(parseTimeOfDay_("abc")).toBeNull();
    expect(parseTimeOfDay_("20261102-07:30")).toBeNull();
  });

  it("parses weekdays, defaulting to every day", () => {
    expect(parseWeekdays_(undefined)).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(parseWeekdays_("")).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(parseWeekdays_([5, 1, 1])).toEqual([1, 5]);
    expect(parseWeekdays_("6,0")).toEqual([0, 6]);
    expect(parseWeekdays_([7])).toBeNull();
    expect(parseWeekdays_(["x"])).toBeNull();
  });

  it("parses until dates in several shapes", () => {
    expect(parseDateKey_(undefined)).toBe("");
    expect(parseDateKey_("20261231")).toBe("20261231");
    expect(parseDateKey_("2026-12-31")).toBe("20261231");
    expect(parseDateKey_(20261231)).toBe("20261231");
    expect(parseDateKey_(new Date(2026, 11, 31))).toBe("20261231");
    expect(parseDateKey_("20260230")).toBeNull();
    expect(parseDateKey_("tomorrow")).toBeNull();
  });
});

describe("exception date parsing", () => {
  it("reads stored cells leniently, dropping entries that are not dates", () => {
    expect(parseExceptionDates_("")).toEqual([]);
    expect(parseExceptionDates_(null)).toEqual([]);
    expect(parseExceptionDates_("20270101,20261225")).toEqual(["20261225", "20270101"]);
    expect(parseExceptionDates_("20261225,not-a-date,20261225")).toEqual(["20261225"]);
    expect(parseExceptionDates_(new Date(2026, 11, 25))).toEqual(["20261225"]);
    expect(parseExceptionDates_(20261225)).toEqual(["20261225"]);
  });

  it("validates API input strictly", () => {
    expect(parseExceptionsInput_(undefined)).toEqual([]);
    expect(parseExceptionsInput_(["2027-01-01", "20261225"])).toEqual(["20261225", "20270101"]);
    expect(parseExceptionsInput_("2026-12-25")).toEqual(["20261225"]);
    expect(parseExceptionsInput_(["2026-02-30"])).toBeNull();
    expect(parseExceptionsInput_([{}])).toBeNull();
  });
});

describe("doPost rules", () => {
  const post = (body) => doPost({ postData: { contents: JSON.stringify(body) } });
  const auth = { idToken: "dummy-token" };

  it("adds, lists, and deletes a rule", () => {
    post({ ...auth, action: "set_rule", time: "07:30", weekdays: [1, 2, 3, 4, 5], commands: ["/a"] });
    const created = resultJson();
    expect(created.ok).toBe(true);
    expect(created.rule.time).toBe("07:30");
    expect(created.rule.weekdays).toEqual([1, 2, 3, 4, 5]);
    expect(created.rule.until).toBeNull();
    expect(created.rule.last_fired).toBeNull();
    expect(rulesValues).toHaveLength(2);

    post({ ...auth, action: "list_rules" });
    expect(resultJson().rules).toEqual([created.rule]);

    post({ ...auth, action: "delete_rule", id: created.rule.id });
    expect(resultJson()).toEqual({ ok: true, deleted: 1 });
    expect(rulesValues).toHaveLength(1);
    post({ ...auth, action: "delete_rule", id: created.rule.id });
    expect(resultJson()).toEqual({ ok: true, deleted: 0 });
  });

  it("reports last_fired for a rule that already fired", () => {
    rulesValues.push(["r9", "19:30", "0,1,2,3,4,5,6", "", "20261102", "", "/a"]);
    post({ ...auth, action: "list_rules" });
    const rules = resultJson().rules;
    expect(rules).toHaveLength(1);
    expect(rules[0].last_fired).toBe("20261102");
  });

  it("turns exclude_weekdays into the active set", () => {
    post({ ...auth, action: "set_rule", time: "06:00", exclude_weekdays: [0, 6], text: "おはよう" });
    expect(resultJson().rule.weekdays).toEqual([1, 2, 3, 4, 5]);
    post({ ...auth, action: "set_rule", time: "06:00", exclude_weekdays: [0, 1, 2, 3, 4, 5, 6] });
    expect(resultJson().ok).toBe(false);
  });

  it("rejects an invalid time, weekdays, and a past until", () => {
    post({ ...auth, action: "set_rule", time: "25:00", commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    post({ ...auth, action: "set_rule", time: "07:00", weekdays: [9], commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    post({ ...auth, action: "set_rule", time: "07:00", until: "20200101", commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    expect(rulesValues).toHaveLength(1);
  });

  it("accepts an until date and reports it", () => {
    post({ ...auth, action: "set_rule", time: "07:00", until: "29991231", commands: ["/a"] });
    expect(resultJson().rule.until).toBe("29991231");
  });

  it("accepts exception dates, stores them, and lists them back", () => {
    post({
      ...auth,
      action: "set_rule",
      time: "07:00",
      weekdays: [1, 2, 3, 4, 5],
      exceptions: ["2027-01-01", "20261225", "2026-12-25"],
      commands: ["/a"],
    });
    const created = resultJson();
    expect(created.ok).toBe(true);
    expect(created.rule.exceptions).toEqual(["20261225", "20270101"]);
    expect(rulesValues[1][5]).toBe("20261225,20270101");
    // The exceptions cell is written as plain text: as a number,
    // Sheets would read "20261225,20270101" back as one float and
    // both dates would be lost.
    expect(rulesFormats).toContainEqual([2, 6, "@"]);
    post({ ...auth, action: "list_rules" });
    expect(resultJson().rules[0].exceptions).toEqual(["20261225", "20270101"]);
  });

  it("rejects an exception date that is not a real date", () => {
    post({ ...auth, action: "set_rule", time: "07:00", exceptions: ["2026-02-30"], commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    expect(rulesValues).toHaveLength(1);
  });

  it("replaces exception dates in place with set_rule_exceptions", () => {
    post({ ...auth, action: "set_rule", time: "07:00", commands: ["/a"] });
    const id = resultJson().rule.id;
    post({ ...auth, action: "set_rule_exceptions", id, exceptions: ["2026-12-25", "2027-01-01"] });
    expect(resultJson().ok).toBe(true);
    expect(resultJson().rule.exceptions).toEqual(["20261225", "20270101"]);
    expect(rulesValues[1][5]).toBe("20261225,20270101");
    expect(rulesFormats).toContainEqual([2, 6, "@"]);
    post({ ...auth, action: "list_rules" });
    expect(resultJson().rules[0].exceptions).toEqual(["20261225", "20270101"]);
    post({ ...auth, action: "set_rule_exceptions", id, exceptions: [] });
    expect(resultJson().rule.exceptions).toEqual([]);
    expect(rulesValues[1][5]).toBe("");
  });

  it("set_rule_exceptions rejects unknown ids and bad dates", () => {
    post({ ...auth, action: "set_rule_exceptions", id: "nope", exceptions: [] });
    expect(resultJson().ok).toBe(false);
    post({ ...auth, action: "set_rule", time: "07:00", commands: ["/a"] });
    const id = resultJson().rule.id;
    post({ ...auth, action: "set_rule_exceptions", id, exceptions: ["not-a-date"] });
    expect(resultJson().ok).toBe(false);
    expect(rulesValues[1][5]).toBe("");
  });

  it("updates a rule in place with update_rule and keeps omitted fields", () => {
    post({
      ...auth, action: "set_rule", time: "07:00", weekdays: [1, 2, 3],
      until: "20261231", exceptions: ["2026-12-25"], commands: ["/a", "/b"],
    });
    const id = resultJson().rule.id;
    post({ ...auth, action: "update_rule", id, time: "08:15" });
    const res = resultJson();
    expect(res.ok).toBe(true);
    expect(res.rule.id).toBe(id);
    expect(res.rule.time).toBe("08:15");
    expect(res.rule.weekdays).toEqual([1, 2, 3]);
    expect(res.rule.until).toBe("20261231");
    expect(res.rule.exceptions).toEqual(["20261225"]);
    expect(res.rule.commands).toEqual(["/a", "/b"]);
    expect(rulesValues[1][1]).toBe("08:15");
    expect(rulesValues[1][5]).toBe("20261225");
    expect(rulesFormats).toContainEqual([2, 6, "@"]);
  });

  it("update_rule resets last_fired only when the time changes", () => {
    rulesValues.push(["r1", "07:00", "0,1,2,3,4,5,6", "", "202611020700", "", "/a"]);
    post({ ...auth, action: "update_rule", id: "r1", exceptions: ["2026-12-25"] });
    expect(resultJson().ok).toBe(true);
    expect(rulesValues[1][4]).toBe("202611020700");
    post({ ...auth, action: "update_rule", id: "r1", time: "07:30" });
    expect(resultJson().ok).toBe(true);
    expect(rulesValues[1][4]).toBe("");
  });

  it("update_rule rewrites commands and clears leftover cells", () => {
    rulesValues.push(["r1", "07:00", "0,1,2,3,4,5,6", "", "", "", "/a", "/b", "/c"]);
    post({ ...auth, action: "update_rule", id: "r1", commands: ["/x"] });
    expect(resultJson().ok).toBe(true);
    expect(resultJson().rule.commands).toEqual(["/x"]);
    expect(rulesValues[1].slice(6)).toEqual(["/x", "", ""]);
  });

  it("update_rule can clear until and exceptions with empty values", () => {
    rulesValues.push(["r1", "07:00", "0,1,2,3,4,5,6", "20261231", "", "20261225", "/a"]);
    post({ ...auth, action: "update_rule", id: "r1", until: "", exceptions: [] });
    expect(resultJson().ok).toBe(true);
    expect(resultJson().rule.until).toBe(null);
    expect(resultJson().rule.exceptions).toEqual([]);
    expect(rulesValues[1][3]).toBe("");
    expect(rulesValues[1][5]).toBe("");
  });

  it("update_rule rejects unknown ids, missing ids and invalid fields", () => {
    post({ ...auth, action: "update_rule", id: "nope", time: "08:00" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().error).toBe("rule not found");
    post({ ...auth, action: "update_rule", time: "08:00" });
    expect(resultJson().ok).toBe(false);
    rulesValues.push(["r1", "07:00", "0,1,2,3,4,5,6", "", "", "", "/a"]);
    post({ ...auth, action: "update_rule", id: "r1", time: "25:00" });
    expect(resultJson().ok).toBe(false);
    post({ ...auth, action: "update_rule", id: "r1", until: "20200101" });
    expect(resultJson().ok).toBe(false);
    post({ ...auth, action: "update_rule", id: "r1", commands: [] });
    expect(resultJson().ok).toBe(false);
    expect(rulesValues[1][1]).toBe("07:00");
  });

  it("enforces the rule limit", () => {
    for (let i = 0; i < 256; i += 1) {
      rulesValues.push([`id-${i}`, "07:00", "0,1,2,3,4,5,6", "", "", "", "/a"]);
    }
    post({ ...auth, action: "set_rule", time: "07:00", commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().error).toContain("too many rules");
  });
});

describe("doPost sync token", () => {
  const post = (body) => doPost({ postData: { contents: JSON.stringify(body) } });
  const sync = { sync_token: "test-sync-token" };

  it("manages rules with the sync token and marks the response", () => {
    post({ ...sync, action: "set_rule", time: "06:45", commands: ["/a"] });
    const created = resultJson();
    expect(created.ok).toBe(true);
    expect(created._sync).toBe(true);

    post({ ...sync, action: "list_rules" });
    expect(resultJson().rules).toHaveLength(1);

    post({ ...sync, action: "delete_rule", id: created.rule.id });
    expect(resultJson().ok).toBe(true);
    post({ ...sync, action: "list_rules" });
    expect(resultJson().rules).toHaveLength(0);
  });

  it("rejects a wrong sync token", () => {
    post({ sync_token: "wrong", action: "list_rules" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(401);
  });

  it("cannot touch one-shot alarms or share sessions", () => {
    post({ ...sync, action: "list" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(403);
    post({ ...sync, action: "set", time: "29990101-07:00", commands: ["/a"] });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(403);
    post({ ...sync, action: "issue_share" });
    expect(resultJson().ok).toBe(false);
    post({ ...sync, action: "set_rule_exceptions", id: "x", exceptions: [] });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(403);
    post({ ...sync, action: "update_rule", id: "x", time: "08:00" });
    expect(resultJson().ok).toBe(false);
    expect(resultJson().status).toBe(403);
  });
});

describe("processRules_", () => {
  const monday = new Date(2026, 10, 2, 7, 30, 10); // 2026-11-02 is a Monday

  it("fires a due rule once and marks last_fired", () => {
    rulesValues.push(["r1", "07:30", "0,1,2,3,4,5,6", "", "", "", "/hue/lights/off"]);
    processRules_(monday);
    expect(fetched).toEqual(["http://home-api.example/hue/lights/off"]);
    expect(rulesValues[1][4]).toBe("202611020730");
    processRules_(new Date(2026, 10, 2, 7, 30, 40));
    expect(fetched).toHaveLength(1);
  });

  it("does not refire a rule whose last_fired is today, in either format", () => {
    rulesValues.push(["r1", "07:30", "0,1,2,3,4,5,6", "", "202611020700", "", "/a"]);
    rulesValues.push(["r2", "07:30", "0,1,2,3,4,5,6", "", "20261102", "", "/b"]);
    processRules_(monday);
    expect(fetched).toHaveLength(0);
  });

  it("does not fire on an inactive weekday or outside the window", () => {
    rulesValues.push(["r1", "07:30", "2,3,4,5,6", "", "", "", "/a"]); // Mondays off
    processRules_(monday);
    expect(fetched).toHaveLength(0);
    rulesValues[1][2] = "0,1,2,3,4,5,6";
    processRules_(new Date(2026, 10, 2, 9, 0, 0));
    expect(fetched).toHaveLength(0);
  });

  it("deletes rules past their until date", () => {
    rulesValues.push(["r1", "07:30", "0,1,2,3,4,5,6", "20261101", "", "", "/a"]);
    processRules_(monday);
    expect(rulesValues).toHaveLength(1);
    expect(fetched).toHaveLength(0);
  });

  it("does not fire on an exception date, but fires on other days", () => {
    rulesValues.push(["r1", "07:30", "0,1,2,3,4,5,6", "", "", "20261102", "/a"]);
    processRules_(monday);
    expect(fetched).toHaveLength(0);
    rulesValues[1][5] = "20261109";
    processRules_(monday);
    expect(fetched).toEqual(["http://home-api.example/a"]);
  });

  it("prunes exception dates before today, keeping today and future ones", () => {
    rulesValues.push([
      "r1", "07:30", "0,1,2,3,4,5,6", "", "",
      "20261030,20261101,20261102,20261109", "/a",
    ]);
    processRules_(monday); // 2026-11-02
    expect(rulesValues[1][5]).toBe("20261102,20261109");
    // Written back as plain text, like every exceptions write.
    expect(rulesFormats).toContainEqual([2, 6, "@"]);
    // Today is still an exception date, so the rule does not fire.
    expect(fetched).toHaveLength(0);
  });

  it("clears the exceptions cell when every date has passed", () => {
    rulesValues.push(["r1", "09:00", "0,1,2,3,4,5,6", "", "", "20261001,20261101", "/a"]);
    processRules_(monday);
    expect(rulesValues[1][5]).toBe("");
  });

  it("prunes past exception dates even on an inactive weekday", () => {
    rulesValues.push(["r1", "07:30", "2,3,4,5,6", "", "", "20261101", "/a"]); // Mondays off
    processRules_(monday);
    expect(rulesValues[1][5]).toBe("");
    expect(fetched).toHaveLength(0);
  });

  it("does not rewrite the exceptions cell when nothing has passed", () => {
    rulesValues.push(["r1", "09:00", "0,1,2,3,4,5,6", "", "", "20261102,20261109", "/a"]);
    processRules_(monday);
    expect(rulesValues[1][5]).toBe("20261102,20261109");
    expect(rulesFormats).toEqual([]);
  });

  it("migrates a sheet laid out before the exceptions column existed", () => {
    rulesValues = [
      ["id", "time", "weekdays", "until", "last_fired", "commands"],
      ["r1", "07:30", "0,1,2,3,4,5,6", "", "", "/a"],
    ];
    processRules_(monday);
    expect(rulesValues[0][5]).toBe("exceptions");
    expect(rulesValues[1][6]).toBe("/a");
    expect(fetched).toEqual(["http://home-api.example/a"]);
    expect(rulesValues[1][4]).toBe("202611020730");
  });

  it("does nothing when the rules sheet does not exist", () => {
    rulesSheetExists = false;
    expect(() => processRules_(monday)).not.toThrow();
  });
});

describe("environment separation (staging)", () => {
  const BASE_PROPS = {
    API_BASE_URL: "http://home-api.example",
    DEFAULT_SPEECH_PATH: "/speak/-h/192.0.2.1/-v/60/-s/",
    AVAILABLE_GMAILS: "owner@example.com",
    GOOGLE_OAUTH_CLIENT_ID: "dummy-client-id",
    HOME_API_TOKEN: "dummy-home-api-token",
    SYNC_TOKEN: "test-sync-token",
  };
  const setProps = (extra) => {
    global.PropertiesService.getScriptProperties.mockImplementation(() => ({
      getProperty: (name) => ({ ...BASE_PROPS, ...extra })[name] || null,
    }));
  };

  afterEach(() => {
    setProps({});
  });

  it("defaults to the production sheets without a prefix", () => {
    expect(sheetPrefix_()).toBe("");
    expect(rulesSheetName_()).toBe("rules");
    expect(shareSheetName_()).toBe("share_sessions");
    expect(getAlarmSheet_()).toBe(mockSheet);
    expect(isDryRun_()).toBe(false);
  });

  it("uses prefixed sheet names when SHEET_PREFIX is set", () => {
    setProps({ SHEET_PREFIX: "stg" });
    expect(sheetPrefix_()).toBe("stg");
    expect(rulesSheetName_()).toBe("stg_rules");
    expect(shareSheetName_()).toBe("stg_share_sessions");
  });

  it("opens the spreadsheet by ID when SPREADSHEET_ID is set", () => {
    setProps({ SPREADSHEET_ID: "staging-spreadsheet-id" });
    expect(spreadsheet_()).toBe(mockSpreadsheet);
    expect(global.SpreadsheetApp.openById).toHaveBeenCalledWith("staging-spreadsheet-id");
  });

  it("uses the SPREADSHEET_ID spreadsheet's active sheet for one-shots without a prefix", () => {
    setProps({ SPREADSHEET_ID: "staging-spreadsheet-id" });
    expect(getAlarmSheet_()).toBe(mockSheet);
    expect(global.SpreadsheetApp.openById).toHaveBeenCalledWith("staging-spreadsheet-id");
    expect(mockSpreadsheet.getActiveSheet).toHaveBeenCalled();
    expect(global.SpreadsheetApp.getActiveSheet).not.toHaveBeenCalled();
  });

  it("uses the active spreadsheet without SPREADSHEET_ID", () => {
    expect(spreadsheet_()).toBe(mockSpreadsheet);
    expect(global.SpreadsheetApp.getActiveSpreadsheet).toHaveBeenCalled();
  });

  it("creates the prefixed one-shot sheet when missing", () => {
    setProps({ SHEET_PREFIX: "stg" });
    const sheet = getAlarmSheet_();
    expect(mockSpreadsheet.getSheetByName).toHaveBeenCalledWith("stg");
    expect(mockSpreadsheet.insertSheet).toHaveBeenCalledWith("stg");
    expect(sheet).toBe(mockShareSheet);
  });

  it("returns the existing prefixed one-shot sheet", () => {
    setProps({ SHEET_PREFIX: "stg" });
    mockSpreadsheet.getSheetByName.mockImplementationOnce(() => mockSheet);
    expect(getAlarmSheet_()).toBe(mockSheet);
    expect(mockSpreadsheet.insertSheet).not.toHaveBeenCalled();
  });

  it("treats DRY_RUN=1 and DRY_RUN=true as dry-run, other values as off", () => {
    setProps({ DRY_RUN: "1" });
    expect(isDryRun_()).toBe(true);
    setProps({ DRY_RUN: "true" });
    expect(isDryRun_()).toBe(true);
    setProps({ DRY_RUN: "yes" });
    expect(isDryRun_()).toBe(false);
  });

  it("does not call the command API in dry-run mode", () => {
    setProps({ DRY_RUN: "1" });
    fireCells_(new Date(), ["switchbot-command -d X -c turnOff"]);
    expect(fetched).toEqual([]);
  });

  it("calls the command API when dry-run is off", () => {
    fireCells_(new Date(), ["switchbot-command -d X -c turnOff"]);
    expect(fetched).toEqual(["http://home-api.example/switchbot-command/-d/X/-c/turnOff"]);
  });
});

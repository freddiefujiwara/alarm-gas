import { describe, it, expect, vi, beforeEach } from "vitest";
import { verifyIdToken_ } from "../src/Code.js";
import {
  TEST_JWKS_JSON, mintIdToken, tamperIdToken, sha256Digest,
} from "./jwtTestHelper.js";

// Local RS256 JWT verification of Google ID tokens: a known kid
// verifies with no UrlFetch at all (the old tokeninfo call is
// gone), and only an unknown kid spends one metered JWKS fetch.
describe("local JWT ID-token verification", () => {
  let props;

  beforeEach(() => {
    props = {
      AVAILABLE_GMAILS: "owner@example.com",
      GOOGLE_OAUTH_CLIENT_ID: "dummy-client-id",
      GOOGLE_JWKS_JSON: TEST_JWKS_JSON,
    };
    global.PropertiesService = {
      getScriptProperties: () => ({
        getProperty: (k) => props[k] ?? null,
        setProperty: (k, v) => { props[k] = String(v); },
        getProperties: () => ({ ...props }),
        deleteProperty: (k) => { delete props[k]; },
      }),
    };
    global.Utilities = {
      DigestAlgorithm: { SHA_256: "SHA_256" },
      Charset: { UTF_8: "UTF_8" },
      computeDigest: sha256Digest,
      getUuid: () => "uuid-1",
      formatDate: (date) => new Date(date).toISOString().slice(0, 10),
    };
    global.Logger = { log: vi.fn() };
    global.UrlFetchApp = {
      fetch: vi.fn(() => { throw new Error("UrlFetch must not be called"); }),
    };
  });

  it("verifies a known-kid token with no UrlFetch call", () => {
    expect(verifyIdToken_(mintIdToken())).toBe("owner@example.com");
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it("rejects tampered, wrong-audience, expired, and non-allowlisted tokens", () => {
    const nowSeconds = Math.floor(Date.now() / 1000);
    expect(() => verifyIdToken_(tamperIdToken(mintIdToken())))
      .toThrow("token verification failed");
    expect(() => verifyIdToken_(mintIdToken({ aud: "another-client" })))
      .toThrow("invalid aud");
    expect(() => verifyIdToken_(mintIdToken({ exp: nowSeconds - 3600 })))
      .toThrow("token expired");
    expect(() => verifyIdToken_(mintIdToken({ email: "other@example.com" })))
      .toThrow("forbidden email");
    expect(() => verifyIdToken_(mintIdToken({ email_verified: false })))
      .toThrow("email not verified");
    expect(() => verifyIdToken_(mintIdToken({ iss: "https://example.com" })))
      .toThrow("invalid iss");
    expect(() => verifyIdToken_(mintIdToken({}, { alg: "none" })))
      .toThrow("token verification failed");
    expect(() => verifyIdToken_(mintIdToken({ nbf: nowSeconds + 3600 })))
      .toThrow("token verification failed");
    expect(() => verifyIdToken_(mintIdToken({ iat: nowSeconds + 3600 })))
      .toThrow("token verification failed");
    expect(() => verifyIdToken_("not-a-jwt")).toThrow("token verification failed");
    expect(() => verifyIdToken_("")).toThrow("missing id token");
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it("fetches and caches the JWKS once on an unknown kid (key rotation)", () => {
    delete props.GOOGLE_JWKS_JSON;
    global.UrlFetchApp.fetch = vi.fn(() => ({
      getResponseCode: () => 200,
      getContentText: () => TEST_JWKS_JSON,
    }));
    expect(verifyIdToken_(mintIdToken())).toBe("owner@example.com");
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(global.UrlFetchApp.fetch.mock.calls[0][0])
      .toBe("https://www.googleapis.com/oauth2/v3/certs");
    expect(props.GOOGLE_JWKS_JSON).toBe(TEST_JWKS_JSON);
    global.UrlFetchApp.fetch = vi.fn(() => { throw new Error("must not fetch"); });
    expect(verifyIdToken_(mintIdToken())).toBe("owner@example.com");
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it("fails closed when the JWKS fetch cannot supply the kid", () => {
    const rotated = mintIdToken({}, { kid: "unknown-kid" });
    global.UrlFetchApp.fetch = vi.fn(() => ({
      getResponseCode: () => 503, getContentText: () => "unavailable",
    }));
    expect(() => verifyIdToken_(rotated)).toThrow("token verification failed");
    global.UrlFetchApp.fetch = vi.fn(() => ({
      getResponseCode: () => 200, getContentText: () => TEST_JWKS_JSON,
    }));
    expect(() => verifyIdToken_(rotated)).toThrow("token verification failed");
  });

  it("propagates a JWKS fetch exception, as the tokeninfo failure did", () => {
    const rotated = mintIdToken({}, { kid: "unknown-kid" });
    global.UrlFetchApp.fetch = vi.fn(() => { throw new Error("quota exhausted"); });
    expect(() => verifyIdToken_(rotated)).toThrow("quota exhausted");
  });
});

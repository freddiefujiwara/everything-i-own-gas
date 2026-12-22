import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { flushUrlFetchCount_, flushUrlFetchCountAtExit_, meteredFetch_, meteredFetchAll_, recordUrlFetch_ } from "../src/common.js";
import { doPost } from "../src/main.js";

// Dummy values only.
let store;
let setProperty;
let outputs;

beforeEach(() => {
  vi.useFakeTimers();
  // 2026-12-22 05:00 JST = 2026-12-21 12:00 PST (Pacific date differs).
  vi.setSystemTime(new Date("2026-12-22T05:00:00+09:00"));
  store = {
    AVAILABLE_GMAILS: "owner@example.com",
    GOOGLE_OAUTH_CLIENT_ID: "client-123",
  };
  setProperty = vi.fn((k, v) => { store[k] = v; });
  globalThis.PropertiesService = {
    getScriptProperties: () => ({
      getProperty: (k) => (k in store ? store[k] : null),
      setProperty,
      getProperties: () => ({ ...store }),
      deleteProperty: (k) => { delete store[k]; },
    }),
  };
  delete globalThis.Utilities; // exercise the Intl fallback
  globalThis.UrlFetchApp = {
    fetch: vi.fn(() => ({
      getResponseCode: () => 200,
      getContentText: () => JSON.stringify({
        iss: "https://accounts.google.com",
        aud: "client-123",
        exp: Math.floor(Date.now() / 1000) + 3600,
        email_verified: "true",
        email: "owner@example.com",
      }),
    })),
    fetchAll: vi.fn((reqs) => reqs.map(() => ({}))),
  };
  outputs = [];
  globalThis.ContentService = {
    MimeType: { JSON: "application/json", JAVASCRIPT: "text/javascript" },
    createTextOutput: vi.fn(() => {
      const o = {
        content: "",
        setMimeType: vi.fn(() => o),
        setContent: vi.fn((c) => { o.content = c; return o; }),
      };
      outputs.push(o);
      return o;
    }),
  };
  globalThis.Logger = { log: vi.fn() };
  delete globalThis.LockService;
  // Clear any pending counts left by a previous test, then start clean.
  flushUrlFetchCount_();
  store = {
    AVAILABLE_GMAILS: "owner@example.com",
    GOOGLE_OAUTH_CLIENT_ID: "client-123",
  };
  setProperty.mockClear();
});

afterEach(() => {
  vi.useRealTimers();
});

const post = (body) =>
  JSON.parse(doPost({ postData: { contents: JSON.stringify(body) } }).content);

describe("UrlFetch meter buffering", () => {
  it("buffers counts in memory and writes once on flush", () => {
    meteredFetch_("https://example.com/");
    meteredFetch_("https://example.com/");
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    expect(setProperty).not.toHaveBeenCalled();
    flushUrlFetchCount_();
    expect(store["urlfetch_count_2026-12-21"]).toBe("2");
    expect(setProperty).toHaveBeenCalledTimes(1);
  });

  it("flushes automatically at 50 pending", () => {
    meteredFetchAll_(Array.from({ length: 49 }, () => ({ url: "https://a.example/" })));
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    meteredFetch_("https://example.com/");
    expect(store["urlfetch_count_2026-12-21"]).toBe("50");
  });

  it("flushes after 10+ seconds only once 20 are pending", () => {
    meteredFetch_("https://example.com/");
    vi.setSystemTime(new Date("2026-12-22T05:00:10+09:00"));
    meteredFetch_("https://example.com/");
    // 10 seconds elapsed but only 2 pending: no Properties write.
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    expect(setProperty).not.toHaveBeenCalled();
    recordUrlFetch_(17); // 19 pending, still below the threshold
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    meteredFetch_("https://example.com/"); // 20 pending and 10+ seconds
    expect(store["urlfetch_count_2026-12-21"]).toBe("20");
  });

  it("discards fewer than 20 pending at exit, flushes 20 or more", () => {
    meteredFetch_("https://example.com/");
    flushUrlFetchCountAtExit_();
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    expect(setProperty).not.toHaveBeenCalled();
    recordUrlFetch_(20);
    flushUrlFetchCountAtExit_();
    expect(store["urlfetch_count_2026-12-21"]).toBe("20");
  });

  it("flushes under the script lock and releases it", () => {
    const tryLock = vi.fn(() => true);
    const releaseLock = vi.fn();
    globalThis.LockService = { getScriptLock: () => ({ tryLock, releaseLock }) };
    recordUrlFetch_(2);
    flushUrlFetchCount_();
    expect(tryLock).toHaveBeenCalledWith(1000);
    expect(store["urlfetch_count_2026-12-21"]).toBe("2");
    expect(releaseLock).toHaveBeenCalledTimes(1);
  });

  it("discards pending without writing when the lock is contended", () => {
    globalThis.LockService = {
      getScriptLock: () => ({ tryLock: () => false, releaseLock: vi.fn() }),
    };
    recordUrlFetch_(3);
    flushUrlFetchCount_();
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    expect(setProperty).not.toHaveBeenCalled();
    // Discarded, not deferred: a later unlocked flush writes nothing.
    delete globalThis.LockService;
    flushUrlFetchCount_();
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
  });

  it("flushes unlocked when LockService is unavailable or throws", () => {
    delete globalThis.LockService;
    recordUrlFetch_(1);
    flushUrlFetchCount_();
    expect(store["urlfetch_count_2026-12-21"]).toBe("1");
    globalThis.LockService = {
      getScriptLock: () => { throw new Error("no lock service"); },
    };
    recordUrlFetch_(1);
    expect(() => flushUrlFetchCount_()).not.toThrow();
    expect(store["urlfetch_count_2026-12-21"]).toBe("2");
  });

  it("prunes keys older than the last 14 days on flush", () => {
    store["urlfetch_count_2026-12-07"] = "5";
    store["urlfetch_count_2026-12-08"] = "6";
    recordUrlFetch_(1);
    flushUrlFetchCount_();
    expect(store["urlfetch_count_2026-12-07"]).toBeUndefined();
    expect(store["urlfetch_count_2026-12-08"]).toBe("6");
  });

  it("never blocks the real request when metering fails, and retries later", () => {
    globalThis.PropertiesService = {
      getScriptProperties: () => { throw new Error("props down"); },
    };
    expect(() => meteredFetch_("https://example.com/")).not.toThrow();
    expect(globalThis.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(() => flushUrlFetchCount_()).not.toThrow();
    globalThis.PropertiesService = {
      getScriptProperties: () => ({
        getProperty: (k) => (k in store ? store[k] : null),
        setProperty,
        getProperties: () => ({ ...store }),
        deleteProperty: (k) => { delete store[k]; },
      }),
    };
    flushUrlFetchCount_();
    expect(store["urlfetch_count_2026-12-21"]).toBe("1");
  });
});

describe("urlfetch_stats authentication", () => {
  it("refuses unauthenticated readout", () => {
    store["urlfetch_count_2026-12-21"] = "7";
    const res = post({ action: "urlfetch_stats" });
    expect(res.ok).toBe(false);
    expect(res.counts).toBeUndefined();
  });

  it("serves counts behind owner proof, flushing pending first", () => {
    store["urlfetch_count_2026-12-20"] = "4";
    meteredFetch_("https://example.com/");
    // The ID-token verification itself is one metered fetch, so the
    // readout (which flushes first) sees 1 buffered + 1 verification.
    const res = post({ action: "urlfetch_stats", idToken: "dummy-id-token" });
    expect(res).toEqual({
      ok: true,
      counts: { "2026-12-20": 4, "2026-12-21": 2 },
    });
    expect(store["urlfetch_count_2026-12-21"]).toBe("2");
  });

  it("serves urlfetch_stats behind the dedicated URLFETCH_STATS_TOKEN only", () => {
    store.URLFETCH_STATS_TOKEN = "dummy-stats-token";
    store["urlfetch_count_2026-12-21"] = "7";
    expect(post({ action: "urlfetch_stats", token: "dummy-stats-token" }))
      .toEqual({ ok: true, counts: { "2026-12-21": 7 } });
    // Wrong, empty, and non-string tokens fall through to owner auth.
    expect(post({ action: "urlfetch_stats", token: "wrong-stats-token" }).ok).toBe(false);
    expect(post({ action: "urlfetch_stats", token: "short" }).ok).toBe(false);
    expect(post({ action: "urlfetch_stats", token: "" }).ok).toBe(false);
    expect(post({ action: "urlfetch_stats", token: 123 }).ok).toBe(false);
    // The stats token opens nothing else.
    expect(post({ action: "issue_share", token: "dummy-stats-token" }).ok).toBe(false);
    expect(post({ action: "list_items", sheet: "workman", token: "dummy-stats-token" }).ok)
      .toBe(false);
  });

  it("fails closed for the stats token while URLFETCH_STATS_TOKEN is unset", () => {
    store["urlfetch_count_2026-12-21"] = "7";
    const res = post({ action: "urlfetch_stats", token: "dummy-stats-token" });
    expect(res.ok).toBe(false);
    expect(res.counts).toBeUndefined();
  });

  it("doPost exit discards <20 pending and flushes 20 or more", () => {
    meteredFetch_("https://example.com/");
    const res = doPost({ postData: { contents: "not json" } });
    expect(JSON.parse(res.content).ok).toBe(false);
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    expect(setProperty).not.toHaveBeenCalled();
    recordUrlFetch_(20);
    doPost({ postData: { contents: "not json" } });
    expect(store["urlfetch_count_2026-12-21"]).toBe("20");
  });
});

import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { flushUrlFetchCount_, meteredFetch_, meteredFetchAll_, recordUrlFetch_ } from "../src/common.js";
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

  it("flushes on the first fetch 10+ seconds after the first pending count", () => {
    meteredFetch_("https://example.com/");
    vi.setSystemTime(new Date("2026-12-22T05:00:09+09:00"));
    meteredFetch_("https://example.com/");
    expect(store["urlfetch_count_2026-12-21"]).toBeUndefined();
    vi.setSystemTime(new Date("2026-12-22T05:00:10+09:00"));
    meteredFetch_("https://example.com/");
    expect(store["urlfetch_count_2026-12-21"]).toBe("3");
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
});

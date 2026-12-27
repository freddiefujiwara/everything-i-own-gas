import { beforeEach, describe, expect, it, vi } from "vitest";
import { createHash, generateKeyPairSync, sign } from "node:crypto";
import { normalizeItemRow_, readAdminItems_ } from "../src/admin.js";
import {
  issueOwnerSession_,
  issueShareSession_,
  revokeShareSession_,
  validateOwnerToken_,
  validateShareToken_,
  verifyIdToken_,
} from "../src/auth.js";
import { doPost } from "../src/main.js";

const HEADER = ["title", "image", "url", "price", "unit", "genre", "comment"];
const SHARE_HEADER = [
  "token_hash",
  "issued_at",
  "expires_at",
  "revoked_at",
  "access_count",
  "last_accessed_at",
];

const makeSheet = (rows, formulas) => {
  const state = {
    rows: rows.map((r) => [...r]),
    formulas: (formulas || rows.map((r) => r.map(() => ""))).map((r) => [...r]),
  };
  const writeCell = (r, c, v) => {
    if (typeof v === "string" && v.startsWith("=")) {
      state.formulas[r][c] = v;
      state.rows[r][c] = "";
    } else {
      state.rows[r][c] = v;
      state.formulas[r][c] = "";
    }
  };
  return {
    state,
    getRange: vi.fn((r, c, nr = 1, nc = 1) => ({
      setValue: vi.fn((v) => writeCell(r - 1, c - 1, v)),
      setValues: vi.fn((vv) => {
        vv.forEach((rowVals, i) =>
          rowVals.forEach((v, j) => {
            if (!state.rows[r - 1 + i]) state.rows[r - 1 + i] = [];
            if (!state.formulas[r - 1 + i]) state.formulas[r - 1 + i] = [];
            writeCell(r - 1 + i, c - 1 + j, v);
          })
        );
      }),
      getValues: vi.fn(() =>
        state.rows.slice(r - 1, r - 1 + nr).map((row) => row.slice(c - 1, c - 1 + nc))
      ),
      getFormulas: vi.fn(() =>
        state.formulas.slice(r - 1, r - 1 + nr).map((row) => row.slice(c - 1, c - 1 + nc))
      ),
      clearContent: vi.fn(),
    })),
    getDataRange: vi.fn(() => ({
      getValues: () => state.rows.map((r) => [...r]),
      getFormulas: () => state.formulas.map((r) => [...r]),
    })),
    getLastRow: vi.fn(() => state.rows.length),
    appendRow: vi.fn((row) => {
      state.rows.push([...row]);
      state.formulas.push(row.map(() => ""));
    }),
    deleteRow: vi.fn((n) => {
      state.rows.splice(n - 1, 1);
      state.formulas.splice(n - 1, 1);
    }),
    insertRowsBefore: vi.fn((n) => {
      state.rows.splice(n - 1, 0, []);
      state.formulas.splice(n - 1, 0, []);
    }),
  };
};

let sheets;
let spreadsheet;
let outputs;
let scriptProperties;
let cacheRemoveAll;
let uuidCounter;

// A throwaway RSA key stands in for Google's signing key: tests mint
// real RS256 ID tokens and seed the public half as the JWKS script
// property, exactly like production after a key fetch. Dummy only.
const { publicKey, privateKey } = generateKeyPairSync("rsa", { modulusLength: 2048 });
const TEST_KID = "test-key-1";
const TEST_JWK = { ...publicKey.export({ format: "jwk" }), kid: TEST_KID, alg: "RS256", use: "sig" };
const TEST_JWKS = JSON.stringify({ keys: [TEST_JWK] });
const base64Url = (value) => Buffer.from(
  typeof value === "string" ? value : JSON.stringify(value), "utf8",
).toString("base64url");
const makeIdToken = (claims = {}, header = {}) => {
  const now = Math.floor(Date.now() / 1000);
  const signingInput = [
    base64Url({ alg: "RS256", typ: "JWT", kid: TEST_KID, ...header }),
    base64Url({
      iss: "https://accounts.google.com",
      aud: "client-123",
      sub: "subject-1",
      email: "owner@example.com",
      email_verified: true,
      iat: now,
      exp: now + 3600,
      ...claims,
    }),
  ].join(".");
  const signature = sign("sha256", Buffer.from(signingInput, "utf8"), privateKey)
    .toString("base64url");
  return signingInput + "." + signature;
};
const validIdToken = () => makeIdToken();
const tamperedIdToken = () => {
  const [header, , signature] = makeIdToken().split(".");
  const now = Math.floor(Date.now() / 1000);
  return [header, base64Url({
    iss: "https://accounts.google.com", aud: "client-123",
    email: "owner@example.com", email_verified: true, iat: now, exp: now + 3600,
  }), signature].join(".");
};

const post = (body) =>
  doPost({ postData: { contents: typeof body === "string" ? body : JSON.stringify(body) } });

const lastJson = () => JSON.parse(outputs[outputs.length - 1].content);

beforeEach(() => {
  sheets = {
    workman: makeSheet([
      HEADER,
      ["Item A", "a.jpg", "https://example.com/a", 1000, 2, "GenreA", "note A"],
      ["Item B", "", "", "", "", "", ""],
    ]),
    variety: makeSheet([HEADER]),
    others: makeSheet([HEADER, ["Item C", "c.jpg", "", 500, 1, "GenreC", ""]]),
    apps: makeSheet([HEADER]),
    room: makeSheet([HEADER, ["Room item", "", "", 100, 1, "GenreR", ""]]),
    subscriptions: makeSheet([HEADER, ["Netflix", "", "https://www.netflix.com/", 15960, 1, "サブスクリプション", "動画", ""]]),
  };
  spreadsheet = {
    getSheetByName: vi.fn((name) => sheets[name] || null),
    insertSheet: vi.fn((name) => {
      sheets[name] = makeSheet([]);
      return sheets[name];
    }),
  };
  outputs = [];
  scriptProperties = {
    AVAILABLE_GMAILS: "owner@example.com, second@example.com",
    GOOGLE_OAUTH_CLIENT_ID: "client-123",
    GOOGLE_JWKS_JSON: TEST_JWKS,
    DATA_BASE_URL: "http://home-api.example",
  };
  cacheRemoveAll = vi.fn();
  uuidCounter = 0;

  global.SpreadsheetApp = { openById: vi.fn(() => spreadsheet) };
  global.ContentService = {
    createTextOutput: vi.fn(() => {
      const o = {
        content: "",
        setMimeType: vi.fn(() => o),
        setContent: vi.fn((c) => {
          o.content = c;
          return o;
        }),
      };
      outputs.push(o);
      return o;
    }),
    MimeType: { JSON: "JSON", JAVASCRIPT: "JAVASCRIPT" },
  };
  global.UrlFetchApp = {
    // Known-kid verification is local; any fetch is a JWKS refresh.
    fetch: vi.fn(() => {
      throw new Error("UrlFetch must not be called");
    }),
  };
  global.PropertiesService = {
    getScriptProperties: vi.fn(() => ({
      getProperty: vi.fn((name) => scriptProperties[name] ?? null),
      setProperty: vi.fn((name, value) => {
        scriptProperties[name] = String(value);
      }),
    })),
  };
  global.Utilities = {
    DigestAlgorithm: { SHA_256: "SHA_256" },
    Charset: { UTF_8: "UTF_8" },
    computeDigest: vi.fn((algo, input) =>
      [...createHash("sha256").update(String(input), "utf8").digest()]
        .map((byte) => (byte > 127 ? byte - 256 : byte))
    ),
    getUuid: vi.fn(
      () => `00000000-0000-4000-8000-${String(++uuidCounter).padStart(12, "0")}`
    ),
  };
  global.CacheService = {
    getScriptCache: vi.fn(() => ({
      get: vi.fn(() => null),
      getAll: vi.fn(() => ({})),
      putAll: vi.fn(),
      removeAll: cacheRemoveAll,
    })),
  };
  global.Logger = { log: vi.fn() };
});

describe("doPost body parsing and auth", () => {
  it("rejects an invalid JSON body", () => {
    post("{not json");
    expect(lastJson()).toEqual({ ok: false, error: "invalid JSON body" });
  });

  it("rejects a missing ID token", () => {
    post({ action: "list_items", sheet: "workman" });
    expect(lastJson()).toMatchObject({ ok: false, status: 401, error: "missing id token" });
  });

  it("rejects a malformed token", () => {
    post({ action: "list_items", sheet: "workman", idToken: "bad" });
    expect(lastJson()).toMatchObject({ ok: false, status: 401, error: "token verification failed" });
  });

  it("rejects a token for another audience", () => {
    post({ action: "list_items", sheet: "workman", idToken: makeIdToken({ aud: "someone-else" }) });
    expect(lastJson()).toMatchObject({ ok: false, error: "invalid aud" });
  });

  it("rejects an expired token", () => {
    post({ action: "list_items", sheet: "workman", idToken: makeIdToken({ exp: Math.floor(Date.now() / 1000) - 3600 }) });
    expect(lastJson()).toMatchObject({ ok: false, error: "token expired" });
  });

  it("rejects an unverified email", () => {
    post({ action: "list_items", sheet: "workman", idToken: makeIdToken({ email_verified: false }) });
    expect(lastJson()).toMatchObject({ ok: false, error: "email not verified" });
  });

  it("rejects a valid token for a non-allowlisted email with 403", () => {
    post({ action: "list_items", sheet: "workman", idToken: makeIdToken({ email: "stranger@example.com" }) });
    expect(lastJson()).toMatchObject({ ok: false, status: 403, error: "forbidden email" });
  });

  it("rejects an unknown action for an authorized owner", () => {
    post({ action: "nuke", idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: false, error: "unknown action" });
  });

  it("verifyIdToken_ returns the allowlisted email with no UrlFetch", () => {
    expect(verifyIdToken_(validIdToken())).toBe("owner@example.com");
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it("verifyIdToken_ rejects bad iss/nbf/iat/email and missing client ID", () => {
    const now = Math.floor(Date.now() / 1000);
    expect(() => verifyIdToken_(makeIdToken({ iss: "https://example.com" })))
      .toThrow("invalid iss");
    expect(() => verifyIdToken_(makeIdToken({ nbf: now + 3600 })))
      .toThrow("token verification failed");
    expect(() => verifyIdToken_(makeIdToken({ iat: now + 3600 })))
      .toThrow("token verification failed");
    expect(() => verifyIdToken_(makeIdToken({ email: "" })))
      .toThrow("missing email");
    // Embedded snapshot kid: found locally, signature still checked.
    delete scriptProperties.GOOGLE_JWKS_JSON;
    expect(() => verifyIdToken_(makeIdToken({}, { kid: "943a3a5d7d919625a454e489b75c29adab57acba" })))
      .toThrow("token verification failed");
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    scriptProperties.GOOGLE_JWKS_JSON = TEST_JWKS;
    delete scriptProperties.GOOGLE_OAUTH_CLIENT_ID;
    expect(() => verifyIdToken_(validIdToken()))
      .toThrow("missing GOOGLE_OAUTH_CLIENT_ID");
  });

  it("verifyIdToken_ rejects a tampered token", () => {
    expect(() => verifyIdToken_(tamperedIdToken()))
      .toThrow("token verification failed");
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });
});

describe("item CRUD", () => {
  it("lists items with their sheet row numbers", () => {
    post({ action: "list_items", sheet: "workman", idToken: validIdToken() });
    const res = lastJson();
    expect(res.ok).toBe(true);
    expect(res.items).toEqual([
      { row: 2, title: "Item A", image: "a.jpg", url: "https://example.com/a", price: 1000, unit: 2, genre: "GenreA", comment: "note A", flag: "" },
      { row: 3, title: "Item B", image: "", url: "", price: "", unit: "", genre: "", comment: "", flag: "" },
    ]);
  });

  it("refuses to create on the room sheet (owned by the ROOM sync)", () => {
    post({ action: "create_item", sheet: "room", item: { title: "x" }, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: false, error: "sheet is not editable: room" });
  });

  it("refuses a sheet that is not an item sheet", () => {
    post({ action: "create_item", sheet: "summary", item: { title: "x" }, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: false, error: "sheet is not editable: summary" });
  });

  it("creates an item, normalizing numbers, and clears the items cache", () => {
    post({
      action: "create_item",
      sheet: "variety",
      item: { title: "New", price: "2500", unit: "3", genre: "G" },
      idToken: validIdToken(),
    });
    expect(lastJson()).toEqual({ ok: true, row: 2 });
    expect(sheets.variety.state.rows[1]).toEqual(["New", "", "", 2500, 3, "G", "", ""]);
    expect(cacheRemoveAll).toHaveBeenCalled();
  });

  it("updates one row in place", () => {
    post({
      action: "update_item",
      sheet: "workman",
      row: 3,
      item: { title: "Item B2", price: 700, unit: 1, genre: "GenreB", comment: "c" },
      idToken: validIdToken(),
    });
    expect(lastJson()).toEqual({ ok: true, row: 3 });
    expect(sheets.workman.state.rows[2]).toEqual(["Item B2", "", "", 700, 1, "GenreB", "c", ""]);
  });

  it("rejects updates to the header row and beyond the last row", () => {
    post({ action: "update_item", sheet: "workman", row: 1, item: {}, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: false, error: "row out of range: 1" });
    post({ action: "delete_item", sheet: "workman", row: 99, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: false, error: "row out of range: 99" });
  });

  it("deletes a row so later rows shift up", () => {
    post({ action: "delete_item", sheet: "workman", row: 2, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 2 });
    expect(sheets.workman.state.rows).toHaveLength(2);
    expect(readAdminItems_("workman")[0]).toMatchObject({ row: 2, title: "Item B" });
  });

  it("normalizeItemRow_ coerces types and tolerates a missing item", () => {
    expect(normalizeItemRow_(null)).toEqual(["", "", "", "", "", "", "", ""]);
    expect(
      normalizeItemRow_({ title: 42, price: "abc", unit: "2", comment: null })
    ).toEqual(["42", "", "", "", 2, "", "", ""]);
  });
});

describe("tidy-up flags", () => {
  it("sets and clears an item flag in the H column", () => {
    post({ action: "set_flag", sheet: "workman", row: 2, flagged: true, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 2, flag: "整理対象" });
    expect(sheets.workman.state.rows[1][7]).toBe("整理対象");
    post({ action: "list_items", sheet: "workman", idToken: validIdToken() });
    expect(lastJson().items[0].flag).toBe("整理対象");
    post({ action: "set_flag", sheet: "workman", row: 2, flagged: false, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 2, flag: "" });
    expect(sheets.workman.state.rows[1][7]).toBe("");
  });

  it("keeps the flag when an item is edited without one", () => {
    post({ action: "set_flag", sheet: "workman", row: 2, flagged: true, idToken: validIdToken() });
    post({
      action: "update_item",
      sheet: "workman",
      row: 2,
      item: { title: "Item A+", price: 1200, unit: 2, genre: "GenreA", comment: "note A" },
      idToken: validIdToken(),
    });
    expect(lastJson()).toEqual({ ok: true, row: 2 });
    expect(sheets.workman.state.rows[1][7]).toBe("整理対象");
  });

  it("lists room items read-only and flags them by URL in the flags sheet", () => {
    sheets.room = makeSheet([
      HEADER,
      ["Lamp", "l.jpg", "https://room.rakuten.co.jp/freddiefujiwara/111", 3000, 1, "家電にまつわる物", ""],
      ["Bag", "", "https://room.rakuten.co.jp/freddiefujiwara/222", 500, 1, "暮らしにまつわる物", ""],
    ]);
    post({ action: "list_items", sheet: "room", idToken: validIdToken() });
    let res = lastJson();
    expect(res.ok).toBe(true);
    expect(res.items.map((i) => i.flag)).toEqual(["", ""]);

    post({ action: "set_flag", sheet: "room", url: "https://room.rakuten.co.jp/freddiefujiwara/111", flagged: true, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, url: "https://room.rakuten.co.jp/freddiefujiwara/111", flag: "整理対象" });
    expect(sheets.flags.state.rows).toEqual([["url"], ["https://room.rakuten.co.jp/freddiefujiwara/111"]]);

    // flagging twice does not duplicate the row
    post({ action: "set_flag", sheet: "room", url: "https://room.rakuten.co.jp/freddiefujiwara/111", flagged: true, idToken: validIdToken() });
    expect(sheets.flags.state.rows).toHaveLength(2);

    post({ action: "list_items", sheet: "room", idToken: validIdToken() });
    res = lastJson();
    expect(res.items.map((i) => i.flag)).toEqual(["整理対象", ""]);

    post({ action: "set_flag", sheet: "room", url: "https://room.rakuten.co.jp/freddiefujiwara/111", flagged: false, idToken: validIdToken() });
    expect(lastJson().flag).toBe("");
    expect(sheets.flags.state.rows).toEqual([["url"]]);
  });

  it("passes the room_url column through to the room listing", () => {
    sheets.room = makeSheet([
      HEADER,
      ["Lamp", "l.jpg", "https://item.rakuten.co.jp/shop/lamp/", 3000, 1, "家電にまつわる物", "", "https://room.rakuten.co.jp/freddiefujiwara/111"],
      ["Bag", "", "https://item.rakuten.co.jp/shop/bag/", 500, 1, "暮らしにまつわる物", ""],
    ]);
    post({ action: "list_items", sheet: "room", idToken: validIdToken() });
    const res = lastJson();
    expect(res.ok).toBe(true);
    expect(res.items.map((i) => i.room_url)).toEqual([
      "https://room.rakuten.co.jp/freddiefujiwara/111",
      "",
    ]);
  });

  it("refuses to flag a room item without a URL", () => {
    post({ action: "set_flag", sheet: "room", url: "", flagged: true, idToken: validIdToken() });
    expect(lastJson().ok).toBe(false);
    expect(lastJson().error).toContain("url is required");
  });
});

describe("share sessions", () => {
  it("issues a token, accepts it for CRUD, then revokes it", () => {
    post({ action: "issue_share", idToken: validIdToken() });
    const issued = lastJson();
    expect(issued.ok).toBe(true);
    expect(issued.share_token).toHaveLength(64);
    expect(sheets.share_sessions.state.rows[0]).toEqual(SHARE_HEADER);

    post({ action: "list_items", sheet: "others", share_token: issued.share_token });
    const listed = lastJson();
    expect(listed.ok).toBe(true);
    expect(listed._share.expires_at).toBe(issued.expires_at);
    expect(listed.items[0]).toMatchObject({ title: "Item C" });

    post({ action: "revoke_share", idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, revoked: true });

    post({ action: "list_items", sheet: "others", share_token: issued.share_token });
    expect(lastJson()).toMatchObject({ ok: false, status: 401, error: "share session expired or invalid" });
  });

  it("never lets a share token mint another share token", () => {
    const issued = issueShareSession_();
    post({ action: "issue_share", share_token: issued.share_token });
    expect(lastJson()).toMatchObject({ ok: false, status: 401, error: "missing id token" });
  });

  it("rejects unknown and expired share tokens", () => {
    expect(validateShareToken_("")).toBeNull();
    expect(validateShareToken_("nope")).toBeNull();
    const issued = issueShareSession_();
    const sheet = sheets.share_sessions;
    sheet.state.rows[1][2] = new Date(Date.now() - 1000).toISOString();
    expect(validateShareToken_(issued.share_token)).toBeNull();
    // Cells read back as Date objects are compared as ISO strings too.
    sheet.state.rows[1][2] = new Date(Date.now() + 3600_000);
    expect(validateShareToken_(issued.share_token)).not.toBeNull();
  });

  it("issuing a new link revokes the previous one", () => {
    const first = issueShareSession_();
    const second = issueShareSession_();
    expect(validateShareToken_(first.share_token)).toBeNull();
    expect(validateShareToken_(second.share_token)).not.toBeNull();
    revokeShareSession_();
    expect(validateShareToken_(second.share_token)).toBeNull();
  });
});


describe("owner sessions", () => {
  const exchange = () => {
    post({ action: "exchange_session", idToken: validIdToken() });
    return lastJson();
  };

  it("exchanges a Google ID token for a 30-day owner session", () => {
    const before = Date.now();
    const issued = exchange();
    expect(issued.ok).toBe(true);
    expect(issued.session_token).toHaveLength(64);
    expect(Date.parse(issued.expires_at) - before).toBeGreaterThan(29 * 24 * 60 * 60 * 1000);
    expect(sheets.owner_sessions.state.rows[0]).toEqual(SHARE_HEADER);
    expect(sheets.owner_sessions.state.rows[1][0]).not.toBe(issued.session_token);
  });

  it("rejects the exchange when the ID token is invalid", () => {
    post({ action: "exchange_session", idToken: "bad" });
    expect(lastJson().ok).toBe(false);
  });

  it("lets the owner session run admin actions", () => {
    const { session_token } = exchange();
    post({ action: "list_items", sheet: "others", session_token });
    const listed = lastJson();
    expect(listed.ok).toBe(true);
    expect(listed.items[0]).toMatchObject({ title: "Item C" });
    expect(sheets.owner_sessions.state.rows[1][4]).toBe(1);
  });

  it("rejects an unknown session token", () => {
    post({ action: "list_items", sheet: "others", session_token: "nope" });
    expect(lastJson()).toEqual({ ok: false, status: 401, error: "session expired or invalid" });
  });

  it("issuing a new owner session keeps the previous one valid", () => {
    const first = issueOwnerSession_();
    const second = issueOwnerSession_();
    expect(validateOwnerToken_(first.session_token)).not.toBeNull();
    expect(validateOwnerToken_(second.session_token)).not.toBeNull();
  });

  it("revokes the session on revoke_session (logout)", () => {
    const { session_token } = exchange();
    post({ action: "revoke_session", session_token });
    expect(lastJson()).toEqual({ ok: true, revoked: true });
    post({ action: "list_items", sheet: "others", session_token });
    expect(lastJson().ok).toBe(false);
  });

  it("lets an owner session issue share links, but never a share token", () => {
    const { session_token } = exchange();
    post({ action: "issue_share", session_token });
    const issued = lastJson();
    expect(issued.ok).toBe(true);
    expect(issued.share_token).toHaveLength(64);
    post({ action: "issue_share", share_token: issued.share_token });
    expect(lastJson()).toMatchObject({ ok: false, status: 401, error: "missing id token" });
  });
});

describe("list_genres", () => {
  it("collects distinct genres across the item sheets in first-appearance order", () => {
    post({ action: "list_genres", idToken: validIdToken() });
    const res = lastJson();
    expect(res.ok).toBe(true);
    expect(res.genres).toEqual(["GenreR", "GenreA", "GenreC", "サブスクリプション"]);
  });
});

describe("subscriptions admin (unified item sheet)", () => {
  beforeEach(() => {
    sheets.subscriptions = makeSheet([
      HEADER,
      ["NHK", "", "https://www.nhk.or.jp/", 21765, 1, "サブスクリプション", "tv", ""],
      ["DAZN", "", "https://www.dazn.com/", 27600, 1, "サブスクリプション", "baseball", ""],
    ]);
  });

  it("lists subscriptions as items", () => {
    post({ action: "list_items", sheet: "subscriptions", idToken: validIdToken() });
    const res = lastJson();
    expect(res.ok).toBe(true);
    expect(res.items).toHaveLength(2);
    expect(res.items[0]).toMatchObject({ row: 2, title: "NHK", price: 21765, genre: "サブスクリプション" });
  });

  it("creates, updates and deletes rows like any item sheet", () => {
    post({ action: "create_item", sheet: "subscriptions", item: { title: "New", price: 12000, unit: 1, genre: "サブスクリプション", comment: "p", url: "https://x.example" }, idToken: validIdToken() });
    expect(lastJson()).toMatchObject({ ok: true, row: 4 });
    expect(sheets.subscriptions.state.rows[3]).toEqual(["New", "", "https://x.example", 12000, 1, "サブスクリプション", "p", ""]);
    post({ action: "update_item", sheet: "subscriptions", row: 3, item: { title: "DAZN", price: 31200, unit: 1, genre: "サブスクリプション", comment: "baseball", url: "https://www.dazn.com/" }, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 3 });
    expect(sheets.subscriptions.state.rows[2][3]).toBe(31200);
    post({ action: "delete_item", sheet: "subscriptions", row: 2, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 2 });
    expect(sheets.subscriptions.state.rows.map((r) => r[0])).toEqual(["title", "DAZN", "New"]);
  });

  it("sets and clears a flag in the H column, and lists it", () => {
    post({ action: "set_flag", sheet: "subscriptions", row: 2, flagged: true, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 2, flag: "整理対象" });
    expect(sheets.subscriptions.state.rows[1][7]).toBe("整理対象");
    post({ action: "list_items", sheet: "subscriptions", idToken: validIdToken() });
    expect(lastJson().items[0].flag).toBe("整理対象");
    post({ action: "set_flag", sheet: "subscriptions", row: 2, flagged: false, idToken: validIdToken() });
    expect(sheets.subscriptions.state.rows[1][7]).toBe("");
  });

  it("keeps the flag when a subscription is edited without one", () => {
    post({ action: "set_flag", sheet: "subscriptions", row: 3, flagged: true, idToken: validIdToken() });
    post({ action: "update_item", sheet: "subscriptions", row: 3, item: { title: "DAZN", price: 27600, unit: 1, genre: "サブスクリプション", comment: "baseball", url: "https://www.dazn.com/" }, idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: true, row: 3 });
    expect(sheets.subscriptions.state.rows[2][7]).toBe("整理対象");
  });
});

describe("resilience of the auth and share plumbing", () => {
  it("fetches and caches the JWKS once for an unknown kid, then stays local", () => {
    delete scriptProperties.GOOGLE_JWKS_JSON;
    global.UrlFetchApp.fetch = vi.fn((url) => {
      expect(url).toBe("https://www.googleapis.com/oauth2/v3/certs");
      return { getResponseCode: () => 200, getContentText: () => TEST_JWKS };
    });
    expect(verifyIdToken_(validIdToken())).toBe("owner@example.com");
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(scriptProperties.GOOGLE_JWKS_JSON).toBe(TEST_JWKS);
    expect(verifyIdToken_(validIdToken())).toBe("owner@example.com");
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it("fails closed for an unknown kid when the JWKS fetch fails", () => {
    delete scriptProperties.GOOGLE_JWKS_JSON;
    global.UrlFetchApp.fetch = vi.fn(() => {
      throw new Error("urlfetch quota exhausted");
    });
    expect(() => verifyIdToken_(validIdToken()))
      .toThrow("token verification failed");
    global.UrlFetchApp.fetch = vi.fn(() => ({
      getResponseCode: () => 500,
      getContentText: () => "error",
    }));
    expect(() => verifyIdToken_(validIdToken()))
      .toThrow("token verification failed");
    expect(scriptProperties.GOOGLE_JWKS_JSON).toBeUndefined();
  });

  it("answers JSON when share validation hits a backend error", () => {
    global.SpreadsheetApp = {
      openById: vi.fn(() => {
        throw new Error("backend error");
      }),
    };
    post({ action: "list_items", sheet: "workman", share_token: "sometoken" });
    expect(lastJson()).toEqual({ ok: false, error: "backend error" });
  });

  it("answers JSON when issuing a share link hits a backend error", () => {
    global.SpreadsheetApp = {
      openById: vi.fn(() => {
        throw new Error("backend error");
      }),
    };
    post({ action: "issue_share", idToken: validIdToken() });
    expect(lastJson()).toEqual({ ok: false, error: "backend error" });
  });
});

// Shared helpers with no single home: which spreadsheet to open,
// sheet access, script properties, and sheet-value conversion.

// Shared item flag used by the admin and article views.
const FLAG_VALUE = '整理対象';

const SPREADSHEET_ID = '1yxnHhfAT2cEF50hvajHoLMsW_sf7JlxnjFKeDFLNAkc';

// Environment separation (staging): when the SPREADSHEET_ID script
// property is set, it overrides the built-in production spreadsheet ID
// above. When the property is unset, behavior is identical to
// production.
const spreadsheetId_ = () =>
  PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') ||
  SPREADSHEET_ID;

// Simple fetch JSON helper
const fetchJson = url => JSON.parse(meteredFetch_(url).getContentText());

const getSheet = name => SpreadsheetApp.openById(spreadsheetId_()).getSheetByName(name);

const scriptProperty_ = name =>
  PropertiesService.getScriptProperties().getProperty(name);

// Helper to convert 2D array from a sheet to an array of objects
const sheetValuesToObjects = values => {
  const headers = values.shift();
  return values.map(row =>
    headers.reduce((obj, header, index) => {
      obj[header] = row[index];
      return obj;
    }, {})
  );
};

export { FLAG_VALUE, fetchJson, getSheet, scriptProperty_, sheetValuesToObjects, spreadsheetId_ };

// --- UrlFetch usage meter ---
// Counts UrlFetchApp.fetch/fetchAll per Pacific-time day
// (urlfetch_count_YYYY-MM-DD in script properties, 14 days kept).
// Counts are buffered in memory for the life of one execution and
// written to script properties only on flush: when 50 are pending,
// when a fetch happens 10+ seconds after the first pending count
// AND at least 20 are pending, before urlfetch_stats is read
// (regardless of the pending count), and at the exit of the main
// entry points only when at least 20 are pending
// (flushUrlFetchCountAtExit_ in a finally). A flush is one
// getProperty + one setProperty per pending day (normally one day),
// under the script lock so concurrent executions cannot overwrite
// each other's increment; if the lock cannot be taken quickly the
// pending counts are discarded instead of blocking.
// Best-effort undercounting is accepted by design: an execution that
// fetched fewer than 20 times writes nothing at exit (its counts are
// discarded, so small executions cause no Properties read/write at
// all), and lock contention discards counts too. The meter therefore
// reports a lower bound, never an exact total. Metering failures
// never block the real request, and metering itself uses no
// UrlFetch. Pending counts that could not be flushed for other
// reasons stay in memory and are retried on a later flush.
var urlFetchPending_ = {};
var urlFetchPendingTotal_ = 0;
var urlFetchPendingSince_ = 0;
function urlFetchPacificDate_(date) {
  date = date || new Date();
  try {
    if (typeof Utilities !== 'undefined' && Utilities && Utilities.formatDate) {
      return Utilities.formatDate(date, 'America/Los_Angeles', 'yyyy-MM-dd');
    }
  } catch (e) { /* fall through */ }
  var parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
  var part = function (t) { return parts.find(function (p) { return p.type === t; }).value; };
  return part('year') + '-' + part('month') + '-' + part('day');
}
function discardUrlFetchPending_() {
  urlFetchPending_ = {};
  urlFetchPendingTotal_ = 0;
  urlFetchPendingSince_ = 0;
}
export function flushUrlFetchCount_() {
  var lock = null;
  var locked = false;
  try {
    if (urlFetchPendingTotal_ <= 0) return;
    // Serialize the get+set below across concurrent executions so
    // increments cannot overwrite each other. Short tryLock only:
    // metering must not block the real work, so on contention the
    // pending counts are discarded (best-effort undercount). Where
    // LockService is unavailable (unit tests), flush unlocked.
    try {
      if (typeof LockService !== 'undefined' && LockService
          && typeof LockService.getScriptLock === 'function') {
        lock = LockService.getScriptLock();
        if (lock && typeof lock.tryLock === 'function') {
          if (!lock.tryLock(1000)) {
            discardUrlFetchPending_();
            return;
          }
          locked = true;
        }
      }
    } catch (e) { lock = null; locked = false; }
    try {
      var props = PropertiesService.getScriptProperties();
      Object.keys(urlFetchPending_).forEach(function (day) {
        var n = urlFetchPending_[day];
        var key = 'urlfetch_count_' + day;
        var current = parseInt(props.getProperty(key), 10);
        props.setProperty(key, String((isFinite(current) && current > 0 ? current : 0) + n));
        delete urlFetchPending_[day];
        urlFetchPendingTotal_ -= n;
      });
      urlFetchPendingSince_ = 0;
      try {
        if (props.getProperties && props.deleteProperty) {
          var today = urlFetchPacificDate_();
          var cutoffDate = new Date(today + 'T00:00:00Z');
          cutoffDate.setUTCDate(cutoffDate.getUTCDate() - 13);
          var cutoff = cutoffDate.toISOString().slice(0, 10);
          Object.keys(props.getProperties()).forEach(function (k) {
            var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
            if (m && m[1] < cutoff) props.deleteProperty(k);
          });
        }
      } catch (e) { /* cleanup is best-effort */ }
    } finally {
      if (locked && lock && typeof lock.releaseLock === 'function') {
        try { lock.releaseLock(); } catch (e) { /* ignore */ }
      }
    }
  } catch (e) {
    // Keep whatever is still pending; retry on a later flush, but not
    // on every fetch in between.
    urlFetchPendingSince_ = Date.now();
  }
}
// Entry-point exit flush: only 20+ pending counts are worth a
// Properties read/write. Fewer are discarded, so an execution that
// fetched once (or a handful of times) touches Properties not at
// all for metering. Best-effort undercount by design (see above);
// urlfetch_stats still flushes regardless of the count.
// Flush minimum is 1 (2026-12-28): with a minimum of 20, small
// executions dropped their counts, so recorded totals could not
// explain account-wide UrlFetch quota exhaustion (ai-gas #64).
export function flushUrlFetchCountAtExit_() {
  try {
    if (urlFetchPendingTotal_ < 1) {
      discardUrlFetchPending_();
      return;
    }
  } catch (e) { /* fall through to the flush below */ }
  flushUrlFetchCount_();
}
export function recordUrlFetch_(count) {
  try {
    var n = Math.floor(Number(count == null ? 1 : count));
    if (!isFinite(n) || n <= 0) return;
    var now = Date.now();
    if (urlFetchPendingTotal_ <= 0) urlFetchPendingSince_ = now;
    var day = urlFetchPacificDate_();
    urlFetchPending_[day] = (urlFetchPending_[day] || 0) + n;
    urlFetchPendingTotal_ += n;
    if (urlFetchPendingTotal_ >= 50
        || (urlFetchPendingTotal_ >= 1 && now - urlFetchPendingSince_ >= 10000)) {
      flushUrlFetchCount_();
    }
  } catch (e) { /* metering only */ }
}
export function meteredFetch_() {
  recordUrlFetch_(1);
  return UrlFetchApp.fetch.apply(UrlFetchApp, arguments);
}
export function meteredFetchAll_(requests) {
  recordUrlFetch_(requests && requests.length ? requests.length : 0);
  return UrlFetchApp.fetchAll(requests);
}
export function urlFetchStats_() {
  flushUrlFetchCount_();
  var counts = {};
  try {
    var all = PropertiesService.getScriptProperties().getProperties();
    Object.keys(all).forEach(function (k) {
      var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
      if (m) counts[m[1]] = parseInt(all[k], 10) || 0;
    });
  } catch (e) { /* empty */ }
  // Anything still pending could not be flushed; count it in memory
  // so the readout is not short by that much.
  Object.keys(urlFetchPending_).forEach(function (day) {
    counts[day] = (counts[day] || 0) + urlFetchPending_[day];
  });
  return counts;
}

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
// Counts UrlFetchApp.fetch/fetchAll per Pacific-time day in script
// properties (urlfetch_count_YYYY-MM-DD, 14 days kept). Best-effort:
// metering failures never block the real request.
export function urlFetchPacificDate_(date) {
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
export function recordUrlFetch_(count) {
  try {
    var n = Math.floor(Number(count == null ? 1 : count));
    if (!isFinite(n) || n <= 0) return;
    var props = PropertiesService.getScriptProperties();
    var today = urlFetchPacificDate_();
    var key = 'urlfetch_count_' + today;
    var current = parseInt(props.getProperty(key), 10);
    props.setProperty(key, String((isFinite(current) && current > 0 ? current : 0) + n));
    if (props.getProperties && props.deleteProperty) {
      var cutoffDate = new Date(today + 'T00:00:00Z');
      cutoffDate.setUTCDate(cutoffDate.getUTCDate() - 13);
      var cutoff = cutoffDate.toISOString().slice(0, 10);
      Object.keys(props.getProperties()).forEach(function (k) {
        var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
        if (m && m[1] < cutoff) props.deleteProperty(k);
      });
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
  var counts = {};
  try {
    var all = PropertiesService.getScriptProperties().getProperties();
    Object.keys(all).forEach(function (k) {
      var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
      if (m) counts[m[1]] = parseInt(all[k], 10) || 0;
    });
  } catch (e) { /* empty */ }
  return counts;
}
export function urlFetchStatsResponse_(e) {
  var action = e && e.parameter && e.parameter.action;
  if (!action && e && e.postData && e.postData.contents) {
    try { action = JSON.parse(e.postData.contents).action; } catch (err) { /* ignore */ }
  }
  if (action !== 'urlfetch_stats') return null;
  return ContentService.createTextOutput(JSON.stringify({ ok: true, counts: urlFetchStats_() }))
    .setMimeType(ContentService.MimeType.JSON);
}

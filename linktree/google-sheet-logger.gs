/**
 * School of Social link page -> Google Sheet logger (v2).
 *
 * To update an existing deployment WITHOUT changing the URL:
 * 1. Open the sheet > Extensions > Apps Script. Select all, delete, paste this file, Save.
 * 2. Deploy > Manage deployments > pencil icon (Edit) > Version: "New version" > Deploy.
 *
 * New answers get their own column automatically. Columns are matched by their header text,
 * so you can reorder or rename the core columns listed in ALIASES without breaking anything.
 *
 * Tabs: Dashboard (formulas), Applications (one row per person), Clicks (one row per visit or tap).
 */

// field key sent by the page -> column header in the sheet
var FIELDS = {
  first: 'First name', last: 'Last name', email: 'Email', phone: 'Phone', country: 'Country',
  platform: 'Platform', handle: 'Profile link', budget: 'Monthly budget', timeline: 'Start timeline',
  revenue: 'Monthly revenue', funds: 'Funds set aside (if under $10K)', invested: 'Invested in coaching before',
  decider: 'Decision maker', role: 'Role', audience: 'Audience', goal: 'Goal', blocker: 'Biggest blocker'
};
// older header names still accepted
var ALIASES = { 'Profile link': ['Account'] };
var CLICK_HEADERS = ['Time', 'Event', 'Visitor ID', 'Device', 'Referrer'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (d.type === 'click') {
      var c = ss.getSheetByName('Clicks') || ss.insertSheet('Clicks');
      if (c.getLastRow() === 0) c.appendRow(CLICK_HEADERS);
      c.appendRow([new Date(), d.event, d.visitor || '', d.device || '', d.ref || '']);
    } else if (d.type === 'app') {
      upsertApp_(ss.getSheetByName('Applications') || ss.insertSheet('Applications'), d);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function headerMap_(sh) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var h = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var m = {};
  h.forEach(function (name, i) { if (name !== '') m[String(name)] = i + 1; });
  return m;
}

// find a column by header (or alias); add it at the end if missing
function col_(sh, m, name) {
  if (m[name]) return m[name];
  var alts = ALIASES[name] || [];
  for (var i = 0; i < alts.length; i++) if (m[alts[i]]) return m[alts[i]];
  var n = sh.getLastColumn() + 1;
  if (n > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  sh.getRange(1, n).setValue(name).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#222222');
  m[name] = n;
  return n;
}

function upsertApp_(sh, d) {
  var now = new Date();
  var m = headerMap_(sh);
  var idCol = col_(sh, m, 'ID');
  var found = sh.getRange(1, idCol, Math.max(sh.getLastRow(), 1), 1)
    .createTextFinder(String(d.id)).matchEntireCell(true).findNext();
  var row = found ? found.getRow() : sh.getLastRow() + 1;

  function get(name) { return sh.getRange(row, col_(sh, m, name)).getValue(); }
  function put(name, val) { if (val !== undefined && val !== null && val !== '') sh.getRange(row, col_(sh, m, name)).setValue(val); }

  put('ID', d.id);
  put('Status', d.status || (found ? '' : 'Started'));
  if (d.status) put('Why not qualified', d.status === 'Qualified' ? '-' : (d.reasons || ''));
  var f = d.fields || {};
  Object.keys(FIELDS).forEach(function (k) { put(FIELDS[k], f[k]); });
  var prev = parseInt(get('Furthest step'), 10) || 0;
  put('Furthest step', Math.max(prev, Number(d.step) || 0) + ' of 4');
  put('Clicked "Pick a time"', d.booked ? 'Yes' : (found ? '' : 'No'));
  if (!found) put('Started', now);
  put('Last update', now);
  put('Source', d.source);
}

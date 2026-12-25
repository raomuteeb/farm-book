/**
 * Farm book: Google Apps Script back end.
 * Stores every list in a tab of the Google Sheet this script is attached to.
 * Source: github.com/raomuteeb/farm-book
 * @OnlyCurrentDoc
 */

// The app's page is loaded from GitHub so updates arrive without pasting code.
// Script property GITHUB_TOKEN holds a read-only key for the repository.
// If GitHub can't be reached, the Index.html saved in this project is used instead.
var REPO_ = 'raomuteeb/farm-book';
var BRANCH_ = 'main';

function page_(fresh) {
  var cache = CacheService.getScriptCache();
  if (!fresh) {
    var hit = cache.get('page');
    if (hit) return hit;
  }
  try {
    var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
    var headers = { Accept: 'application/vnd.github.raw' };
    if (token) headers.Authorization = 'Bearer ' + token.trim();
    var res = UrlFetchApp.fetch('https://api.github.com/repos/' + REPO_ + '/contents/Index.html?ref=' + BRANCH_,
      { headers: headers, muteHttpExceptions: true });
    if (res.getResponseCode() === 200) {
      var html = res.getContentText();
      if (html.indexOf('<html') >= 0) {
        try { cache.put('page', html, 300); } catch (e) { /* too large to cache: fine */ }
        return html;
      }
    }
  } catch (e) { /* fall back below */ }
  return HtmlService.createHtmlOutputFromFile('Index').getContent();
}

function doGet(e) {
  var fresh = e && e.parameter && e.parameter.fresh;
  return HtmlService.createHtmlOutput(page_(fresh))
    .setTitle('Farm book')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run from the editor to check that GitHub can be reached. */
function testGitHub() {
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  var res = UrlFetchApp.fetch('https://api.github.com/repos/' + REPO_ + '/contents/Index.html?ref=' + BRANCH_,
    { headers: { Accept: 'application/vnd.github.raw', Authorization: 'Bearer ' + (token || '').trim() }, muteHttpExceptions: true });
  Logger.log(res.getResponseCode() === 200 ? 'GitHub works: the app will load its latest version.' :
    'GitHub answered ' + res.getResponseCode() + '. Check the GITHUB_TOKEN script property.');
}

function book_() {
  var ss = SpreadsheetApp.getActive();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return SpreadsheetApp.openById(id);
}

/** Run this once from the editor: it links the app to this sheet and asks for permission. */
function setup() {
  var ss = SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone('Asia/Karachi');
  Logger.log('Farm book is linked to: ' + ss.getName());
}

function sheet_(name, create) {
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh && create) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1).setValue('ID').setFontWeight('bold');
    sh.setFrozenRows(1);
    // Remove the empty starter tab once real tabs exist.
    var first = ss.getSheetByName('Sheet1');
    if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  }
  return sh;
}

function headers_(sh) {
  var n = sh.getLastColumn();
  return n ? sh.getRange(1, 1, 1, n).getValues()[0].map(String) : [];
}

function ensureCols_(sh, keys) {
  var h = headers_(sh);
  var miss = keys.filter(function (k) { return h.indexOf(k) < 0; });
  if (miss.length) {
    sh.getRange(1, h.length + 1, 1, miss.length).setValues([miss]).setFontWeight('bold');
    h = h.concat(miss);
  }
  return h;
}

var FORMATS_ = { text: '@', date: 'yyyy-mm-dd', month: 'yyyy-mm'};

function formatCols_(sh, h, fmt, row, count) {
  h.forEach(function (k, i) {
    var f = fmt && FORMATS_[fmt[k]];
    if (f) sh.getRange(row, i + 1, count, 1).setNumberFormat(f);
  });
}

function canEdit_() {
  try {
    var me = Session.getActiveUser().getEmail();
    var ss = book_();
    if (!me) return true;
    if (ss.getOwner() && ss.getOwner().getEmail() === me) return true;
    return ss.getEditors().some(function (u) { return u.getEmail() === me; });
  } catch (e) {
    return true;
  }
}

// Column names that changed between versions: [tab, old name, new name].
var RENAMES_ = [
  ['Milk', 'Litres', 'Milk (kg)'],
  ['Milk sales', 'Litres', 'Milk (kg)'],
  ['Milk sales', 'Rate (Rs per litre)', 'Rate (Rs per kg)'],
  ['Milk buyers', 'Usual rate (Rs per litre)', 'Usual rate (Rs per kg)']
];

function renameColumns_(ss) {
  RENAMES_.forEach(function (x) {
    var sh = ss.getSheetByName(x[0]);
    if (!sh) return;
    var h = headers_(sh);
    var from = h.indexOf(x[1]), to = h.indexOf(x[2]);
    if (from < 0) return;
    if (to < 0) { sh.getRange(1, from + 1).setValue(x[2]); return; }
    // Both exist: move old values into empty cells of the new column, then drop the old column.
    var n = sh.getLastRow() - 1;
    if (n > 0) {
      var oldV = sh.getRange(2, from + 1, n, 1).getValues();
      var newR = sh.getRange(2, to + 1, n, 1), newV = newR.getValues();
      newR.setValues(newV.map(function (v, i) { return [v[0] === '' ? oldV[i][0] : v[0]]; }));
    }
    sh.deleteColumn(from + 1);
  });
}

/** Read every tab the page asks for. */
function getAll(tabs) {
  var ss = book_();
  try { withLock_(function () { renameColumns_(ss); }); } catch (e) { /* view-only people can't rename; the page reads old names too */ }
  var tz = ss.getSpreadsheetTimeZone();
  var out = {};
  tabs.forEach(function (t) {
    var sh = ss.getSheetByName(t);
    if (!sh || sh.getLastRow() < 2) { out[t] = []; return; }
    var v = sh.getDataRange().getValues();
    var h = v.shift().map(String);
    out[t] = v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
      var o = {};
      h.forEach(function (k, i) {
        var x = r[i];
        if (x instanceof Date) x = Utilities.formatDate(x, tz, 'yyyy-MM-dd');
        o[k] = x;
      });
      return o;
    });
  });
  return { data: out, url: ss.getUrl(), readOnly: !canEdit_() };
}

function findRow_(sh, col, value) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, col, last - 1, 1).getValues();
  var rows = [];
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(value)) rows.push(i + 2);
  return rows;
}

function withLock_(fn) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Add or update one row, matched by its ID. */
function saveRow(tab, row, fmt) {
  return withLock_(function () {
    var sh = sheet_(tab, true);
    var h = ensureCols_(sh, Object.keys(row));
    var at = findRow_(sh, 1, row['ID'])[0];
    var old = at ? sh.getRange(at, 1, 1, h.length).getValues()[0] : [];
    var r = at || sh.getLastRow() + 1;
    var vals = h.map(function (k, i) { return k in row ? row[k] : (old[i] === undefined ? '' : old[i]); });
    formatCols_(sh, h, fmt, r, 1);
    sh.getRange(r, 1, 1, h.length).setValues([vals]);
    return true;
  });
}

function deleteRow(tab, id) {
  return withLock_(function () {
    var sh = sheet_(tab, false);
    if (!sh) return true;
    findRow_(sh, 1, id).reverse().forEach(function (r) { sh.deleteRow(r); });
    return true;
  });
}

/** Replace all rows that belong to one record (used for milk). */
function replaceRecord(tab, rec, rows, fmt) {
  return withLock_(function () {
    var sh = sheet_(tab, true);
    var keys = ['ID', 'Record'];
    rows.forEach(function (o) { Object.keys(o).forEach(function (k) { if (keys.indexOf(k) < 0) keys.push(k); }); });
    var h = ensureCols_(sh, keys);
    findRow_(sh, h.indexOf('Record') + 1, rec).reverse().forEach(function (r) { sh.deleteRow(r); });
    if (rows.length) {
      var start = sh.getLastRow() + 1;
      formatCols_(sh, h, fmt, start, rows.length);
      sh.getRange(start, 1, rows.length, h.length).setValues(rows.map(function (o) {
        return h.map(function (k) { return k in o ? o[k] : ''; });
      }));
    }
    return true;
  });
}

function deleteRecord(tab, rec) {
  return withLock_(function () {
    var sh = sheet_(tab, false);
    if (!sh) return true;
    var col = headers_(sh).indexOf('Record') + 1;
    if (col) findRow_(sh, col, rec).reverse().forEach(function (r) { sh.deleteRow(r); });
    return true;
  });
}

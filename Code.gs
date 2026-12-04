/**
 * Household app backend (Google Apps Script, bound to your workbook).
 *
 * - Adds three tabs: Inventory, ToBuy_Manual, Locations. It never touches
 *   Master_Log or Online_Prices.
 * - Every row has a stable ID in column A. Rows typed directly in the sheet
 *   get an ID the next time the app syncs.
 * - The app talks to this script with a secret token (Script Properties > TOKEN).
 * - No triggers. The app recalculates the automatic To Buy list on every sync.
 */

var SCHEMA = {
  item: {
    tab: 'Inventory', req: 'name',
    cols: [['id', 'ID', 's'], ['name', 'Product', 's'], ['brand', 'Brand', 's'],
           ['cat', 'Category', 's'], ['loc', 'Location', 's'], ['qty', 'Quantity', 'n'],
           ['unit', 'Unit', 's'], ['min', 'Min quantity', 'n'], ['exp', 'Expiry date', 'd'],
           ['opened', 'Opened', 'b'], ['dopened', 'Date opened', 'd'], ['notes', 'Notes', 's']]
  },
  manual: {
    tab: 'ToBuy_Manual', req: 'name',
    cols: [['id', 'ID', 's'], ['name', 'Item', 's'], ['note', 'Note', 's'], ['done', 'Done', 'b']]
  }
};
var LOC_TAB = 'Locations';
var VERSION = 'hv-2026-12-02.1'; // the app's Test connection compares this
var DEFAULT_LOCS = ['Bathroom', 'Pantry', 'Fridge', 'Freezer', 'Cleaning Cupboard', 'Medicine Cabinet'];

/* ---------- One-time setup (run from the editor) ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (k) {
    var S = SCHEMA[k];
    var sh = ss.getSheetByName(S.tab) || ss.insertSheet(S.tab);
    var head = S.cols.map(function (c) { return c[1]; });
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    S.cols.forEach(function (c, i) {
      if (c[2] === 'd') sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    });
    sh.setColumnWidth(1, 90);
  });
  var ls = ss.getSheetByName(LOC_TAB) || ss.insertSheet(LOC_TAB);
  ls.getRange(1, 1).setValue('Location').setFontWeight('bold');
  ls.setFrozenRows(1);
  if (ls.getLastRow() < 2) {
    ls.getRange(2, 1, DEFAULT_LOCS.length, 1).setValues(DEFAULT_LOCS.map(function (l) { return [l]; }));
  }
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TOKEN')) props.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('Setup done. Your token is: ' + props.getProperty('TOKEN'));
}

/** Run this any time you need to see (or copy) your token again. */
function showToken() {
  Logger.log('Token: ' + PropertiesService.getScriptProperties().getProperty('TOKEN'));
}

/* ---------- Web app entry points ---------- */

function doGet() {
  return json_({ ok: true, info: 'Homeventory backend is running.', version: VERSION });
}

function doPost(e) {
  var out;
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var token = PropertiesService.getScriptProperties().getProperty('TOKEN');
    if (!token || !safeEq_(String(b.token || ''), token)) throw new Error('Unauthorized');
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { out = route_(b); } finally { lock.releaseLock(); }
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function safeEq_(a, b) {
  if (a.length !== b.length) return false;
  var d = 0;
  for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}

function route_(b) {
  switch (b.op) {
    case 'ping': return { ok: true, version: VERSION };
    case 'list': return list_();
    case 'upsert': upsert_(kind_(b.kind), b.row); return { ok: true };
    case 'delete': delete_(kind_(b.kind), b.id); return { ok: true };
    case 'clearDone': clearDone_(); return { ok: true };
    case 'setLocs': setLocs_(b.list); return { ok: true };
    case 'renameLoc': renameLoc_(b.from, b.to); return { ok: true };
    default: throw new Error('Unknown operation');
  }
}

function kind_(k) {
  if (!SCHEMA[k]) throw new Error('Unknown kind');
  return k;
}

/* ---------- Sheet helpers ---------- */

function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Tab "' + name + '" not found. Run setup() once in Apps Script.');
  return sh;
}

function read_(S) {
  var sh = sheet_(S.tab), n = sh.getLastRow();
  return { sh: sh, vals: n < 2 ? [] : sh.getRange(2, 1, n - 1, S.cols.length).getValues() };
}

function fromCell_(type, v) {
  if (type === 'n') {
    if (v === '' || v === null) return '';
    var n = Number(v);
    return isNaN(n) ? '' : n;
  }
  if (type === 'b') return v === true || /^true$/i.test(String(v).trim());
  if (type === 'd') {
    if (Object.prototype.toString.call(v) === '[object Date]') {
      return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    }
    return String(v).trim();
  }
  return String(v === null || v === undefined ? '' : v).trim();
}

function toCell_(type, v) {
  if (type === 'n') {
    if (v === '' || v === null || v === undefined) return '';
    var n = Number(v);
    return isNaN(n) ? '' : n;
  }
  if (type === 'b') return v === true || /^true$/i.test(String(v));
  return String(v === null || v === undefined ? '' : v).trim();
}

function newId_(kind) {
  return (kind === 'item' ? 'i_' : 'm_') + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

/* ---------- Operations ---------- */

function list_() {
  var res = { ok: true, items: [], manual: [], locs: [] };
  ['item', 'manual'].forEach(function (k) {
    var S = SCHEMA[k], r = read_(S), reqIdx = 0;
    S.cols.forEach(function (c, i) { if (c[0] === S.req) reqIdx = i; });
    r.vals.forEach(function (row, i) {
      if (!String(row[reqIdx]).trim()) return;
      var id = String(row[0]).trim();
      if (!id) {
        id = newId_(k);
        r.sh.getRange(i + 2, 1).setValue(id);
        row[0] = id;
      }
      var o = {};
      S.cols.forEach(function (c, j) { o[c[0]] = fromCell_(c[2], row[j]); });
      res[k === 'item' ? 'items' : 'manual'].push(o);
    });
  });
  var ls = sheet_(LOC_TAB), n = ls.getLastRow();
  if (n >= 2) {
    ls.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) {
      var v = String(r[0]).trim();
      if (v && res.locs.indexOf(v) < 0) res.locs.push(v);
    });
  }
  return res;
}

function upsert_(kind, row) {
  var S = SCHEMA[kind];
  if (!row || !row.id) throw new Error('Missing id');
  var r = read_(S), sh = r.sh, idx = -1;
  for (var i = 0; i < r.vals.length; i++) { if (String(r.vals[i][0]) === String(row.id)) { idx = i; break; } }
  var rowNum;
  if (idx < 0) {
    rowNum = Math.max(sh.getLastRow(), 1) + 1;
    if (rowNum > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    var base = S.cols.map(function (c) {
      return c[0] === 'id' ? row.id : toCell_(c[2], row[c[0]]);
    });
    sh.getRange(rowNum, 1, 1, S.cols.length).setValues([base]);
    S.cols.forEach(function (c, j) {
      if (c[2] === 'b') {
        var cell = sh.getRange(rowNum, j + 1);
        cell.insertCheckboxes();
        cell.setValue(toCell_('b', row[c[0]]));
      }
    });
    return;
  }
  rowNum = idx + 2;
  S.cols.forEach(function (c, j) {
    if (j === 0 || !Object.prototype.hasOwnProperty.call(row, c[0])) return;
    var cell = sh.getRange(rowNum, j + 1);
    if (c[2] === 'b') cell.insertCheckboxes();
    cell.setValue(toCell_(c[2], row[c[0]]));
  });
}

function delete_(kind, id) {
  var S = SCHEMA[kind], r = read_(S);
  for (var i = 0; i < r.vals.length; i++) {
    if (String(r.vals[i][0]) === String(id)) { r.sh.deleteRow(i + 2); return; }
  }
}

function clearDone_() {
  var S = SCHEMA.manual, r = read_(S), doneIdx = 3;
  for (var i = r.vals.length - 1; i >= 0; i--) {
    if (fromCell_('b', r.vals[i][doneIdx])) r.sh.deleteRow(i + 2);
  }
}

function setLocs_(list) {
  if (!Array.isArray(list)) throw new Error('Bad list');
  var ls = sheet_(LOC_TAB), n = ls.getLastRow();
  if (n >= 2) ls.getRange(2, 1, n - 1, 1).clearContent();
  var clean = [];
  list.forEach(function (l) { l = String(l).trim(); if (l && clean.indexOf(l) < 0) clean.push(l); });
  if (clean.length) ls.getRange(2, 1, clean.length, 1).setValues(clean.map(function (l) { return [l]; }));
}

function renameLoc_(from, to) {
  to = String(to || '').trim();
  if (!from || !to) throw new Error('Bad name');
  var ls = sheet_(LOC_TAB), n = ls.getLastRow();
  if (n >= 2) {
    var rng = ls.getRange(2, 1, n - 1, 1), v = rng.getValues();
    rng.setValues(v.map(function (r) { return [String(r[0]).trim() === from ? to : r[0]]; }));
  }
  var S = SCHEMA.item, r = read_(S), locCol = 4;
  if (r.vals.length) {
    var rg = r.sh.getRange(2, locCol + 1, r.vals.length, 1);
    rg.setValues(r.vals.map(function (row) { return [String(row[locCol]).trim() === from ? to : row[locCol]]; }));
  }
}

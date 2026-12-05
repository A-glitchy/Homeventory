/**
 * Homeventory backend (Google Apps Script, bound to your workbook).
 *
 * Tabs it uses: Inventory, ToBuy_Manual, Locations (never Master_Log / Online_Prices).
 * Columns are found by their header text, so inserting or moving columns is safe.
 * Original columns (Quantity, Min quantity, Opened) are kept and never written by the app.
 * New columns: Unopened qty, Opened qty, Restock basis, Restock at.
 *
 * Safety rules enforced here:
 *  - A quantity is only ever a valid number >= 0, or blank (unknown). Text such as "4 cans"
 *    is reported as unreadable and is never converted to 0 or silently parsed.
 *  - Writes carry the row version the app last read. If the row changed since, the write is refused.
 *  - A valid quantity is never overwritten by blank/unreadable data, and never goes below 0.
 */

var VERSION = 'hv-2026-12-05.2';
var LOC_TAB = 'Locations';
var DEFAULT_LOCS = ['Bathroom', 'Pantry', 'Fridge', 'Freezer', 'Cleaning Cupboard', 'Medicine Cabinet'];

// types: s text, d date text, b checkbox, q quantity (number >= 0 or blank), k basis, x legacy (never written)
var SCHEMA = {
  item: {
    tab: 'Inventory', req: 'name',
    cols: [['id', 'ID', 's'], ['name', 'Product', 's'], ['brand', 'Brand', 's'], ['cat', 'Category', 's'],
           ['loc', 'Location', 's'], ['legacyQty', 'Quantity', 'x'], ['unit', 'Unit', 's'],
           ['legacyMin', 'Min quantity', 'x'], ['exp', 'Expiry date', 'd'], ['legacyOpened', 'Opened', 'x'],
           ['dopened', 'Date opened', 'd'], ['notes', 'Notes', 's'],
           ['uq', 'Unopened qty', 'q'], ['oq', 'Opened qty', 'q'], ['basis', 'Restock basis', 'k'], ['rst', 'Restock at', 'q']]
  },
  manual: {
    tab: 'ToBuy_Manual', req: 'name',
    cols: [['id', 'ID', 's'], ['name', 'Item', 's'], ['note', 'Note', 's'], ['done', 'Done', 'b']]
  }
};

/* ---------- One-time setup (new workbooks) ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (k) {
    var S = SCHEMA[k], sh = ss.getSheetByName(S.tab);
    if (!sh) {
      sh = ss.insertSheet(S.tab);
      var head = S.cols.map(function (c) { return c[1]; });
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  var ls = ss.getSheetByName(LOC_TAB) || ss.insertSheet(LOC_TAB);
  if (ls.getLastRow() < 1) ls.getRange(1, 1).setValue('Location').setFontWeight('bold');
  if (ls.getLastRow() < 2) ls.getRange(2, 1, DEFAULT_LOCS.length, 1).setValues(DEFAULT_LOCS.map(function (l) { return [l]; }));
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TOKEN')) props.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('Setup done. Your token is: ' + props.getProperty('TOKEN'));
}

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
    if (!token || !safeEq_(String(b.token || ''), token)) throw err_('Unauthorized', 'AUTH');
    var lock = LockService.getScriptLock();
    try { lock.waitLock(20000); } catch (x) { throw err_('The sheet is busy, try again', 'LOCKED'); }
    try { out = route_(b); } finally { lock.releaseLock(); }
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err), code: err && err.code || 'ERROR' };
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function err_(msg, code) { var e = new Error(msg); e.code = code; return e; }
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
    case 'upsert': return b.kind === 'item' ? upsertItem_(b.row, b.ver) : upsertManual_(b.row);
    case 'adjust': return adjust_(b.id, Number(b.du) || 0, Number(b.dq) || 0, b.ver);
    case 'delete': delete_(kind_(b.kind), b.id); return { ok: true };
    case 'clearDone': clearDone_(); return { ok: true };
    case 'setLocs': setLocs_(b.list); return { ok: true };
    case 'renameLoc': renameLoc_(b.from, b.to); return { ok: true };
    default: throw err_('Unknown operation', 'UNKNOWN_OP');
  }
}
function kind_(k) { if (!SCHEMA[k]) throw err_('Unknown kind', 'INVALID'); return k; }

/* ---------- Parsing (strict) ---------- */

function normDigits_(s) {
  return String(s)
    .replace(/[\u06F0-\u06F9]/g, function (c) { return c.charCodeAt(0) - 0x06F0; })
    .replace(/[\u0660-\u0669]/g, function (c) { return c.charCodeAt(0) - 0x0660; })
    .replace(/\u066B/g, '.').replace(/\u066C/g, ',');
}

/** -> {s:'blank'} | {s:'num', v} | {s:'bad', raw}. Blank is NOT zero. */
function parseQ_(v) {
  if (v === '' || v === null || v === undefined) return { s: 'blank' };
  if (typeof v === 'number') return (isFinite(v) && v >= 0) ? { s: 'num', v: v } : { s: 'bad', raw: String(v) };
  if (typeof v === 'boolean' || Object.prototype.toString.call(v) === '[object Date]') return { s: 'bad', raw: String(v) };
  var t = normDigits_(v).trim();
  if (t === '') return { s: 'blank' };
  if (/^\d+(\.\d+)?$/.test(t)) return { s: 'num', v: Number(t) };
  if (/^\d+,\d{1,2}$/.test(t)) return { s: 'num', v: Number(t.replace(',', '.')) };
  return { s: 'bad', raw: String(v).trim() };
}

function parseBasis_(v) {
  var t = String(v === null || v === undefined ? '' : v).trim().toLowerCase();
  if (t === '') return { s: 'blank' };
  if (t === 'unopened') return { s: 'ok', v: 'Unopened' };
  if (t === 'opened') return { s: 'ok', v: 'Opened' };
  return { s: 'bad', raw: String(v).trim() };
}

function round2_(n) { return Math.round(n * 100) / 100; }

function hash_(arr) {
  var s = JSON.stringify(arr), h = 5381;
  for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  return (h >>> 0).toString(36);
}

/* ---------- Sheet helpers (columns found by header) ---------- */

function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw err_('Tab "' + name + '" not found. Run setup() once in Apps Script.', 'SCHEMA');
  return sh;
}

function map_(sh, S) {
  var last = sh.getLastColumn(), head = last ? sh.getRange(1, 1, 1, last).getValues()[0] : [];
  var idx = {}, miss = [];
  S.cols.forEach(function (c) {
    var i = -1;
    for (var j = 0; j < head.length; j++) if (String(head[j]).trim().toLowerCase() === c[1].toLowerCase()) { i = j; break; }
    if (i < 0) miss.push(c[1]);
    idx[c[0]] = i;
  });
  if (miss.length) throw err_('Missing column(s) in ' + S.tab + ': ' + miss.join(', ') + '. Run v2_prepare() once in Apps Script.', 'SCHEMA');
  return { idx: idx, width: last };
}

function read_(S) {
  var sh = sheet_(S.tab), m = map_(sh, S), n = sh.getLastRow();
  return { sh: sh, m: m, vals: n < 2 ? [] : sh.getRange(2, 1, n - 1, m.width).getValues() };
}

function findRow_(r, id) {
  for (var i = 0; i < r.vals.length; i++) if (String(r.vals[i][r.m.idx.id]).trim() === String(id)) return i;
  return -1;
}

function newId_(kind) {
  return (kind === 'manual' ? 'm_' : 'i_') + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

function dateText_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(v === null || v === undefined ? '' : v).trim();
}

/* ---------- list ---------- */

function list_() {
  var res = { ok: true, items: [], manual: [], locs: [] };
  ['item', 'manual'].forEach(function (k) {
    var S = SCHEMA[k], r = read_(S), seen = {};
    r.vals.forEach(function (row, i) {
      if (!String(row[r.m.idx[S.req]]).trim()) return;
      var id = String(row[r.m.idx.id]).trim();
      if (!id || seen[id]) {                       // missing or duplicated ID: give this row a fresh one
        id = newId_(k);
        r.sh.getRange(i + 2, r.m.idx.id + 1).setValue(id);
        row[r.m.idx.id] = id;
      }
      seen[id] = true;
      var o = {};
      S.cols.forEach(function (c) {
        var v = row[r.m.idx[c[0]]], t = c[2];
        if (t === 's') o[c[0]] = String(v === null || v === undefined ? '' : v).trim();
        else if (t === 'd') o[c[0]] = dateText_(v);
        else if (t === 'b') o[c[0]] = v === true || /^true$/i.test(String(v).trim());
        else if (t === 'q') {
          var p = parseQ_(v);
          o[c[0]] = p.s === 'num' ? p.v : '';
          if (p.s === 'bad') { o.bad = o.bad || {}; o.bad[c[0]] = p.raw; }
        } else if (t === 'k') {
          var b = parseBasis_(v);
          o[c[0]] = b.s === 'ok' ? b.v : '';
          if (b.s === 'bad') { o.bad = o.bad || {}; o.bad[c[0]] = b.raw; }
        } else if (c[0] === 'legacyQty') o.qtyRaw = String(v === null || v === undefined ? '' : v).trim();
      });
      if (k === 'item') o.ver = hash_(row);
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

/* ---------- writes ---------- */

function upsertItem_(row, ver) {
  var S = SCHEMA.item;
  if (!row || !row.id) throw err_('Missing id', 'INVALID');
  var r = read_(S), sh = r.sh, m = r.m, i = findRow_(r, row.id);
  var has = function (k) { return Object.prototype.hasOwnProperty.call(row, k); };
  var inc = {};
  ['name', 'brand', 'cat', 'loc', 'unit', 'notes'].forEach(function (k) { if (has(k)) inc[k] = String(row[k] === null || row[k] === undefined ? '' : row[k]).trim(); });
  ['exp', 'dopened'].forEach(function (k) { if (has(k)) inc[k] = dateText_(row[k]); });
  ['uq', 'oq', 'rst'].forEach(function (k) {
    if (!has(k)) return;
    var p = parseQ_(row[k]);
    if (p.s === 'bad') throw err_('"' + p.raw + '" is not a valid number. Use Notes for text.', 'INVALID');
    inc[k] = p.s === 'num' ? p.v : '';
  });
  if (has('basis')) {
    var b = parseBasis_(row.basis);
    if (b.s === 'bad') throw err_('Restock basis must be Unopened or Opened.', 'INVALID');
    inc.basis = b.s === 'ok' ? b.v : '';
  }
  if (i < 0) {                                       // create
    if (!inc.name) throw err_('Product name is required', 'INVALID');
    var base = [];
    for (var j = 0; j < m.width; j++) base.push('');
    base[m.idx.id] = row.id;
    Object.keys(inc).forEach(function (k) { base[m.idx[k]] = inc[k]; });
    var rowNum = Math.max(sh.getLastRow(), 1) + 1;
    if (rowNum > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    sh.getRange(rowNum, 1, 1, m.width).setValues([base]);
    return { ok: true, ver: hash_(sh.getRange(rowNum, 1, 1, m.width).getValues()[0]) };
  }
  var cur = r.vals[i];
  if (ver && hash_(cur) !== ver) throw err_('This product was changed in the sheet since you last loaded it.', 'CONFLICT');
  ['uq', 'oq'].forEach(function (k) {                // never erase a valid stock number
    if (Object.prototype.hasOwnProperty.call(inc, k) && inc[k] === '' && parseQ_(cur[m.idx[k]]).s === 'num') {
      throw err_('Refused: this would erase a valid ' + (k === 'uq' ? 'unopened' : 'opened') + ' quantity.', 'REFUSED');
    }
  });
  Object.keys(inc).forEach(function (k) {
    if ((k === 'uq' || k === 'oq') && inc[k] === '') return;   // blank over blank/unreadable: leave the cell alone
    sh.getRange(i + 2, m.idx[k] + 1).setValue(inc[k]);
  });
  return { ok: true, ver: hash_(sh.getRange(i + 2, 1, 1, m.width).getValues()[0]) };
}

/** Add/subtract on the CURRENT sheet values. Refuses unknown quantities and negatives. */
function adjust_(id, du, dq, ver) {
  var S = SCHEMA.item, r = read_(S), m = r.m, i = findRow_(r, id);
  if (i < 0) throw err_('Product not found', 'NOTFOUND');
  var cur = r.vals[i];
  if (ver && hash_(cur) !== ver) throw err_('This product was changed in the sheet since you last loaded it.', 'CONFLICT');
  var u = parseQ_(cur[m.idx.uq]), o = parseQ_(cur[m.idx.oq]), nu = null, no = null;
  if (du) {
    if (u.s !== 'num') throw err_('The unopened quantity is blank or unreadable. Set it first.', 'UNKNOWN');
    nu = round2_(u.v + du);
    if (nu < 0) throw err_('Unopened quantity cannot go below 0.', 'NEGATIVE');
  }
  if (dq) {
    if (o.s !== 'num') throw err_('The opened quantity is blank or unreadable. Set it first.', 'UNKNOWN');
    no = round2_(o.v + dq);
    if (no < 0) throw err_('Opened quantity cannot go below 0.', 'NEGATIVE');
  }
  if (nu !== null) r.sh.getRange(i + 2, m.idx.uq + 1).setValue(nu);
  if (no !== null) r.sh.getRange(i + 2, m.idx.oq + 1).setValue(no);
  return { ok: true, ver: hash_(r.sh.getRange(i + 2, 1, 1, m.width).getValues()[0]) };
}

function upsertManual_(row) {
  var S = SCHEMA.manual;
  if (!row || !row.id) throw err_('Missing id', 'INVALID');
  var r = read_(S), sh = r.sh, m = r.m, i = findRow_(r, row.id);
  var has = function (k) { return Object.prototype.hasOwnProperty.call(row, k); };
  if (i < 0) {
    var base = [];
    for (var j = 0; j < m.width; j++) base.push('');
    base[m.idx.id] = row.id;
    base[m.idx.name] = String(row.name || '').trim();
    base[m.idx.note] = String(row.note || '').trim();
    base[m.idx.done] = false;
    if (!base[m.idx.name]) throw err_('Item name is required', 'INVALID');
    var rowNum = Math.max(sh.getLastRow(), 1) + 1;
    if (rowNum > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    sh.getRange(rowNum, 1, 1, m.width).setValues([base]);
    sh.getRange(rowNum, m.idx.done + 1).insertCheckboxes();
    sh.getRange(rowNum, m.idx.done + 1).setValue(row.done === true);
    return { ok: true };
  }
  if (has('name')) sh.getRange(i + 2, m.idx.name + 1).setValue(String(row.name).trim());
  if (has('note')) sh.getRange(i + 2, m.idx.note + 1).setValue(String(row.note).trim());
  if (has('done')) {
    var c = sh.getRange(i + 2, m.idx.done + 1);
    c.insertCheckboxes();
    c.setValue(row.done === true);
  }
  return { ok: true };
}

function delete_(kind, id) {
  var r = read_(SCHEMA[kind]), i = findRow_(r, id);
  if (i >= 0) r.sh.deleteRow(i + 2);
}

function clearDone_() {
  var r = read_(SCHEMA.manual);
  for (var i = r.vals.length - 1; i >= 0; i--) {
    var v = r.vals[i][r.m.idx.done];
    if (v === true || /^true$/i.test(String(v).trim())) r.sh.deleteRow(i + 2);
  }
}

function setLocs_(list) {
  if (!Array.isArray(list)) throw err_('Bad list', 'INVALID');
  var ls = sheet_(LOC_TAB), n = ls.getLastRow();
  if (n >= 2) ls.getRange(2, 1, n - 1, 1).clearContent();
  var clean = [];
  list.forEach(function (l) { l = String(l).trim(); if (l && clean.indexOf(l) < 0) clean.push(l); });
  if (clean.length) ls.getRange(2, 1, clean.length, 1).setValues(clean.map(function (l) { return [l]; }));
}

function renameLoc_(from, to) {
  to = String(to || '').trim();
  if (!from || !to) throw err_('Bad name', 'INVALID');
  var ls = sheet_(LOC_TAB), n = ls.getLastRow();
  if (n >= 2) {
    var rng = ls.getRange(2, 1, n - 1, 1), v = rng.getValues();
    rng.setValues(v.map(function (r) { return [String(r[0]).trim() === from ? to : r[0]]; }));
  }
  var r = read_(SCHEMA.item), c = r.m.idx.loc;
  if (r.vals.length) {
    r.sh.getRange(2, c + 1, r.vals.length, 1).setValues(r.vals.map(function (row) {
      return [String(row[c]).trim() === from ? to : row[c]];
    }));
  }
}

/* ======================================================================
 * MIGRATION to the Unopened / Opened model (run from the Apps Script editor)
 *   1) v2_prepare()  - dated backup, adds the new columns, writes a Migration_Preview tab.
 *                      It does NOT change any stock numbers.
 *   2) Review Migration_Preview (edit proposed values, tick "Apply?" where you agree).
 *   3) v2_apply()    - copies approved rows into the NEW columns, only into cells that are empty.
 * Original columns are never modified or deleted.
 * ====================================================================== */

var NEW_HEADERS = ['Unopened qty', 'Opened qty', 'Restock basis', 'Restock at'];

/** Pure function: decide what a legacy row would become. Only explicit statements are used. */
function migrateRow_(qty, flag, min) {
  var q = String(qty === null || qty === undefined ? '' : qty).trim();
  var f = String(flag === null || flag === undefined ? '' : flag).trim().toLowerCase();
  var fl = (f === 'yes' || f === 'true' || f === 'y') ? 'yes' : (f === 'no' || f === 'false' || f === 'n') ? 'no' : '';
  var s = normDigits_(q).toLowerCase().replace(/\s+/g, ' ').trim();
  var r = { u: '', o: '', basis: '', rst: '', status: 'Check', why: '' }, m;
  var num = function (x) { return Number(String(x).replace(',', '.')); };
  if (s === '') {
    r.why = 'No quantity entered.';
  } else if ((m = /^(\d+(?:[.,]\d{1,2})?)$/.exec(s))) {
    var n = num(m[1]);
    if (fl === 'no') { r.u = n; r.o = 0; r.status = 'Clear'; r.why = 'Plain number and Opened = No.'; }
    else if (fl === 'yes') {
      if (n === 1) { r.u = 0; r.o = 1; r.status = 'Review'; r.why = 'One item marked Opened: assumed it is the opened one.'; }
      else r.why = 'Several items and Opened = Yes: cannot tell how many are opened.';
    } else { r.u = n; r.status = 'Clear'; r.why = 'Plain number. Opened quantity was not stated, so it is left blank.'; }
  } else if ((m = /^(\d+) unopened[;,] ?(\d+) opened$/.exec(s))) {
    r.u = Number(m[1]); r.o = Number(m[2]); r.status = 'Clear'; r.why = 'Both counts stated explicitly.';
  } else if ((m = /^(\d+) unopened$/.exec(s))) {
    r.u = Number(m[1]); r.status = 'Clear';
    if (fl === 'no') { r.o = 0; r.why = 'Unopened stated; Opened = No, so opened is 0.'; }
    else r.why = 'Unopened stated; opened quantity left blank.';
  } else if ((m = /^(\d+) opened$/.exec(s))) {
    r.o = Number(m[1]); r.u = 0; r.status = 'Review'; r.why = 'Only opened items are listed: assumed no unopened. Please confirm.';
  } else {
    r.why = 'Text is not a simple "N unopened; N opened" form. Fix it in the app (Check quantity).';
  }
  var mp = parseQ_(min);
  if (mp.s === 'num' && r.status !== 'Check') {
    r.basis = 'Unopened'; r.rst = mp.v; r.status = 'Review';
    r.why += ' Old minimum copied as a temporary restock rule (Unopened). Review it.';
  } else if (mp.s !== 'blank') {
    r.why += ' Old minimum "' + String(min) + '" was not copied.';
  }
  return r;
}

function v2_prepare() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = sheet_('Inventory');
  var stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd_HHmm');
  var bk = sh.copyTo(ss);
  bk.setName('Inventory_backup_' + stamp);
  var last = sh.getLastColumn(), head = sh.getRange(1, 1, 1, last).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  NEW_HEADERS.forEach(function (h) {
    if (head.indexOf(h.toLowerCase()) < 0) {
      last += 1;
      sh.getRange(1, last).setValue(h).setFontWeight('bold');
      head.push(h.toLowerCase());
    }
  });
  var r = read_(SCHEMA.item), m = r.m;
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['Unopened', 'Opened'], true).setAllowInvalid(true).build();
  sh.getRange(2, m.idx.basis + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(rule);

  var out = [], ids = {};
  r.vals.forEach(function (row, i) {
    if (!String(row[m.idx.name]).trim()) return;
    var id = String(row[m.idx.id]).trim();
    if (!id || ids[id]) { id = newId_('item'); sh.getRange(i + 2, m.idx.id + 1).setValue(id); }
    ids[id] = true;
    var have = parseQ_(row[m.idx.uq]).s !== 'blank' || parseQ_(row[m.idx.oq]).s !== 'blank';
    var d = have ? { u: '', o: '', basis: '', rst: '', status: 'Skip', why: 'Already has Unopened/Opened values: left alone.' }
                 : migrateRow_(row[m.idx.legacyQty], row[m.idx.legacyOpened], row[m.idx.legacyMin]);
    out.push([id, row[m.idx.name], String(row[m.idx.legacyQty]), String(row[m.idx.legacyOpened]),
              d.u, d.o, d.basis, d.rst, d.status, d.why, d.status === 'Clear']);
  });
  var pv = ss.getSheetByName('Migration_Preview') || ss.insertSheet('Migration_Preview');
  pv.clear();
  var ph = ['ID', 'Product', 'Original quantity', 'Original Opened', 'Proposed unopened', 'Proposed opened',
            'Proposed basis', 'Proposed restock at', 'Status', 'Why', 'Apply?'];
  pv.getRange(1, 1, 1, ph.length).setValues([ph]).setFontWeight('bold');
  pv.setFrozenRows(1);
  if (out.length) {
    pv.getRange(2, 1, out.length, ph.length).setValues(out);
    var cb = pv.getRange(2, ph.length, out.length, 1);
    cb.insertCheckboxes();
    cb.setValues(out.map(function (x) { return [x[10]]; }));
  }
  var c = { Clear: 0, Review: 0, Check: 0, Skip: 0 };
  out.forEach(function (x) { c[x[8]]++; });
  Logger.log('Backup tab: Inventory_backup_' + stamp + '. Preview ready: ' + JSON.stringify(c) +
    '. Open the Migration_Preview tab, review, tick Apply? where you agree, then run v2_apply().');
}

function v2_apply() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), pv = ss.getSheetByName('Migration_Preview');
  if (!pv) throw err_('Run v2_prepare() first.', 'SCHEMA');
  var r = read_(SCHEMA.item), m = r.m, n = pv.getLastRow();
  if (n < 2) { Logger.log('Nothing to apply.'); return; }
  var rows = pv.getRange(2, 1, n - 1, 11).getValues(), applied = 0, skipped = 0, notes = [];
  rows.forEach(function (p) {
    var apply = p[10] === true || /^true$/i.test(String(p[10])), status = String(p[8]);
    if (!apply || status === 'Check' || status === 'Skip') { skipped++; return; }
    var i = findRow_(r, p[0]);
    if (i < 0) { notes.push(p[1] + ': product not found'); skipped++; return; }
    var wrote = false;
    [['uq', p[4]], ['oq', p[5]]].forEach(function (pair) {
      var cell = r.sh.getRange(i + 2, m.idx[pair[0]] + 1);
      var cur = parseQ_(r.vals[i][m.idx[pair[0]]]), prop = parseQ_(pair[1]);
      if (cur.s === 'blank' && prop.s === 'num') { cell.setValue(prop.v); wrote = true; }
      else if (prop.s === 'bad') notes.push(p[1] + ': "' + pair[1] + '" is not a number, skipped');
    });
    var b = parseBasis_(p[6]), t = parseQ_(p[7]);
    if (b.s === 'ok' && t.s === 'num' && parseQ_(r.vals[i][m.idx.rst]).s === 'blank' && parseBasis_(r.vals[i][m.idx.basis]).s === 'blank') {
      r.sh.getRange(i + 2, m.idx.basis + 1).setValue(b.v);
      r.sh.getRange(i + 2, m.idx.rst + 1).setValue(t.v);
      wrote = true;
    }
    if (wrote) applied++; else skipped++;
  });
  Logger.log('Applied ' + applied + ' rows, skipped ' + skipped + '. ' + notes.join(' | '));
}

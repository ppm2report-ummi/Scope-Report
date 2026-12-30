/**
 * UMMI Surgical service report system: data collector.
 *
 * What it does
 *   Saves every report, hospital, model and setting from the web page into this Google Sheet.
 *   Saves report photos into a private Google Drive folder.
 *   Gives the page the private files (price list, hospital list, signatures) after the access code is checked.
 *
 * First time: choose the function "setup" at the top, then press Run. The access code shows in the Execution log.
 * After any change to this code: Deploy > Manage deployments > Edit > Version: New version > Deploy.
 */

var ROOT_NAME = 'UMMI Service Report Data';
var CHUNK = 45000;      // a Google Sheet cell holds at most 50,000 characters
var CHUNKS = 3;
var MAX_PHOTO = 8 * 1024 * 1024;

// The first columns are for people to read. The last ones are for the system.
var TABS = {
  reports: { name: 'Reports', heads: ['Reference No.', 'Date', 'Type', 'Item', 'Hospital', 'Engineer', 'Cat. No.', 'Description', 'Serial No.', 'Problem', 'Remarks', 'Action', 'Status', 'Signed', 'Photos', 'Minutes by hand', 'Minutes with app', 'Telescopes checked', 'Defects'],
    row: function (d) { var r = d.draft || {}; return [d.ref, d.date, d.type, d.item, d.hosp, r.preparedName || d.eng, r.catNo || r.modelNo, r.description, r.serial, r.problem, r.remarks || r.overallNote, r.action, d.status, d.signed ? 'Yes' : 'No', (d.photos || []).length, d.man, d.ai, d.qcN, d.qcD]; } },
  hospitals: { name: 'Hospitals', heads: ['Hospital', 'Address', 'Attention', 'CC'],
    row: function (d) { return [d.name, d.address, (d.attentions || []).join('\n') || d.attention, d.cc]; } },
  catalogue: { name: 'Models', heads: ['Cat. No.', 'Description'],
    row: function (d) { return [d.cat, d.desc]; } },
  settings: { name: 'Settings', heads: ['What it holds'],
    row: function (d) { return [Object.keys(d).join(', ')]; } }
};
var SYS = ['Last updated', 'Deleted', 'ID', 'Stamp'];

/* ---------- run once ---------- */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from the Google Sheet: Extensions > Apps Script.');
  props.setProperty('SHEET_ID', ss.getId());
  Object.keys(TABS).forEach(function (k) { tab_(k, ss); });
  if (!props.getProperty('PHOTOS_ID')) {
    var root = DriveApp.createFolder(ROOT_NAME);
    props.setProperty('PHOTOS_ID', root.createFolder('Photos').getId());
    props.setProperty('PRIVATE_ID', root.createFolder('Private files').getId());
    props.setProperty('ROOT_URL', root.getUrl());
  }
  if (!props.getProperty('ACCESS_CODE')) props.setProperty('ACCESS_CODE', makeCode_());
  console.log('READY');
  console.log('Access code: ' + props.getProperty('ACCESS_CODE'));
  console.log('Drive folder: ' + props.getProperty('ROOT_URL'));
  console.log('Next: put the private files into the folder "Private files", then deploy as a web app.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Service report')
    .addItem('Show the access code', 'showCode')
    .addItem('Make a new access code', 'newCode')
    .addToUi();
}
function showCode() {
  var p = PropertiesService.getScriptProperties();
  SpreadsheetApp.getUi().alert('Access code: ' + (p.getProperty('ACCESS_CODE') || 'Run setup first') + '\n\nDrive folder: ' + (p.getProperty('ROOT_URL') || ''));
}
function newCode() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Make a new access code?', 'Everyone must type the new code. The old one stops working.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().setProperty('ACCESS_CODE', makeCode_());
  showCode();
}
function makeCode_() {
  var abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', hex = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''), out = '';
  for (var i = 0; i < 12; i++) out += (i && i % 4 === 0 ? '-' : '') + abc.charAt(parseInt(hex.substr(i * 4, 4), 16) % abc.length);
  return out;
}

/* ---------- the web app ---------- */
function doGet() { return ContentService.createTextOutput('The service report data collector is running.'); }

function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    checkCode_(q.code);
    var act = ACTIONS[q.action];
    if (!act || !Object.prototype.hasOwnProperty.call(ACTIONS, q.action)) throw fail_('bad_request');
    out = { ok: true, result: act(q) };
  } catch (x) {
    if (!x.code) console.error(x && x.stack || x);
    out = { ok: false, error: x.code || 'server', detail: x.code ? '' : String(x && x.message || x).slice(0, 200) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(code) { var x = new Error(code); x.code = code; return x; }

// Wrong codes are counted. After 30 wrong tries in 10 minutes everybody waits, so the code cannot be guessed.
function checkCode_(code) {
  var real = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE'), cache = CacheService.getScriptCache();
  if (!real) throw fail_('not_set_up');
  var bad = Number(cache.get('bad') || 0);
  if (bad >= 30) throw fail_('locked');
  var tidy = function (s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); };
  if (tidy(code) !== tidy(real)) { cache.put('bad', String(bad + 1), 600); Utilities.sleep(800); throw fail_('wrong_code'); }
}

var ACTIONS = {
  hello: function () { return { ready: true }; },
  // everything changed since a moment; the long report text is left out until a report is opened
  sync: function (q) {
    var since = Number(q.since) || 0, last = since, out = {};
    Object.keys(TABS).forEach(function (k) {
      out[k] = readTab_(k).filter(function (r) { last = Math.max(last, r.stamp); return r.stamp > since && (since || !r.gone); }).map(function (r) {
        if (r.gone) return { id: r.id, gone: true };
        var d = r.data(); if (k === 'reports' && d.draft) { delete d.draft; d.part = true; }
        return { id: r.id, data: d };
      });
    });
    return { last: last, docs: out };
  },
  get: function (q) { var r = findRow_(col_(q.col), id_(q.id)); if (!r || r.gone) throw fail_('not_found'); return r.data(); },
  set: function (q) { return write_(col_(q.col), id_(q.id), q.data, false); },
  remove: function (q) { return write_(col_(q.col), id_(q.id), null, true); },
  photoAdd: function (q) {
    var type = q.type === 'image/png' ? 'image/png' : 'image/jpeg', b = Utilities.base64Decode(String(q.data || ''));
    if (!b.length || b.length > MAX_PHOTO) throw fail_('photo_size');
    var name = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HHmmss') + (type === 'image/png' ? '.png' : '.jpg');
    return { id: folder_('PHOTOS_ID').createFile(Utilities.newBlob(b, type, name)).getId() };
  },
  photoGet: function (q) { var f = photo_(q.id); return { type: f.getMimeType(), data: Utilities.base64Encode(f.getBlob().getBytes()) }; },
  photoRemove: function (q) { photo_(q.id).setTrashed(true); return true; },
  // price list, hospital list and signatures, from the Drive folder "Private files"
  files: function (q) {
    var want = (q.names || []).filter(function (n) { return /^(catalogue\.json|hospitals\.json|sign(-[a-z0-9]+)?\.png)$/.test(n); }), dir = folder_('PRIVATE_ID'), out = {};
    want.forEach(function (n) {
      var it = dir.getFilesByName(n); if (!it.hasNext()) return;
      var newest = it.next(); while (it.hasNext()) { var f = it.next(); if (f.getLastUpdated() > newest.getLastUpdated()) newest = f; }
      out[n] = /\.json$/.test(n) ? newest.getBlob().getDataAsString('UTF-8') : Utilities.base64Encode(newest.getBlob().getBytes());
    });
    return out;
  }
};

/* ---------- Google Drive ---------- */
function folder_(key) { var id = PropertiesService.getScriptProperties().getProperty(key); if (!id) throw fail_('not_set_up'); return DriveApp.getFolderById(id); }
// only files inside the Photos folder can be read or removed through the page
function photo_(id) {
  if (!/^[\w-]{10,120}$/.test(String(id))) throw fail_('not_found');
  var f, home = PropertiesService.getScriptProperties().getProperty('PHOTOS_ID');
  try { f = DriveApp.getFileById(id); } catch (x) { throw fail_('not_found'); }
  var up = f.getParents(); while (up.hasNext()) if (up.next().getId() === home) return f;
  throw fail_('not_found');
}

/* ---------- Google Sheet ---------- */
function col_(c) { if (!Object.prototype.hasOwnProperty.call(TABS, c)) throw fail_('bad_request'); return c; }
function id_(i) { if (!/^[\w-]{1,200}$/.test(String(i))) throw fail_('bad_request'); return String(i); }
function heads_(k) { var h = TABS[k].heads.concat(SYS); for (var i = 1; i <= CHUNKS; i++) h.push('System data ' + i); return h; }
function tab_(k, book) {
  var ss = book || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')), sh = ss.getSheetByName(TABS[k].name);
  if (sh) return sh;
  var h = heads_(k), n = TABS[k].heads.length;
  sh = ss.insertSheet(TABS[k].name);
  if (sh.getMaxColumns() < h.length) sh.insertColumnsAfter(sh.getMaxColumns(), h.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#080743').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.hideColumns(n + 3, 2 + CHUNKS);
  // the page is the place to edit; Google warns before anyone types here by mistake
  sh.protect().setDescription('Edit in the service report page, not here').setWarningOnly(true);
  return sh;
}
function rowOf_(k, v, at) {
  var n = TABS[k].heads.length;
  return { at: at, gone: v[n + 1] === 'Yes', id: String(v[n + 2]), stamp: Number(v[n + 3]) || 0, data: function () { return JSON.parse(v.slice(n + 4, n + 4 + CHUNKS).join('') || '{}'); } };
}
function readTab_(k) {
  var sh = tab_(k), last = sh.getLastRow(); if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, heads_(k).length).getValues().map(function (v, i) { return rowOf_(k, v, i + 2); }).filter(function (r) { return r.id; });
}
function findRow_(k, id) {
  var sh = tab_(k), last = sh.getLastRow(), c = TABS[k].heads.length + 3; if (last < 2) return null;
  var ids = sh.getRange(2, c, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return rowOf_(k, sh.getRange(i + 2, 1, 1, heads_(k).length).getValues()[0], i + 2);
  return null;
}
// text that starts like a formula gets a space in front, so the sheet never runs it
function cell_(v) { v = v === null || v === undefined ? '' : String(v); if (v.length > 5000) v = v.slice(0, 5000) + '...'; return /^[=+]/.test(v) ? ' ' + v : v; }

function write_(k, id, data, gone) {
  if (!gone && (!data || typeof data !== 'object' || Array.isArray(data))) throw fail_('bad_request');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw fail_('busy');
  try {
    var sh = tab_(k), old = findRow_(k, id);
    if (gone && !old) return { stamp: 0 };
    // removed rows stay in the sheet, marked Deleted, so company records are never lost
    if (gone) data = old.data();
    // two people may save different settings at the same time, so settings are joined
    else if (k === 'settings' && old && !old.gone) data = Object.assign(old.data(), data);
    var json = JSON.stringify(data); if (json.length > CHUNK * CHUNKS) throw fail_('too_big');
    var parts = []; for (var i = 0; i < CHUNKS; i++) parts.push(json.slice(i * CHUNK, (i + 1) * CHUNK));
    var stamp = Date.now(), when = Utilities.formatDate(new Date(stamp), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HH:mm');
    var row = TABS[k].row(data).map(cell_).concat([when, gone ? 'Yes' : '', id, String(stamp)], parts), at = old ? old.at : sh.getLastRow() + 1;
    if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    SpreadsheetApp.flush();
    return { stamp: stamp };
  } finally { lock.releaseLock(); }
}

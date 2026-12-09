/**
 * File Converter — user list (Google Apps Script web app, bound to a Google Sheet).
 *
 * Setup (once): open the sheet → Extensions → Apps Script → paste this file → Save →
 * Deploy → New deployment → type "Web app" → Execute as: Me → Who has access: Anyone →
 * Deploy → authorize → copy the Web app URL into konverter/account.py (ENDPOINT).
 * After changing this file: Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy
 * (the URL stays the same).
 *
 * The app sends JSON: {action: "register"|"heartbeat"|"delete", name, email, install_id, app,
 * version, arch, lang}. One row per installation in the sheet "Users"; only its owner can read it.
 * Columns: Name | E-mail | Install ID | First sign-in (UTC) | Last used (UTC) | Version | Architecture |
 * Language. A sheet from the first version (without "Name") gets the column added automatically.
 */

var SHEET = 'Users';
var HEADER = ['Name', 'E-mail', 'Install ID', 'First sign-in (UTC)', 'Last used (UTC)', 'Version',
              'Architecture', 'Language'];
var COL = {name: 1, email: 2, id: 3, first: 4, last: 5, version: 6, arch: 7, lang: 8};
var EMAIL_RE = /^[A-Za-z0-9._%+'-]+@[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+$/;
var ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    var first = ss.getSheets()[0];
    if (first && first.getLastRow() === 0) {
      sh = first.setName(SHEET);          // the empty default sheet becomes "Users"
    } else {
      sh = ss.insertSheet(SHEET, 0);
    }
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADER);
  } else if (String(sh.getRange(1, 1).getValue()) === 'E-mail') {
    sh.insertColumnBefore(1);             // first version had no "Name" column
    sh.getRange(1, 1).setValue('Name');
  }
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold');
  return sh;
}

// Text that a spreadsheet could read as a formula is stored as plain text.
function safe_(value, max) {
  var s = String(value == null ? '' : value).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 64);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// At most 20 requests per installation and 600 in total per minute.
function allowed_(id) {
  var cache = CacheService.getScriptCache();
  var keys = ['r:' + id, 'r:*'];
  var limits = [20, 600];
  for (var i = 0; i < keys.length; i++) {
    var n = Number(cache.get(keys[i]) || 0);
    if (n >= limits[i]) return false;
    cache.put(keys[i], String(n + 1), 60);
  }
  return true;
}

function doGet() {
  return reply_({ok: true, service: 'file-converter-users', columns: HEADER.length});
}

function doPost(e) {
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply_({ok: false, error: 'json'});
  }
  var email = String(data.email || '').trim().toLowerCase();
  var id = String(data.install_id || '').trim().toLowerCase();
  var action = String(data.action || '');
  var name = safe_(data.name, 100);
  if (email.length > 254 || !EMAIL_RE.test(email)) return reply_({ok: false, error: 'email'});
  if (!ID_RE.test(id)) return reply_({ok: false, error: 'id'});
  if (['register', 'heartbeat', 'delete'].indexOf(action) < 0) return reply_({ok: false, error: 'action'});
  if (!allowed_(id)) return reply_({ok: false, error: 'rate'});

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = sheet_();
    var now = new Date();
    var last = sh.getLastRow();
    var ids = last > 1 ? sh.getRange(2, COL.id, last - 1, 1).getValues() : [];
    var row = -1;
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === id) { row = i + 2; break; }
    }
    if (action === 'delete') {
      if (row > 0 && String(sh.getRange(row, COL.email).getValue()).toLowerCase() === email) {
        sh.deleteRow(row);
      }
      return reply_({ok: true});
    }
    var info = [safe_(data.version, 20), safe_(data.arch, 10), safe_(data.lang, 10)];
    if (row > 0) {
      if (name) sh.getRange(row, COL.name).setValue(name);
      sh.getRange(row, COL.email).setValue(safe_(email, 254));
      sh.getRange(row, COL.last, 1, 4).setValues([[now].concat(info)]);
    } else {
      sh.appendRow([name, safe_(email, 254), id, now, now].concat(info));
    }
    return reply_({ok: true});
  } finally {
    lock.releaseLock();
  }
}

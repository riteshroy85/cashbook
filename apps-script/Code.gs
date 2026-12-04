/**
 * Cash Book API (Google Apps Script). The phone screen is hosted separately (GitHub Pages)
 * and calls this web app with POST requests.
 *
 * Bound to a Google Sheet with two tabs (both created by setup()):
 *   Access : Email | Active (TRUE/FALSE) | Admin (TRUE for admins)
 *   Cash   : Entered At | Date | Type (In/Out) | Amount | Category | Comment | Entered By | ID | Status | Last Edited
 * Balance = sum of In minus sum of Out, ignoring rows whose Status is "Void".
 * People log in with the email + PIN they have in the Timesheet app (TIMESHEET_SHEET_ID below). Being a Timesheet
 * user is not enough: their email must also be listed, and Active, in the Access tab of this sheet.
 * Entries are never deleted from the sheet: "removing" one marks it Void, so there is always an audit trail.
 */

var ACCESS_SHEET = 'Access';
var LOG_SHEET = 'Cash';
// The long id in the Timesheet sheet's URL (docs.google.com/spreadsheets/d/<ID>/edit). It must be owned by, or
// shared with, the Google account that owns this script.
var TIMESHEET_SHEET_ID = '';
var TIMESHEET_USERS_TAB = 'Users'; // columns: Name | Email | PIN | Active | Admin
var OWNER_EMAIL = '';              // used by setup(): this Timesheet user becomes the first admin
var MAX_FAILS = 5;           // wrong PINs allowed per email and per phone before locking out
var LOCKOUT_SECONDS = 600;
var RECENT_COUNT = 15;       // entries shown on the landing page

// Categories offered for each type. Edit freely; the app reads them from here.
var CATEGORIES = {
  In:  ['Catering', 'Till', 'Salary', 'Others'],
  Out: ['Catering', 'Till', 'Salary', 'Others']
};

// Cash column numbers
var C = { AT: 1, DATE: 2, TYPE: 3, AMOUNT: 4, CATEGORY: 5, COMMENT: 6, BY: 7, ID: 8, STATUS: 9, EDITED: 10 };
var HEADERS = ['Entered At', 'Date', 'Type', 'Amount', 'Category', 'Comment', 'Entered By', 'ID', 'Status', 'Last Edited'];
var ACCESS_HEADERS = ['Email', 'Active', 'Admin'];

/**
 * Run once from the Apps Script editor (select "setup" > Run) on a blank Sheet.
 * Safe to run again. Set OWNER_EMAIL first: that person becomes the first admin.
 * To give someone access, they must already be a Timesheet user; add a row to the Access tab:
 * their Timesheet email | TRUE | (TRUE for admin). Set Active to FALSE, or delete the row, to remove access.
 */
function setup() {
  var ss = SpreadsheetApp.getActive();

  var access = ss.getSheetByName(ACCESS_SHEET) || ss.insertSheet(ACCESS_SHEET);
  if (access.getLastRow() === 0) {
    access.appendRow(ACCESS_HEADERS);
    access.setFrozenRows(1);
  }
  access.getRange(1, 1, 1, ACCESS_HEADERS.length).setValues([ACCESS_HEADERS]);
  styleHeader_(access.getRange(1, 1, 1, ACCESS_HEADERS.length));
  if (access.getLastRow() < 2) {
    var owner = String(OWNER_EMAIL).trim().toLowerCase();
    if (!owner) throw new Error('Set OWNER_EMAIL at the top of Code.gs (your Timesheet email), then run setup again.');
    access.appendRow([owner, true, true]);
  }

  var log = logSheet_();
  log.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
}

function styleHeader_(range) {
  range.setBackground('#0f6b4f').setFontColor('#ffffff').setFontWeight('bold');
}

function doGet() {
  return ContentService.createTextOutput('Cash Book API is running.');
}

/**
 * Body (JSON sent as text/plain): { action, email, pin, deviceId, ... }
 *   login : (nothing more)                               -> { name, admin, categories, summary, recent }
 *   save  : date, type, amount, category, comment -> { summary, recent }
 *   edit  : id, date, type, amount, category, comment -> { summary, recent }
 *   void  : id                                    -> { summary, recent }
 */
function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var user = authenticate_(req.email, req.pin, String(req.deviceId || '').slice(0, 64));

    if (req.action === 'login') {
      var data = state_();
      data.name = user.name;
      data.admin = user.admin;
      data.categories = CATEGORIES;
      return json_({ ok: true, data: data });
    } else if (req.action === 'save') {
      save_(user, req);
      return json_({ ok: true, data: state_() });
    } else if (req.action === 'edit') {
      edit_(user, req);
      return json_({ ok: true, data: state_() });
    } else if (req.action === 'void') {
      void_(user, req);
      return json_({ ok: true, data: state_() });
    }
    throw new Error('Unknown action.');
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Appends one entry. */
function save_(user, req) {
  var f = fields_(req);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = logSheet_();
    sheet.appendRow([new Date(), f.date, f.type, f.amount, f.category, f.comment, user.name, Utilities.getUuid(), '', '']);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Changes date, type, amount, category and comment of an existing entry in place. The person who entered it,
 * or any admin, may do this. Entered At / Entered By stay as they were; "Last Edited" records who changed it and when.
 */
function edit_(user, req) {
  var f = fields_(req);
  var id = String(req.id || '');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = logSheet_();
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][C.ID - 1] !== id) continue;
      if (rows[i][C.STATUS - 1] === 'Void') throw new Error('That entry was removed, so it can no longer be edited.');
      if (!user.admin && rows[i][C.BY - 1] !== user.name) throw new Error('Only the person who entered it, or an admin, can edit it.');
      var stamp = user.name + ' ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      sheet.getRange(i + 1, C.DATE, 1, 5).setValues([[f.date, f.type, f.amount, f.category, f.comment]]);
      sheet.getRange(i + 1, C.EDITED).setValue(stamp);
      SpreadsheetApp.flush();
      return;
    }
    throw new Error('Entry not found.');
  } finally {
    lock.releaseLock();
  }
}

/** Validates the entry fields in a request. Amount must be positive; category must belong to the chosen type. */
function fields_(req) {
  var date = checkDate_(req.date);
  var type = req.type === 'In' ? 'In' : req.type === 'Out' ? 'Out' : '';
  if (!type) throw new Error('Choose Cash In or Cash Out.');

  var amount = Number(req.amount);
  if (!isFinite(amount) || amount <= 0) throw new Error('Enter an amount greater than zero.');
  if (amount > 10000000) throw new Error('That amount looks too large.');
  amount = Math.round(amount * 100) / 100;

  var category = String(req.category || '');
  if (CATEGORIES[type].indexOf(category) < 0) throw new Error('Choose a category.');

  var comment = String(req.comment || '').replace(/\s+/g, ' ').trim().slice(0, 300);
  return { date: date, type: type, amount: amount, category: category, comment: comment };
}

/** Marks an entry Void. The person who entered it, or any admin, may do this. */
function void_(user, req) {
  var id = String(req.id || '');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = logSheet_();
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][C.ID - 1] !== id) continue;
      if (rows[i][C.STATUS - 1] === 'Void') throw new Error('That entry is already removed.');
      if (!user.admin && rows[i][C.BY - 1] !== user.name) throw new Error('Only the person who entered it, or an admin, can remove it.');
      sheet.getRange(i + 1, C.STATUS).setValue('Void');
      SpreadsheetApp.flush();
      return;
    }
    throw new Error('Entry not found.');
  } finally {
    lock.releaseLock();
  }
}

/** Balance, this month's totals and the latest entries (newest first). */
function state_() {
  var rows = logSheet_().getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var month = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  var s = { balance: 0, monthIn: 0, monthOut: 0 };
  var recent = [];

  for (var i = rows.length - 1; i >= 1; i--) {
    var r = rows[i];
    if (!r[C.ID - 1]) continue;
    var voided = r[C.STATUS - 1] === 'Void';
    var amt = Number(r[C.AMOUNT - 1]) || 0;
    var isIn = r[C.TYPE - 1] === 'In';
    var date = dateText_(r[C.DATE - 1], tz);

    if (!voided) {
      s.balance += isIn ? amt : -amt;
      if (date.slice(0, 7) === month) { if (isIn) s.monthIn += amt; else s.monthOut += amt; }
    }
    if (recent.length < RECENT_COUNT) {
      recent.push({
        id: r[C.ID - 1], date: date, type: isIn ? 'In' : 'Out', amount: amt, category: r[C.CATEGORY - 1],
        comment: String(r[C.COMMENT - 1]), by: r[C.BY - 1], voided: voided, edited: !!r[C.EDITED - 1]
      });
    }
  }
  s.balance = round2_(s.balance); s.monthIn = round2_(s.monthIn); s.monthOut = round2_(s.monthOut);
  return { summary: s, recent: recent };
}

// ---------- helpers ----------

/**
 * Same rules as the Timesheet app: email + PIN, wrong attempts counted per email and per phone. The email and PIN
 * must match an active Timesheet user, and the email must also be active in the Access tab here.
 * A wrong email and a wrong PIN give the same message.
 */
function authenticate_(email, pin, deviceId) {
  email = String(email || '').trim().toLowerCase();
  pin = String(pin || '').trim();
  var keys = [['fails_d_' + deviceId, MAX_FAILS], ['fails_e_' + email, MAX_FAILS]];
  checkLockout_(keys);

  var ts = null;
  if (!TIMESHEET_SHEET_ID) throw new Error('TIMESHEET_SHEET_ID is not set in Code.gs.');
  var rows = SpreadsheetApp.openById(TIMESHEET_SHEET_ID).getSheetByName(TIMESHEET_USERS_TAB).getDataRange().getDisplayValues();
  for (var i = 1; i < rows.length; i++) {
    var active = String(rows[i][3]).toUpperCase() !== 'FALSE';
    var rowPin = String(rows[i][2]).trim();
    if (email && pin && active && rowPin && String(rows[i][1]).trim().toLowerCase() === email && rowPin === pin) {
      ts = { name: String(rows[i][0]).trim() };
      break;
    }
  }
  if (!ts) { recordFail_(keys); throw new Error('Incorrect email or PIN.'); }
  clearFails_(keys);

  var acc = SpreadsheetApp.getActive().getSheetByName(ACCESS_SHEET).getDataRange().getDisplayValues();
  for (var j = 1; j < acc.length; j++) {
    if (String(acc[j][0]).trim().toLowerCase() === email && String(acc[j][1]).toUpperCase() !== 'FALSE') {
      return { name: ts.name, email: email, admin: String(acc[j][2]).trim().toUpperCase() === 'TRUE' };
    }
  }
  throw new Error('You do not have access to the Cash Book. Ask an admin to add you.');
}

// Lockout counters live in the script cache. keys is a list of [cacheKey, maxFails].
function checkLockout_(keys) {
  var cache = CacheService.getScriptCache();
  keys.forEach(function (k) {
    if (Number(cache.get(k[0]) || 0) >= k[1]) throw new Error('Too many wrong attempts. Try again in a few minutes.');
  });
}

function recordFail_(keys) {
  var cache = CacheService.getScriptCache();
  keys.forEach(function (k) {
    cache.put(k[0], String(Number(cache.get(k[0]) || 0) + 1), LOCKOUT_SECONDS);
  });
}

function clearFails_(keys) {
  CacheService.getScriptCache().removeAll(keys.map(function (k) { return k[0]; }));
}

function logSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sheet.getRange('B:C').setNumberFormat('@'); // date and type stay plain text
    sheet.getRange('D:D').setNumberFormat('#,##0.00');
    sheet.getRange('E:F').setNumberFormat('@'); // plain text, so a comment like "=1+1" is never a formula
    styleHeader_(sheet.getRange(1, 1, 1, HEADERS.length));
  }
  return sheet;
}

/** Returns the date if it is a real yyyy-MM-dd date; otherwise throws. */
function checkDate_(date) {
  date = String(date || '');
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
  if (!m) throw new Error('Pick a valid date.');
  var d = new Date(+m[1], +m[2] - 1, +m[3], 12);
  if (d.getMonth() !== +m[2] - 1) throw new Error('Pick a valid date.');
  return date;
}

// Sheets may turn a typed date into a Date object; always hand the app yyyy-MM-dd.
function dateText_(v, tz) {
  return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v);
}

function round2_(n) { return Math.round(n * 100) / 100; }

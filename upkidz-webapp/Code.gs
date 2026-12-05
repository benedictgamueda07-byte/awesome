/**
 * UpKidz Enrollment System - Google Apps Script web app
 * ------------------------------------------------------
 * Project files: Code.gs (this file) + Index.html (the whole web page).
 * Database: the Google Sheet this script is bound to.
 *   Enrollments  one row per enrollment (same columns as the Excel "Enrollment History")
 *   Settings     branch details, rates, targets, programs and price list
 *   Dues         monthly total dues payment status (only the owner can mark Paid)
 *   Import       paste Excel "Enrollment History" / "Previous Years" rows here, then
 *                menu UpKidz > Import rows from the Import sheet
 *
 * One sheet holds every year - months are worked out from Start Month/Year + package.
 */

var SH_ENR = 'Enrollments';
var SH_SET = 'Settings';
var SH_IMP = 'Import';
var SH_DUES = 'Dues';
var SH_DEL = 'Deleted';
var DUES_HEADERS = ['Year', 'Month', 'Total Dues', 'Status', 'Paid Date', 'Reference / Note', 'Verified By', 'Verified At'];

var ENR_HEADERS = ['Enrollment ID', 'Student ID', 'Date Submitted', 'Type', 'Program', 'Section',
  'Full Name', 'Package', 'Months', 'Start Month', 'Start Year', 'Program Fee', 'Discount',
  'Net Price', 'Per Month', 'Status', 'Last Month Attended', 'Last Month Year', 'Last Updated', 'Remarks'];
var C = {}; ENR_HEADERS.forEach(function (h, i) { C[h] = i; });

var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
  'September', 'October', 'November', 'December'];
var SECTIONS = ['Toddlers Group', 'Preschool Group', 'One-on-One Tutoring'];
var SECTION_BASE = { 'Toddlers Group': 'Toddler PlayTrack', 'Preschool Group': 'Preschool PlayTrack',
  'One-on-One Tutoring': 'One-on-One Tutoring' };

var CONFIG_KEYS = [
  ['Branch name', 'branch', 'Main Branch'],
  ['Admin name', 'admin', 'Admin'],
  ['Royalty rate', 'royalty', 0.05],
  ['Marketing contribution rate', 'marketing', 0.02],
  ['Target: retention rate at least', 'tRet', 0.85],
  ['Target: renewal rate at least', 'tRenew', 0.70],
  ['Target: drop rate at most', 'tDrop', 0.05],
  ['Target: sales growth at least', 'tGrowth', 0],
  ['Target: monthly equivalent sales (optional)', 'tSales', ''],
  ['Target: active students (optional)', 'tStud', ''],
  ['HEALTHY when KPIs on target reach', 'tHealthy', 0.80]
];
var DEFAULT_PROGRAMS = [
  ['Toddler PlayTrack', 'Toddlers Group', ''], ['Toddler PlayTrack VIP', 'Toddlers Group', 'VIP'],
  ['Preschool PlayTrack', 'Preschool Group', ''], ['Reading and Writing', 'One-on-One Tutoring', 'R&W'],
  ['Mathematics', 'One-on-One Tutoring', 'Math'], ['After-school', 'One-on-One Tutoring', 'After-school']];
// The same packages for every One-on-One Tutoring program: [Package, Months, Fee]
var ONE_ON_ONE_PACKAGES = [
  ['1 Month (2x)', 1, 2000], ['3 Months (2x)', 3, 5000], ['10 Months (2x)', 10, 15700],
  ['1 Month (4x)', 1, 3500], ['2 Months (4x)', 2, 6500]];
// Old One-on-One package names -> new names (used by standardizeOneOnOne)
var ONE_ON_ONE_RENAME = { '1 month': '1 Month (2x)', '3 months': '3 Months (2x)',
  '10 months': '10 Months (2x)', 'summer 2 months': '2 Months (4x)' };
var DEFAULT_PACKAGES = [
  ['Toddler PlayTrack', '3 Months', 3, 10000], ['Toddler PlayTrack', '6 Months', 6, 18000],
  ['Toddler PlayTrack VIP', '3 Months', 3, 15000], ['Toddler PlayTrack VIP', '6 Months', 6, 24000],
  ['Preschool PlayTrack', '3 Months', 3, 15000], ['Preschool PlayTrack', '6 Months', 6, 24000]];
DEFAULT_PROGRAMS.forEach(function (p) {
  if (p[1] === 'One-on-One Tutoring') ONE_ON_ONE_PACKAGES.forEach(function (k) { DEFAULT_PACKAGES.push([p[0], k[0], k[1], k[2]]); });
});

// Only the Google account that deployed the web app (plus any emails listed here) can see and
// change Settings. Example: var SETTINGS_EDITORS = ['someone@gmail.com'];
var SETTINGS_EDITORS = [];

// =============================================================================
// WEB APP
// =============================================================================
function doGet() {
  try { ensureSetup_(); } catch (e) { /* getBootstrap shows the message on the page */ }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('UpKidz Enrollment System')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('UpKidz')
    .addItem('Set up / repair sheets', 'setup')
    .addItem('Import rows from the Import sheet', 'importFromSheet')
    .addSeparator()
    .addItem('Load sample data (demo)', 'loadSampleData')
    .addToUi();
}

// =============================================================================
// SPREADSHEET ACCESS + SETUP
// =============================================================================
/**
 * Finds the database spreadsheet, in this order:
 *  1. SPREADSHEET_ID below (optional - paste an ID to force a specific sheet)
 *  2. the spreadsheet this script is attached to (Extensions > Apps Script)
 *  3. the spreadsheet remembered from an earlier run
 *  4. otherwise creates "UpKidz Enrollment Database" in your Drive and remembers it
 */
var SPREADSHEET_ID = '';   // optional, e.g. '1AbC...xyz' (the long code in the sheet's URL)
var ss_cache_ = null;

function ss_() {
  if (ss_cache_) return ss_cache_;
  var props = PropertiesService.getScriptProperties();
  if (SPREADSHEET_ID) {
    try { return (ss_cache_ = SpreadsheetApp.openById(SPREADSHEET_ID)); }
    catch (e) { throw new Error(cannotOpen_(e)); }
  }
  var s = null;
  try { s = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { s = null; }
  if (s) {
    try { props.setProperty('SPREADSHEET_ID', s.getId()); } catch (e) { }
    return (ss_cache_ = s);
  }
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    // Never replace the database just because this account cannot open it (e.g. an admin it isn't shared with).
    try { return (ss_cache_ = SpreadsheetApp.openById(id)); } catch (e) { throw new Error(cannotOpen_(e)); }
  }
  var lock = lockHeld_ ? null : LockService.getScriptLock();
  if (lock && !lock.tryLock(30000)) throw new Error('The app is busy. Please wait a few seconds and reload.');
  try {
    id = props.getProperty('SPREADSHEET_ID');            // another request may have just created it
    if (id) { try { return (ss_cache_ = SpreadsheetApp.openById(id)); } catch (e) { } }
    s = SpreadsheetApp.create('UpKidz Enrollment Database');
    props.setProperty('SPREADSHEET_ID', s.getId());
    return (ss_cache_ = s);
  } finally {
    if (lock) lock.releaseLock();
  }
}

function cannotOpen_(e) {
  var who = ''; try { who = Session.getActiveUser().getEmail(); } catch (x) { }
  return 'The account ' + (who || 'you are using') + ' cannot open the UpKidz database spreadsheet. Ask the owner to share it with this email ' +
    '(Settings → People & roles → tick "Share the database spreadsheet" → Save changes, or Share the spreadsheet as Editor). ' +
    'Google said: ' + (e && e.message ? e.message : e) +
    (/permission to call/i.test(String(e && e.message)) ? ' → This means a permission was unticked when you allowed the app. Go to myaccount.google.com/connections, remove the UpKidz app, reopen the link, and tick every box (or "Select all").' : '');
}

/** If this account hasn't granted every permission the app needs, a message + link to grant them. */
function missingAuth_() {
  try {
    var info = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL);
    if (info.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) {
      return { denied: true, email: myEmail_(), authUrl: info.getAuthorizationUrl(),
        message: 'Google has not given this app all the permissions it needs for your account (for example, access to Google Sheets was unticked). ' +
          'Click "Grant access" and tick every box (or "Select all"), then reload this page.' };
    }
  } catch (e) { }
  return null;
}

/** Run this from the editor to see which spreadsheet the app uses. */
function showDatabaseUrl() {
  var url = ss_().getUrl();
  Logger.log('UpKidz database: ' + url);
  return url;
}

function setup() {
  ensureSetup_();
  // Remember the owner (the account running setup from the editor).
  try { var me = Session.getEffectiveUser().getEmail(); if (me) PropertiesService.getScriptProperties().setProperty('OWNER_EMAIL', me.toLowerCase()); } catch (e) { }
  var url = ss_().getUrl();
  Logger.log('UpKidz sheets are ready in: ' + url);
  try { SpreadsheetApp.getUi().alert('UpKidz sheets are ready.\n\nNext: Deploy > New deployment > Web app.'); } catch (e) { }
  return url;
}

function ensureSetup_() {
  var s = ss_();
  var enr = s.getSheetByName(SH_ENR);
  if (!enr) {
    enr = s.insertSheet(SH_ENR);
    enr.getRange(1, 1, 1, ENR_HEADERS.length).setValues([ENR_HEADERS])
      .setFontWeight('bold').setBackground('#1f2a44').setFontColor('#ffffff');
    enr.setFrozenRows(1);
  }
  var set = s.getSheetByName(SH_SET);
  if (!set) {
    set = s.insertSheet(SH_SET);
    set.getRange('A1').setValue('UPKIDZ SETTINGS (edit the values in column B and the tables)').setFontWeight('bold');
    set.getRange(3, 1, 1, 2).setValues([['Setting', 'Value']]).setFontWeight('bold');
    set.getRange(4, 1, CONFIG_KEYS.length, 2).setValues(CONFIG_KEYS.map(function (k) { return [k[0], k[2]]; }));
    set.getRange(3, 4, 1, 3).setValues([['Program', 'Section', 'Short label']]).setFontWeight('bold');
    set.getRange(4, 4, DEFAULT_PROGRAMS.length, 3).setValues(DEFAULT_PROGRAMS);
    set.getRange(3, 8, 1, 4).setValues([['Program', 'Package', 'Months', 'Program Fee']]).setFontWeight('bold');
    set.getRange(4, 8, DEFAULT_PACKAGES.length, 4).setValues(DEFAULT_PACKAGES);
  }
  if (!String(set.getRange(3, 12).getValue()).trim()) {
    set.getRange(3, 12).setValue('Effective From').setFontWeight('bold');
    set.getRange(4, 12, Math.max(set.getLastRow(), 200), 1).setNumberFormat('@');
  }
  var dues = s.getSheetByName(SH_DUES);
  if (!dues) {
    dues = s.insertSheet(SH_DUES);
    dues.getRange(1, 1, 1, DUES_HEADERS.length).setValues([DUES_HEADERS])
      .setFontWeight('bold').setBackground('#1f2a44').setFontColor('#ffffff');
    dues.setFrozenRows(1);
  }
  var imp = s.getSheetByName(SH_IMP);
  if (!imp) {
    imp = s.insertSheet(SH_IMP);
    imp.getRange('A1').setValue('Paste the Excel "Enrollment History" (or "Previous Years") table here, INCLUDING its header row, ' +
      'starting at cell A3. Then use the menu: UpKidz > Import rows from the Import sheet.');
  }
}

// =============================================================================
// READ
// =============================================================================
function readSettings_() {
  var set = ss_().getSheetByName(SH_SET);
  var last = Math.max(set.getLastRow(), 4);
  var vals = set.getRange(1, 1, last, 12).getValues();
  var config = {};
  CONFIG_KEYS.forEach(function (k) { config[k[1]] = k[2]; });
  var byLabel = {};
  CONFIG_KEYS.forEach(function (k) { byLabel[k[0].toLowerCase()] = k[1]; });
  var programs = [], prices = [];
  for (var r = 3; r < vals.length; r++) {
    var row = vals[r];
    var key = byLabel[String(row[0]).trim().toLowerCase()];
    if (key) config[key] = row[1];
    if (String(row[3]).trim()) programs.push({ program: clean_(row[3]), section: clean_(row[4]), short: clean_(row[5]) });
    if (String(row[7]).trim()) prices.push({ program: clean_(row[7]), package: clean_(row[8]),
      months: Number(row[9]) || 0, fee: Number(row[10]) || 0, eff: effText_(row[11]) });
  }
  // packages = one row per program + package, at the price in effect this month
  var now = new Date(), nowAbs = now.getFullYear() * 12 + now.getMonth(), seen = {}, packages = [];
  prices.forEach(function (p) {
    var k = (p.program + '|' + p.package).toLowerCase();
    if (seen[k]) return; seen[k] = true;
    var cur = priceAt_(prices, p.program, p.package, nowAbs);
    packages.push({ program: p.program, package: p.package, months: cur.months, fee: cur.fee });
  });
  return { config: config, programs: programs, packages: packages, prices: prices };
}

/** "Effective From" cell -> "YYYY-MM" ('' = no date, i.e. the original price). */
function effText_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2);
  var m = /^(\d{4})-(\d{1,2})/.exec(String(v || '').trim());
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) : '';
}
function effAbs_(eff) { return eff ? Number(eff.slice(0, 4)) * 12 + Number(eff.slice(5, 7)) - 1 : -Infinity; }

/** The price row in effect for a package starting in month a (year*12 + month-1). */
function priceAt_(prices, program, pkg, a) {
  var rows = prices.filter(function (x) {
    return x.program.toLowerCase() === String(program).toLowerCase() && x.package.toLowerCase() === String(pkg).toLowerCase();
  });
  if (!rows.length) return null;
  var best = null;
  rows.forEach(function (x) { var e = effAbs_(x.eff); if (e <= a && (!best || e >= effAbs_(best.eff))) best = x; });
  if (!best) rows.forEach(function (x) { if (!best || effAbs_(x.eff) < effAbs_(best.eff)) best = x; });
  return best;
}

/** {"2026-3": {status, amount, paidDate, note, verifiedBy, verifiedAt}} */
function readDues_() {
  var sh = ss_().getSheetByName(SH_DUES);
  var out = {};
  if (!sh) return out;
  var n = sh.getLastRow() - 1;
  if (n <= 0) return out;
  sh.getRange(2, 1, n, DUES_HEADERS.length).getValues().forEach(function (r) {
    var y = Number(r[0]), m = monthIndex_(r[1]);
    if (!y || !m) return;
    var iso = function (v) { return v instanceof Date ? v.toISOString() : (v || ''); };
    out[y + '-' + m] = { status: String(r[3] || ''), amount: Number(r[2]) || 0, paidDate: iso(r[4]),
      note: String(r[5] || ''), verifiedBy: String(r[6] || ''), verifiedAt: iso(r[7]) };
  });
  return out;
}

function readEnrollments_() {
  var sh = ss_().getSheetByName(SH_ENR);
  var n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, ENR_HEADERS.length).getValues().filter(function (r) { return String(r[0]).trim() !== ''; });
}

// =============================================================================
// ACCESS: owner, co-owners, admins
// =============================================================================
function myEmail_() { try { return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); } catch (e) { return ''; } }

/**
 * The owner: saved by setup(), else the owner of the database spreadsheet (then remembered).
 * Never "whoever is running the script": with "Execute as: User accessing the web app" that would
 * make every visitor the owner. If neither is known (e.g. a spreadsheet in a shared drive), run setup().
 */
function ownerEmail_() {
  var props = PropertiesService.getScriptProperties();
  var p = props.getProperty('OWNER_EMAIL');
  if (p) return String(p).toLowerCase();
  try {
    var o = ss_().getOwner(), em = o && o.getEmail();
    if (em) { em = String(em).toLowerCase(); props.setProperty('OWNER_EMAIL', em); return em; }
  } catch (e) { }
  return '';
}

/**
 * People who may use the app besides the owner: [{email, role}] with role 'coowner' or 'admin'.
 * Co-owners have the same rights as the owner (Settings, dues, uploads, managing people).
 * Kept in Script Properties, not in the spreadsheet.
 */
function members_() {
  var props = PropertiesService.getScriptProperties(), raw = props.getProperty('MEMBERS');
  if (raw) { try { return JSON.parse(raw); } catch (e) { return []; } }
  var legacy = props.getProperty('ADMIN_EMAILS') || '';   // older versions stored admins only
  return legacy.split(/[\s,;]+/).filter(String).map(function (x) { return { email: x.toLowerCase(), role: 'admin' }; });
}
function adminList_() { return members_().map(function (m) { return m.email; }); }
function roleOf_(email) { var m = members_().filter(function (x) { return x.email === email; })[0]; return m ? m.role : ''; }

/** True for the owner, co-owners (and anyone in SETTINGS_EDITORS). */
function canEditSettings_() {
  var me = myEmail_();
  if (!me) return false;
  var owner = ownerEmail_();
  if (owner && me === owner) return true;
  if (roleOf_(me) === 'coowner') return true;
  return SETTINGS_EDITORS.map(function (x) { return String(x).toLowerCase(); }).indexOf(me) >= 0;
}

/** Owner, co-owners and admins may use the app. With nobody listed, anyone who can open the link may. */
function canUseApp_() {
  if (canEditSettings_()) return true;
  var list = adminList_();
  if (!list.length) return true;
  var me = myEmail_();
  return !!me && list.indexOf(me) >= 0;
}
function deniedMessage_() {
  var me = myEmail_();
  return me ? 'The account ' + me + ' does not have access to this UpKidz app. Ask the owner to add your email in Settings → People & roles.'
    : 'Google did not tell the app which account you are using, so it cannot check the access list. Make sure you are signed in to Google, and ask the owner to check how the app is deployed (see the README: People & roles).';
}

/**
 * Owner / co-owners: replaces the list of people. members = [{email, role}], role 'coowner' | 'admin'.
 * share = also give them edit access to the database spreadsheet (needed for "Execute as: User accessing").
 */
function saveMembers(members, share) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner or a co-owner can change who has access.' };
  var owner = ownerEmail_(), list = [], bad = [], seen = {};
  (members || []).forEach(function (m) {
    var email = String(m && m.email || '').trim().toLowerCase(); if (!email) return;
    var role = m.role === 'coowner' ? 'coowner' : 'admin';
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { bad.push(email); return; }
    if (email === owner || seen[email]) return;
    seen[email] = true; list.push({ email: email, role: role });
  });
  if (bad.length) return { ok: false, message: 'Not a valid email: ' + bad.join(', ') };
  var me = myEmail_();
  if (me && me !== owner && !list.some(function (m) { return m.email === me && m.role === 'coowner'; }) &&
      SETTINGS_EDITORS.map(function (x) { return String(x).toLowerCase(); }).indexOf(me) < 0)
    return { ok: false, message: 'You cannot remove your own co-owner role. Ask the owner or another co-owner.' };
  return withLock_(function () {
    var props = PropertiesService.getScriptProperties();
    var old = adminList_(), now = list.map(function (m) { return m.email; });
    props.setProperty('MEMBERS', JSON.stringify(list));
    props.deleteProperty('ADMIN_EMAILS');
    var notes = [];
    var shared = (props.getProperty('ADMIN_SHARED') || '').split('\n').filter(String);
    if (share) {
      // Check who really has edit access (someone may have been removed by hand in Drive), add the missing ones.
      var editors = [];
      try { editors = ss_().getEditors().map(function (u) { return String(u.getEmail() || '').toLowerCase(); }); } catch (e) { }
      now.forEach(function (x) {
        if (editors.indexOf(x) >= 0) { if (shared.indexOf(x) < 0) shared.push(x); return; }
        try { ss_().addEditor(x); if (shared.indexOf(x) < 0) shared.push(x); }
        catch (e) { shared = shared.filter(function (y) { return y !== x; }); notes.push('Could not share the spreadsheet with ' + x + ': ' + e.message + ' — share it by hand (Share → Editor).'); }
      });
    }
    // Remove spreadsheet access the app gave to people who were removed from the list.
    old.filter(function (x) { return now.indexOf(x) < 0 && shared.indexOf(x) >= 0; }).forEach(function (x) {
      try { ss_().removeEditor(x); } catch (e) { notes.push('Could not remove ' + x + ' from the spreadsheet: ' + e.message); }
      shared.splice(shared.indexOf(x), 1);
    });
    props.setProperty('ADMIN_SHARED', shared.join('\n'));
    var nCo = list.filter(function (m) { return m.role === 'coowner'; }).length;
    return { ok: true, message: (list.length ? 'Saved: ' + nCo + ' co-owner' + (nCo === 1 ? '' : 's') + ', ' + (list.length - nCo) + ' admin' + (list.length - nCo === 1 ? '' : 's') + '.'
      : 'List cleared: anyone who can open the link can use the app.') + (notes.length ? '\n' + notes.join('\n') : ''), warn: notes.length > 0, data: REFRESH_ };
  });
}

/** Everything the page needs, in one call (dates as ISO strings). */
function getBootstrap() {
  var auth = missingAuth_(); if (auth) return auth;
  try { ensureSetup_(); } catch (e) { return { denied: true, message: e.message, email: myEmail_() }; }
  if (!canUseApp_()) return { denied: true, message: deniedMessage_(), email: myEmail_() };
  try { autoOneOnOne_(); } catch (e) { /* the app still opens; owner can run standardizeOneOnOne */ }
  var settings = readSettings_();
  var rows = readEnrollments_().map(function (r) {
    return r.map(function (v) { return (v instanceof Date) ? v.toISOString() : v; });
  });
  var owner = canEditSettings_();
  var url = '';
  if (owner) { try { url = ss_().getUrl(); } catch (e) { } }
  var admins = null;
  if (owner) {
    var shared = (PropertiesService.getScriptProperties().getProperty('ADMIN_SHARED') || '').split('\n').filter(String);
    admins = { owner: ownerEmail_(), me: myEmail_(), members: members_(), shared: shared, myRole: myEmail_() === ownerEmail_() ? 'owner' : roleOf_(myEmail_()) };
  }
  return { settings: settings, headers: ENR_HEADERS, rows: rows, canEditSettings: owner, dues: readDues_(),
    sheetUrl: url, admins: admins, now: new Date().toISOString() };
}

// =============================================================================
// WRITE
// =============================================================================
/**
 * f = {program, name, package, startMonth, startYear, discount}
 * Returns {ok, message, data} or {needsConfirm, message} or {ok:false, message}.
 */
function submitEnrollment(f, force) {
  if (!canUseApp_()) return { ok: false, message: deniedMessage_() };
  return withLock_(function () {
    var v = validate_(f, null);
    if (v.error) return { ok: false, message: v.error };
    var rows = readEnrollments_();
    var dup = duplicateMonths_(rows, v, null);
    if (dup && !force) {
      return { needsConfirm: true, message: v.name + ' is already in ' + v.section + ' for ' + dup +
        '. Add anyway? (Only if this is a different student with the same name.)' };
    }
    var sid = findStudentId_(rows, v.name);
    var type = sid ? 'Re-enrollment' : 'New';
    if (!sid) sid = nextId_(rows, C['Student ID'], 'STU-' + v.startYear + '-');
    var eid = nextId_(rows, C['Enrollment ID'], 'UPK-' + v.startYear + '-');
    var now = new Date();
    var row = [eid, sid, now, type, v.program, v.section, v.name, v.package, v.months,
      MONTHS[v.startMonth - 1], v.startYear, v.fee, v.discount, v.net, v.perMonth, 'Active', '', '', now,
      type === 'New' ? 'Submitted.' : 'Re-enrolled.'];
    ss_().getSheetByName(SH_ENR).appendRow(row);
    return { ok: true, message: (type === 'New' ? 'Enrollment' : 'Re-enrollment') + ' saved: ' + v.name +
      ' (' + eid + ', ' + sid + ') - ' + monthRangeText_(v.startMonth, v.startYear, v.months),
      saved: { eid: eid, sid: sid, name: v.name, type: type, program: v.program, package: v.package,
        months: monthRangeText_(v.startMonth, v.startYear, v.months), net: v.net },
      data: REFRESH_ };
  });
}

/**
 * f = {program, name, package, startMonth, startYear, discount, status, lastMonth, lastYear}
 */
function updateEnrollment(id, f, force) {
  if (!canUseApp_()) return { ok: false, message: deniedMessage_() };
  return withLock_(function () {
    var sh = ss_().getSheetByName(SH_ENR);
    var rows = readEnrollments_();
    var idx = findRow_(rows, id);
    if (idx < 0) return { ok: false, message: 'Enrollment ' + id + ' was not found.' };
    var old = rows[idx];
    if (old[C['Status']] === 'Cancelled') return { ok: false, message: 'A cancelled enrollment cannot be edited.' };
    var v = validate_(f, old);
    if (v.error) return { ok: false, message: v.error };
    var dup = duplicateMonths_(rows, v, id);
    if (dup && !force) {
      return { needsConfirm: true, message: v.name + ' is already in ' + v.section + ' for ' + dup + '. Save anyway?' };
    }
    var r = old.slice();
    r[C['Program']] = v.program; r[C['Section']] = v.section; r[C['Full Name']] = v.name;
    r[C['Package']] = v.package; r[C['Months']] = v.months; r[C['Start Month']] = MONTHS[v.startMonth - 1];
    r[C['Start Year']] = v.startYear; r[C['Program Fee']] = v.fee; r[C['Discount']] = v.discount;
    r[C['Net Price']] = v.net; r[C['Per Month']] = v.perMonth; r[C['Status']] = v.status;
    r[C['Last Month Attended']] = v.status === 'Dropped' ? MONTHS[v.lastMonth - 1] : '';
    r[C['Last Month Year']] = v.status === 'Dropped' ? v.lastYear : '';
    r[C['Last Updated']] = new Date();
    r[C['Remarks']] = String(old[C['Remarks']] || '') + (v.status === 'Dropped'
      ? ' Dropped - last month ' + MONTHS[v.lastMonth - 1] + ' ' + v.lastYear + '.'
      : ' Edited ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') + '.');
    if (r[C['Date Submitted']] instanceof Date === false && r[C['Date Submitted']]) r[C['Date Submitted']] = new Date(r[C['Date Submitted']]);
    sh.getRange(idx + 2, 1, 1, ENR_HEADERS.length).setValues([r]);
    return { ok: true, message: 'Saved ' + id + (v.status === 'Dropped' ? ' - dropped, last month ' +
      MONTHS[v.lastMonth - 1] + ' ' + v.lastYear : '') + '.', data: REFRESH_ };
  });
}

function cancelEnrollment(id) {
  if (!canUseApp_()) return { ok: false, message: deniedMessage_() };
  return withLock_(function () {
    var sh = ss_().getSheetByName(SH_ENR);
    var rows = readEnrollments_();
    var idx = findRow_(rows, id);
    if (idx < 0) return { ok: false, message: 'Enrollment ' + id + ' was not found.' };
    if (rows[idx][C['Status']] === 'Cancelled') return { ok: false, message: id + ' is already cancelled.' };
    sh.getRange(idx + 2, C['Status'] + 1).setValue('Cancelled');
    sh.getRange(idx + 2, C['Last Updated'] + 1).setValue(new Date());
    sh.getRange(idx + 2, C['Remarks'] + 1).setValue(String(rows[idx][C['Remarks']] || '') + ' Cancelled.');
    return { ok: true, message: id + ' cancelled.', data: REFRESH_ };
  });
}

/**
 * Owner / co-owner only: permanently deletes a student (every enrollment with that Student ID).
 * A copy of the deleted rows is kept in the "Deleted" sheet so a mistake can be undone by hand.
 */
function deleteStudent(sid) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner or a co-owner can delete a student.' };
  sid = clean_(sid);
  if (!sid) return { ok: false, message: 'No student selected.' };
  return withLock_(function () {
    var s = ss_(), sh = s.getSheetByName(SH_ENR);
    var n = sh.getLastRow() - 1;
    if (n <= 0) return { ok: false, message: 'Student ' + sid + ' was not found.' };
    var vals = sh.getRange(2, 1, n, ENR_HEADERS.length).getValues();
    var hit = [];
    vals.forEach(function (r, i) { if (clean_(r[C['Student ID']]).toUpperCase() === sid.toUpperCase()) hit.push(i); });
    if (!hit.length) return { ok: false, message: 'Student ' + sid + ' was not found.' };
    var name = vals[hit[0]][C['Full Name']];
    var bin = binSheet_(s);
    var who = myEmail_(), now = new Date();
    var copy = hit.map(function (i) { return vals[i].concat([who, now]); });
    bin.getRange(bin.getLastRow() + 1, 1, copy.length, copy[0].length).setValues(copy);
    for (var k = hit.length - 1; k >= 0; k--) sh.deleteRow(hit[k] + 2);   // bottom-up keeps row numbers valid
    return { ok: true, message: 'Deleted ' + name + ' (' + sid + ') and ' + hit.length + ' enrollment' + (hit.length > 1 ? 's' : '') +
      '. A copy is kept in the "Deleted" sheet.', data: REFRESH_ };
  });
}

/**
 * Owner only: marks a month's total dues as Paid (verified) or back to Unpaid.
 * amount = the total dues shown at the time of verification; paidDate = 'yyyy-mm-dd'.
 */
function setDuesStatus(year, month, paid, amount, paidDate, note) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner can verify dues payments.' };
  var y = Number(year), m = monthIndex_(month);
  if (!y || !m) return { ok: false, message: 'Choose a valid month.' };
  var amt = Number(amount);
  if (paid && (isNaN(amt) || amt < 0)) return { ok: false, message: 'The dues amount is not valid.' };
  var pd = '';
  if (paid) {
    pd = paidDate ? new Date(String(paidDate) + 'T00:00:00') : new Date();
    if (isNaN(pd.getTime())) return { ok: false, message: 'The payment date is not valid.' };
  }
  return withLock_(function () {
    var sh = ss_().getSheetByName(SH_DUES);
    var n = sh.getLastRow() - 1;
    var vals = n > 0 ? sh.getRange(2, 1, n, DUES_HEADERS.length).getValues() : [];
    var who = '';
    try { who = Session.getActiveUser().getEmail(); } catch (e) { }
    var row = [y, MONTHS[m - 1], paid ? Math.round(amt * 100) / 100 : '', paid ? 'Paid' : '', pd,
      clean_(note).slice(0, 1500), who, new Date()];
    var at = -1;
    for (var i = 0; i < vals.length; i++) if (Number(vals[i][0]) === y && monthIndex_(vals[i][1]) === m) at = i;
    // Editing a month that is already paid: the amount stays frozen and the time it was verified is kept, so late
    // joiners added after the first verification still go to the next month. (Remove "Paid" first to re-freeze.)
    if (paid && at >= 0 && String(vals[at][3]) === 'Paid') { row[2] = vals[at][2]; row[6] = vals[at][6]; row[7] = vals[at][7]; }
    if (at >= 0) sh.getRange(at + 2, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return { ok: true, message: MONTHS[m - 1] + ' ' + y + (paid ? ' dues marked PAID.' : ': paid status removed.'), data: REFRESH_ };
  });
}

/**
 * Owner only: marks several months as Paid in one go ("Mark all as paid").
 * items = [{month: 1-12, amount: total dues}], paidDate = 'yyyy-mm-dd', note = optional reference.
 */
function markDuesPaid(year, items, paidDate, note) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner can verify dues payments.' };
  var y = Number(year);
  if (!y) return { ok: false, message: 'Choose a valid year.' };
  var list = (items || []).map(function (it) { return { m: monthIndex_(it && it.month), amt: Number(it && it.amount), note: clean_(it && it.note) }; })
    .filter(function (it) { return it.m && !isNaN(it.amt) && it.amt >= 0; });
  if (!list.length) return { ok: false, message: 'There are no unpaid months to mark.' };
  var pd = paidDate ? new Date(String(paidDate) + 'T00:00:00') : new Date();
  if (isNaN(pd.getTime())) return { ok: false, message: 'The payment date is not valid.' };
  return withLock_(function () {
    var sh = ss_().getSheetByName(SH_DUES);
    var n = sh.getLastRow() - 1;
    var vals = n > 0 ? sh.getRange(2, 1, n, DUES_HEADERS.length).getValues() : [];
    var who = myEmail_(), now = new Date();
    list.forEach(function (it) {
      var row = [y, MONTHS[it.m - 1], Math.round(it.amt * 100) / 100, 'Paid', pd, [it.note, clean_(note)].filter(String).join(' • ').slice(0, 1500), who, now];
      var at = -1;
      for (var i = 0; i < vals.length; i++) if (Number(vals[i][0]) === y && monthIndex_(vals[i][1]) === it.m) at = i;
      if (at >= 0) vals[at] = row; else vals.push(row);
    });
    if (vals.length) sh.getRange(2, 1, vals.length, DUES_HEADERS.length).setValues(vals);   // one write
    var total = list.reduce(function (t, it) { return t + it.amt; }, 0);
    return { ok: true, message: list.length + ' month' + (list.length > 1 ? 's' : '') + ' of ' + y + ' marked PAID (total ₱' +
      total.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + ').', data: REFRESH_ };
  });
}

/** Saves the Settings "Value" column for the keys sent from the Settings page. */
function saveConfig(cfg) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner of this web app can change Settings.' };
  return withLock_(function () {
    var set = ss_().getSheetByName(SH_SET);
    var last = Math.max(set.getLastRow(), 4);
    var vals = set.getRange(1, 1, last, 2).getValues();
    CONFIG_KEYS.forEach(function (k) {
      if (!(k[1] in cfg)) return;
      for (var r = 3; r < vals.length; r++) {
        if (String(vals[r][0]).trim().toLowerCase() === k[0].toLowerCase()) {
          set.getRange(r + 1, 2).setValue(cfg[k[1]]);
          return;
        }
      }
    });
    return { ok: true, message: 'Settings saved.', data: REFRESH_ };
  });
}

/**
 * Price list changes from the Settings page (owner / co-owner).
 * p = {program, package, fee, effYear, effMonth}            -> new price from that month (replaces a price with the same month)
 * p = {program, package, eff: 'YYYY-MM' or '', remove: true} -> removes that price
 * Enrollments already saved keep their price; new ones get the price in effect for their start month.
 */
function savePrice(p) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner of this web app can change the price list.' };
  p = p || {};
  return withLock_(function () {
    var set = ss_().getSheetByName(SH_SET);
    var prices = readSettings_().prices;
    var same = function (x) { return x.program.toLowerCase() === String(p.program).toLowerCase() && x.package.toLowerCase() === String(p.package).toLowerCase(); };
    var mine = prices.filter(same);
    if (!mine.length) return { ok: false, message: 'Package "' + p.package + '" is not listed for ' + p.program + '.' };
    var label = mine[0].program + ' ' + mine[0].package, msg;
    if (p.remove) {
      var eff = effText_(p.eff);
      var hit = mine.filter(function (x) { return x.eff === eff; })[0];
      if (!hit) return { ok: false, message: 'That price is no longer in the list.' };
      if (mine.length === 1) return { ok: false, message: 'A package needs at least one price.' };
      prices.splice(prices.indexOf(hit), 1);
      msg = 'Removed the ' + peso_(hit.fee) + ' price of ' + label + (eff ? ' (from ' + effLabel_(eff) + ')' : '') + '.';
    } else {
      var fee = Math.round(Number(p.fee) * 100) / 100, y = Number(p.effYear), m = Number(p.effMonth);
      if (!(fee > 0)) return { ok: false, message: 'Enter the new price.' };
      if (!(y >= 2000 && y <= 2100 && m >= 1 && m <= 12)) return { ok: false, message: 'Select the month the price takes effect.' };
      var e2 = y + '-' + ('0' + m).slice(-2);
      var old = mine.filter(function (x) { return x.eff === e2; })[0];
      if (old) old.fee = fee;
      else {
        var at = prices.indexOf(mine[mine.length - 1]) + 1;
        prices.splice(at, 0, { program: mine[0].program, package: mine[0].package, months: mine[0].months, fee: fee, eff: e2 });
      }
      msg = label + ': ' + peso_(fee) + ' from ' + effLabel_(e2) + '. Enrollments already saved keep their price.';
    }
    writePrices_(set, prices.map(function (x) { return [x.program, x.package, x.months, x.fee, x.eff]; }));
    return { ok: true, message: msg, data: REFRESH_ };
  });
}
function peso_(n) { return '\u20B1' + Number(n).toLocaleString('en-US', { maximumFractionDigits: 2 }); }
function effLabel_(eff) { return MONTHS[Number(eff.slice(5, 7)) - 1] + ' ' + eff.slice(0, 4); }

/** Rewrites the price list (H:L from row 4). rows = [[Program, Package, Months, Fee, 'YYYY-MM' or '']] */
function writePrices_(set, rows) {
  var n = Math.max(set.getLastRow() - 3, rows.length, 1);
  set.getRange(4, 8, n, 5).setValues(Array.apply(null, Array(n)).map(function () { return ['', '', '', '', '']; }));
  set.getRange(4, 12, n, 1).setNumberFormat('@');
  if (rows.length) set.getRange(4, 8, rows.length, 5).setValues(rows);
}

// =============================================================================
// VALIDATION + HELPERS
// =============================================================================
function validate_(f, old) {
  var settings = readSettings_();
  var v = {};
  v.program = clean_(f.program);
  v.name = properName_(clean_(f.name));
  v.package = clean_(f.package);
  v.startMonth = monthIndex_(f.startMonth);
  v.startYear = Number(f.startYear) || 0;
  v.discount = f.discount === '' || f.discount === null || f.discount === undefined ? 0 : Number(f.discount);
  v.status = (String(f.status || 'Active').toLowerCase() === 'dropped') ? 'Dropped' : 'Active';
  v.lastMonth = monthIndex_(f.lastMonth);
  v.lastYear = Number(f.lastYear) || 0;
  var p = settings.programs.filter(function (x) { return x.program.toLowerCase() === v.program.toLowerCase(); })[0];
  var problems = [];
  if (!v.program) problems.push('Select a program.');
  else if (!p) problems.push('Program "' + v.program + '" is not in the Settings programs table.');
  if (!v.name) problems.push('Enter the full name.');
  if (!v.package) problems.push('Select a package.');
  if (!v.startMonth) problems.push('Select the start month.');
  if (v.startYear < 2000 || v.startYear > 2100) problems.push('Select the start year.');
  if (isNaN(v.discount) || v.discount < 0) problems.push('Discount must be zero or more.');
  v.section = p ? p.section : (old ? old[C['Section']] : '');
  if (p && SECTIONS.indexOf(v.section) < 0) problems.push('Program "' + v.program + '" has no valid Section in Settings.');
  // price: keep the recorded price when program + package did not change
  if (old && String(old[C['Program']]).toLowerCase() === v.program.toLowerCase() &&
      String(old[C['Package']]).toLowerCase() === v.package.toLowerCase() && Number(old[C['Program Fee']]) > 0) {
    v.months = Number(old[C['Months']]); v.fee = Number(old[C['Program Fee']]);
  } else if (v.package) {
    var pk = priceAt_(settings.prices, v.program, v.package, v.startYear * 12 + v.startMonth - 1);
    if (!pk) problems.push('Package "' + v.package + '" is not listed for ' + v.program + ' in Settings.');
    else { v.months = pk.months; v.fee = pk.fee; }
  }
  if (!problems.length) {
    if (!(v.months >= 1 && v.months <= 12)) problems.push('The package must cover 1 to 12 months.');
    if (!(v.fee > 0)) problems.push('The package has no fee in Settings.');
    if (v.discount > v.fee) problems.push('The discount is greater than the program fee.');
  }
  if (v.status === 'Dropped') {
    if (!old) problems.push('"Dropped" is only used when editing an enrollment.');
    else if (!v.lastMonth || !v.lastYear) problems.push('Select the last month attended.');
  }
  if (problems.length) return { error: problems.join('\n') };
  v.net = v.fee - v.discount;
  v.perMonth = Math.round(v.net / v.months * 100) / 100;
  if (v.status === 'Dropped') {
    var start = v.startYear * 12 + v.startMonth - 1, last = v.lastYear * 12 + v.lastMonth - 1;
    if (last < start || last > start + v.months - 1) return { error: 'The last month attended is outside this package (' +
      monthRangeText_(v.startMonth, v.startYear, v.months) + ').' };
    if (last === start + v.months - 1) return { error: 'That is the final month of the package - the student completes it normally, no drop needed.' };
  }
  return v;
}

function attendedAbs_(startMonth, startYear, months, status, lastMonth, lastYear) {
  var start = startYear * 12 + startMonth - 1, n = months;
  if (status === 'Dropped' && lastMonth && lastYear) n = (lastYear * 12 + lastMonth - 1) - start + 1;
  var out = [];
  for (var i = 0; i < n; i++) out.push(start + i);
  return out;
}

function duplicateMonths_(rows, v, excludeId) {
  var mine = attendedAbs_(v.startMonth, v.startYear, v.months, v.status, v.lastMonth, v.lastYear);
  var hits = {};
  rows.forEach(function (r) {
    if (r[C['Enrollment ID']] === excludeId || r[C['Status']] === 'Cancelled') return;
    if (String(r[C['Section']]) !== v.section) return;
    if (clean_(r[C['Full Name']]).toLowerCase() !== v.name.toLowerCase()) return;
    attendedAbs_(monthIndex_(r[C['Start Month']]), Number(r[C['Start Year']]), Number(r[C['Months']]),
      r[C['Status']], monthIndex_(r[C['Last Month Attended']]), Number(r[C['Last Month Year']])).forEach(function (a) {
      if (mine.indexOf(a) >= 0) hits[a] = true;
    });
  });
  var list = Object.keys(hits).map(Number).sort(function (a, b) { return a - b; })
    .map(function (a) { return MONTHS[a % 12] + ' ' + Math.floor(a / 12); });
  return list.join(', ');
}

function findStudentId_(rows, name) {
  for (var i = 0; i < rows.length; i++) {
    if (clean_(rows[i][C['Full Name']]).toLowerCase() === name.toLowerCase() && rows[i][C['Student ID']]) return rows[i][C['Student ID']];
  }
  return '';
}

function nextId_(rows, col, prefix) {
  var mx = 0;
  rows.forEach(function (r) {
    var s = String(r[col]);
    if (s.indexOf(prefix) === 0) { var n = parseInt(s.substring(prefix.length), 10); if (n > mx) mx = n; }
  });
  return prefix + ('0000' + (mx + 1)).slice(-4);
}

function findRow_(rows, id) {
  for (var i = 0; i < rows.length; i++) if (String(rows[i][C['Enrollment ID']]).toUpperCase() === String(id).toUpperCase()) return i;
  return -1;
}

// Writes run one at a time (script lock). The lock is held only while writing: the fresh page data
// (getBootstrap) is read after it is released, so other people never wait long.
var REFRESH_ = { refresh: true };   // placeholder in a result: "send fresh page data"
var lockHeld_ = false;
function withLock_(fn) {
  if (lockHeld_) return finishResult_(fn());                       // already inside a locked write
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { ok: false, busy: true, message: 'The app is busy saving another change. Please wait a few seconds and try again.' };
  }
  var res;
  lockHeld_ = true;
  try { res = fn(); try { SpreadsheetApp.flush(); } catch (e) { } }
  finally { lockHeld_ = false; lock.releaseLock(); }
  return finishResult_(res);
}
function finishResult_(res) {
  if (res && res.data === REFRESH_) res.data = getBootstrap();
  return res;
}

function monthIndex_(m) {
  if (typeof m === 'number') return m >= 1 && m <= 12 ? m : 0;
  var s = String(m || '').trim().toLowerCase();
  if (!s) return 0;
  for (var i = 0; i < 12; i++) if (MONTHS[i].toLowerCase() === s || MONTHS[i].toLowerCase().substring(0, 3) === s.substring(0, 3)) return i + 1;
  return 0;
}

function monthRangeText_(m, y, n) {
  var end = y * 12 + m - 1 + n - 1;
  return MONTHS[m - 1] + ' ' + y + (n > 1 ? ' - ' + MONTHS[end % 12] + ' ' + Math.floor(end / 12) : '');
}

function clean_(s) { return String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim(); }

function properName_(s) {
  s = s.toLowerCase();
  var out = '', prev = ' ';
  for (var i = 0; i < s.length; i++) {
    var ch = s.charAt(i);
    out += (' -\'.('.indexOf(prev) >= 0) ? ch.toUpperCase() : ch;
    prev = ch;
  }
  return out;
}

/**
 * ONE-TIME: run from the Apps Script editor (select standardizeOneOnOne, press Run) in each branch.
 * 1. Every One-on-One Tutoring program gets the same packages (ONE_ON_ONE_PACKAGES) in the price list.
 * 2. Old package names on existing enrollments are renamed (ONE_ON_ONE_RENAME), e.g. "1 Month" -> "1 Month (2x)".
 * Safe to run again. Group programs (Toddlers, Preschool) are not touched.
 */
function standardizeOneOnOne() {
  var res = standardizeOneOnOne_();
  Logger.log(res.message);
  try { SpreadsheetApp.getUi().alert(res.message); } catch (e) { }
  return res;
}

/**
 * Runs by itself when the app opens: applies the standard One-on-One packages once (and again whenever
 * ONE_ON_ONE_PACKAGES changes), or if a One-on-One program has no packages in the price list.
 */
function autoOneOnOne_() {
  var props = PropertiesService.getScriptProperties(), ver = JSON.stringify(ONE_ON_ONE_PACKAGES);
  var st = readSettings_();
  var missing = st.programs.some(function (p) {
    return p.section === 'One-on-One Tutoring' && !st.prices.some(function (x) { return x.program.toLowerCase() === p.program.toLowerCase(); });
  });
  if (props.getProperty('ONE_ON_ONE_STD') === ver && !missing) return;
  var res = standardizeOneOnOne_();
  if (res && res.ok) props.setProperty('ONE_ON_ONE_STD', ver);
}

function standardizeOneOnOne_() {
  return withLock_(function () {
    ensureSetup_();
    var s = ss_(), set = s.getSheetByName(SH_SET), settings = readSettings_();
    var one = {};
    settings.programs.forEach(function (p) { if (p.section === 'One-on-One Tutoring') one[p.program.toLowerCase()] = p.program; });
    var names = Object.keys(one).map(function (k) { return one[k]; });
    if (!names.length) return { ok: false, message: 'No One-on-One Tutoring programs in Settings.' };
    // price list: keep other programs' rows, replace the One-on-One rows
    var rows = settings.prices.filter(function (p) { return !one[p.program.toLowerCase()]; })
      .map(function (p) { return [p.program, p.package, p.months, p.fee, p.eff]; });
    names.forEach(function (n) { ONE_ON_ONE_PACKAGES.forEach(function (k) { rows.push([n, k[0], k[1], k[2], '']); }); });
    writePrices_(set, rows);
    // rename packages on existing enrollments (and in the Deleted sheet)
    var renamed = 0;
    [SH_ENR, SH_DEL].forEach(function (name) {
      var sh = s.getSheetByName(name); if (!sh || sh.getLastRow() < 2) return;
      var rng = sh.getRange(2, 1, sh.getLastRow() - 1, ENR_HEADERS.length), vals = rng.getValues(), changed = false;
      vals.forEach(function (r) {
        if (!one[clean_(r[C['Program']]).toLowerCase()]) return;
        var to = ONE_ON_ONE_RENAME[clean_(r[C['Package']]).toLowerCase()];
        if (to) { r[C['Package']] = to; changed = true; if (name === SH_ENR) renamed++; }
      });
      if (changed) sh.getRange(2, C['Package'] + 1, vals.length, 1).setValues(vals.map(function (r) { return [r[C['Package']]]; }));
    });
    return { ok: true, message: 'One-on-One packages set for ' + names.join(', ') + ' (' + ONE_ON_ONE_PACKAGES.length +
      ' packages each). ' + renamed + ' enrollment(s) renamed to the new package names.' };
  });
}

// =============================================================================
// IMPORT (Excel "Enrollment History" / "Previous Years" pasted at Import!A3)
// =============================================================================
function importFromSheet() {
  var res = importRows_();
  try { SpreadsheetApp.getUi().alert(res.message); } catch (e) { }
  return res;
}

function importRows_() {
  ensureSetup_();
  var imp = ss_().getSheetByName(SH_IMP);
  var last = imp.getLastRow(), lastC = imp.getLastColumn();
  if (last < 4) return { ok: false, message: 'Nothing to import. Paste the table (with its header row) at Import!A3.' };
  try {
    return importTable_(imp.getRange(3, 1, last - 2, lastC).getValues());
  } catch (e) {
    return { ok: false, message: e.message };
  }
}

/**
 * Owner only - called by the website's Settings > Upload data.
 * payload = {table: [[header...], [row...], ...], programs: [[Program, Section, Short label]...],
 *            packages: [[Program, Package, Months, Fee]...], updateCatalog: true/false}
 * Dates arrive as ISO strings.
 */
/** The "Deleted" sheet: copies of removed enrollment rows (+ Deleted By, Deleted At). */
function binSheet_(s) {
  var bin = s.getSheetByName(SH_DEL);
  if (!bin) {
    bin = s.insertSheet(SH_DEL);
    bin.getRange(1, 1, 1, ENR_HEADERS.length + 2).setValues([ENR_HEADERS.concat(['Deleted By', 'Deleted At'])])
      .setFontWeight('bold').setBackground('#7f1d1d').setFontColor('#ffffff');
    bin.setFrozenRows(1);
  }
  return bin;
}

function importUpload(payload) {
  if (!canEditSettings_()) return { ok: false, message: 'Only the owner can upload data.' };
  ensureSetup_();
  return withLock_(function () {
    var parts = [];
    try {
      if (payload && payload.updateCatalog && payload.programs && payload.programs.length) {
        parts.push(writeCatalog_(payload.programs, payload.packages || []));
      }
      var hasRows = payload && payload.table && payload.table.length > 1;
      var backup = null, sh = ss_().getSheetByName(SH_ENR);
      if (hasRows && payload.replaceAll && sh.getLastRow() > 1) {
        // Replace: copy every current enrollment to the "Deleted" sheet, then empty the Enrollments sheet.
        backup = sh.getRange(2, 1, sh.getLastRow() - 1, ENR_HEADERS.length).getValues();
        var who = myEmail_() + ' (replaced by upload)', now = new Date();
        binSheet_(ss_()).getRange(binSheet_(ss_()).getLastRow() + 1, 1, backup.length, ENR_HEADERS.length + 2)
          .setValues(backup.map(function (r) { return r.concat([who, now]); }));
        sh.getRange(2, 1, backup.length, ENR_HEADERS.length).clearContent();
      }
      var res;
      try {
        res = hasRows ? importTable_(payload.table) : { ok: true, message: 'No enrollment rows in the file.' };
        if (backup && !res.imported) throw new Error(res.message || 'Nothing was imported.');
      } catch (e) {
        if (backup) {   // put the old data back
          var n = sh.getLastRow() - 1;
          if (n > 0) sh.getRange(2, 1, n, ENR_HEADERS.length).clearContent();
          sh.getRange(2, 1, backup.length, ENR_HEADERS.length).setValues(backup);
          throw new Error('The upload did not go through, so your existing ' + backup.length + ' enrollments were kept. ' + e.message);
        }
        throw e;
      }
      if (backup) parts.push('Replaced ' + backup.length + ' earlier enrollment(s); a copy is in the "Deleted" sheet.');
      parts.push(res.message);
      return { ok: true, message: parts.join('\n'), imported: res.imported || 0, skipped: res.skipped || 0, data: REFRESH_ };
    } catch (e) {
      return { ok: false, message: e.message };
    }
  });
}

/** Replaces the Settings programs table (D) and price list (H) with the uploaded ones. */
function writeCatalog_(programs, packages) {
  var progs = programs.map(function (r) { return [clean_(r[0]), clean_(r[1]), clean_(r[2])]; }).filter(function (r) { return r[0]; });
  var pkgs = packages.map(function (r) { return [clean_(r[0]), clean_(r[1]), Number(r[2]) || 0, Number(r[3]) || 0, effText_(r[4])]; }).filter(function (r) { return r[0] && r[1]; });
  progs.forEach(function (r) {
    if (SECTIONS.indexOf(r[1]) < 0) throw new Error('Program "' + r[0] + '" has an unknown section "' + r[1] + '". Use: ' + SECTIONS.join(', ') + '.');
  });
  pkgs.forEach(function (r) {
    if (!(r[2] >= 1 && r[2] <= 12) || !(r[3] > 0)) throw new Error('Package "' + r[0] + ' - ' + r[1] + '" needs 1-12 months and a fee.');
  });
  var set = ss_().getSheetByName(SH_SET);
  var rows = Math.max(set.getLastRow(), 4 + Math.max(progs.length, pkgs.length)) - 3;
  set.getRange(4, 4, rows, 3).setValues(Array.apply(null, Array(rows)).map(function () { return ['', '', '']; }));
  set.getRange(4, 8, rows, 5).setValues(Array.apply(null, Array(rows)).map(function () { return ['', '', '', '', '']; }));
  if (progs.length) set.getRange(4, 4, progs.length, 3).setValues(progs);
  if (pkgs.length) writePrices_(set, pkgs);
  return 'Programs and price list updated (' + progs.length + ' programs, ' + pkgs.length + ' packages).';
}

/** vals[0] = header row; columns are matched by header name. */
function importTable_(vals) {
  var s = ss_();
  var head = vals[0].map(function (h) { return clean_(h).toLowerCase(); });
  var alias = { 'months covered (this year)': 'months covered', 'drop month': 'last month attended',
    'last month': 'last month attended' };
  var col = {};
  head.forEach(function (h, i) { col[alias[h] || h] = i; });
  ['enrollment id', 'full name', 'program', 'package', 'start month'].forEach(function (k) {
    if (!(k in col)) throw new Error('The data needs a "' + k + '" column in its header row.');
  });
  var g = function (r, k) { return (k in col) ? r[col[k]] : ''; };
  var rows = readEnrollments_();
  var have = {};
  rows.forEach(function (r) { have[String(r[0]).toUpperCase()] = true; });
  var settings = readSettings_();
  var out = [], skipped = 0;
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    var eid = clean_(g(r, 'enrollment id')).toUpperCase();
    if (!eid) continue;
    if (have[eid]) { skipped++; continue; }           // already imported (also skips carry-over copies)
    var program = clean_(g(r, 'program'));
    var p = settings.programs.filter(function (x) { return x.program.toLowerCase() === program.toLowerCase(); })[0];
    var section = clean_(g(r, 'section')) || (p ? p.section : '');
    var months = Number(g(r, 'months')) || 0;
    var startYear = Number(g(r, 'start year')) || Number(g(r, 'record year')) || new Date().getFullYear();
    var fee = Number(g(r, 'program fee')) || 0, disc = Number(g(r, 'discount')) || 0;
    var net = Number(g(r, 'net price')) || (fee - disc);
    var status = clean_(g(r, 'status')) || 'Active';
    out.push([eid, clean_(g(r, 'student id')), toDate_(g(r, 'date submitted')) || new Date(), clean_(g(r, 'type')) || 'New',
      program, section, properName_(clean_(g(r, 'full name'))), clean_(g(r, 'package')), months,
      MONTHS[monthIndex_(g(r, 'start month')) - 1] || '', startYear, fee, disc, net,
      Number(g(r, 'per month')) || (months ? Math.round(net / months * 100) / 100 : 0), status,
      clean_(g(r, 'last month attended')), g(r, 'last month year') || '', new Date(),
      (clean_(g(r, 'remarks')) + ' Imported.').trim()]);
    have[eid] = true;
  }
  // give missing Student IDs, matching by name
  var all = rows.concat(out);
  out.forEach(function (r) {
    if (!r[1]) {
      var sid = findStudentId_(all.filter(function (x) { return x[1]; }), r[6]);
      r[1] = sid || nextId_(all, 1, 'STU-' + r[10] + '-');
    }
  });
  if (out.length) s.getSheetByName(SH_ENR).getRange(rows.length + 2, 1, out.length, ENR_HEADERS.length).setValues(out);
  return { ok: true, imported: out.length, skipped: skipped,
    message: 'Imported ' + out.length + ' enrollment(s). Skipped ' + skipped + ' already in the system.' };
}

function toDate_(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v)) { var d = new Date(v); return isNaN(d.getTime()) ? null : d; }
  return null;
}

// =============================================================================
// SAMPLE DATA (fictional names, for trying the app)
// =============================================================================
function loadSampleData() {
  ensureSetup_();
  var sh = ss_().getSheetByName(SH_ENR);
  if (sh.getLastRow() > 1) {
    try { SpreadsheetApp.getUi().alert('The Enrollments sheet already has data - sample data was not added.'); } catch (e) { }
    return { ok: false, message: 'Enrollments already has data.' };
  }
  var first = ['Amara', 'Bea', 'Caleb', 'Dana', 'Eli', 'Faith', 'Gab', 'Hana', 'Ivan', 'Jade', 'Kai', 'Lia', 'Migo',
    'Nina', 'Oli', 'Pia', 'Rafa', 'Sofi', 'Tino', 'Uma', 'Vince', 'Wyn', 'Xia', 'Yuri', 'Zoe', 'Aki', 'Bryce', 'Cara'];
  var last = ['Santos', 'Reyes', 'Cruz', 'Garcia', 'Mendoza', 'Torres', 'Flores', 'Ramos', 'Lim', 'Tan', 'Navarro', 'Aquino'];
  var settings = readSettings_();
  var y = new Date().getFullYear(), seed = 7;
  var rnd = function () { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; };
  var rows = [], n = 0;
  for (var i = 0; i < 46; i++) {
    var pk = settings.packages[Math.floor(rnd() * settings.packages.length)];
    var prog = settings.programs.filter(function (x) { return x.program === pk.program; })[0];
    var name = first[i % first.length] + ' ' + last[Math.floor(rnd() * last.length)];
    var sm = 1 + Math.floor(rnd() * 11), sy = rnd() < 0.2 ? y - 1 : y;
    var disc = rnd() < 0.25 ? 1000 : 0, net = pk.fee - disc;
    n++;
    var status = rnd() < 0.08 && pk.months > 2 ? 'Dropped' : 'Active';
    var lastAbs = sy * 12 + sm - 1 + Math.max(0, pk.months - 2);
    rows.push([(sy === y ? 'UPK-' + y : 'UPK-' + (y - 1)) + '-' + ('000' + n).slice(-4), 'STU-' + y + '-' + ('000' + n).slice(-4),
      new Date(sy, sm - 1, 1), 'New', pk.program, prog.section, name, pk.package, pk.months, MONTHS[sm - 1], sy, pk.fee, disc,
      net, Math.round(net / pk.months * 100) / 100, status, status === 'Dropped' ? MONTHS[lastAbs % 12] : '',
      status === 'Dropped' ? Math.floor(lastAbs / 12) : '', new Date(), 'Sample data.']);
  }
  sh.getRange(2, 1, rows.length, ENR_HEADERS.length).setValues(rows);
  try { SpreadsheetApp.getUi().alert('Sample data added (' + rows.length + ' fictional enrollments).'); } catch (e) { }
  return { ok: true };
}

/**
 * UpKidz — Online Student Registration (Google Apps Script web app)
 *
 * Files in the Apps Script project:
 *   Code.gs  ·  Index.html (parent form)  ·  Admin.html (staff page)  ·  Styles.html (shared design)
 *
 * Setup:
 *  1. Open a Google Sheet > Extensions > Apps Script. Add the four files above
 *     (HTML files are named Index, Admin and Styles — without ".html").
 *  2. Project Settings (gear icon) > Script Properties > Add property
 *       ADMIN_PASSCODE = a passcode for staff
 *  3. Deploy > New deployment > Web app
 *       Execute as: Me   ·   Who has access: Anyone   (parents need no Google account)
 *  4. Staff page:  <web app URL>?page=admin
 *     Generate parent links there; each link looks like <web app URL>?r=XXXXXXXXXXXX
 *
 * Data is kept in two tabs that are created automatically: "Registrations" and "Links".
 */

const SHEET_ID = '';        // leave blank when the script is bound to the sheet
const WEB_APP_URL = '';     // optional: paste the /exec URL if generated links show the wrong address
const REG_SHEET = 'Registrations';
const LINK_SHEET = 'Links';
const REG_HEADERS = ['Timestamp', 'Student Full Name', 'Birthday', 'Address',
  'Parent/Guardian Name', 'Contact Number', 'Link', 'Link ID', 'Status'];
const LINK_HEADERS = ['Link ID', 'Label', 'Created', 'Max Registrations', 'Active'];
const STATUSES = ['New', 'Confirmed', 'Cancelled'];

/* =====================================================================
   Pages
   ===================================================================== */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.page === 'admin') return render_('Admin', 'UpKidz · Registrations', {});

  const token = String(p.r || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 32);
  const check = checkLink_(token);
  return render_('Index', 'UpKidz · Student Registration', {
    token: token,
    linkOk: check.ok,
    linkMessage: check.message || ''
  });
}

function render_(file, title, vars) {
  const t = HtmlService.createTemplateFromFile(file);
  Object.keys(vars).forEach(k => t[k] = vars[k]);
  return t.evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Used in the HTML files: <?!= include('Styles') ?> */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* =====================================================================
   Parent form
   ===================================================================== */

/** Called from Index.html with google.script.run.submitRegistration(data). */
function submitRegistration(data) {
  const clean = validate_(data);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const check = checkLink_(clean.token);
    if (!check.ok) throw new Error(check.message);

    getRegSheet_().appendRow([
      new Date(),
      clean.studentName,
      clean.birthday,
      clean.address,
      clean.parentName,
      "'" + clean.contact,       // keep leading zeros / "+" as text
      check.link.label,
      check.link.id,
      'New'
    ]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Is this link usable? Returns { ok, message, link }. */
function checkLink_(token) {
  const closed = 'This registration link is not active. Please ask the school for a new link.';
  if (!token) return { ok: false, message: closed };
  const link = readLinks_().filter(l => l.id === token)[0];
  if (!link || !link.active) return { ok: false, message: closed };
  if (link.maxUses && countUses_(token) >= link.maxUses) {
    return { ok: false, message: 'This registration link has reached its limit. Please ask the school for a new link.' };
  }
  return { ok: true, link: link };
}

function validate_(d) {
  if (!d || typeof d !== 'object') throw new Error('No form data received.');
  const s = v => String(v == null ? '' : v).trim().replace(/\s+/g, ' ');

  const out = {
    token: String(d.token || '').replace(/[^a-zA-Z0-9]/g, ''),
    studentName: s(d.studentName),
    address: String(d.address == null ? '' : d.address).trim(),
    parentName: s(d.parentName),
    contact: s(d.contact)
  };

  if (out.studentName.length < 2) throw new Error("Please enter the student's full name.");
  if (out.parentName.length < 2) throw new Error("Please enter the parent/guardian's name.");
  if (out.address.length < 5) throw new Error('Please enter a complete address.');

  const digits = out.contact.replace(/\D/g, '');
  if (!/^[+\d][\d\s()-]*$/.test(out.contact) || digits.length < 7 || digits.length > 15) {
    throw new Error('Please enter a valid contact number.');
  }

  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s(d.birthday));
  if (!m) throw new Error("Please enter the student's birthday.");
  const bday = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (bday.getMonth() !== Number(m[2]) - 1 || bday > new Date()) {
    throw new Error('Birthday must be a valid date that is not in the future.');
  }
  out.birthday = bday;

  ['studentName', 'address', 'parentName'].forEach(k => out[k] = noFormula_(out[k]));
  return out;
}

/* =====================================================================
   Staff page (Admin.html). Every call checks the passcode on the server.
   ===================================================================== */

function adminGetData(pass) {
  checkPass_(pass);
  const tz = Session.getScriptTimeZone();
  const fmt = (d, f) => d instanceof Date ? Utilities.formatDate(d, tz, f) : '';
  const base = webAppUrl_();

  const sheet = getRegSheet_();
  const n = sheet.getLastRow() - 1;
  const rows = n > 0 ? sheet.getRange(2, 1, n, REG_HEADERS.length).getValues() : [];
  const registrations = rows.map((r, i) => ({
    row: i + 2,
    stamp: r[0] instanceof Date ? r[0].getTime() : 0,
    date: fmt(r[0], 'yyyy-MM-dd'),
    time: fmt(r[0], 'h:mm a'),
    student: String(r[1]),
    birthday: fmt(r[2], 'yyyy-MM-dd'),
    address: String(r[3]),
    parent: String(r[4]),
    contact: String(r[5]),
    linkLabel: String(r[6] || ''),
    linkId: String(r[7] || ''),
    status: STATUSES.indexOf(r[8]) >= 0 ? r[8] : 'New'
  })).filter(r => r.student);

  const uses = {};
  registrations.forEach(r => uses[r.linkId] = (uses[r.linkId] || 0) + 1);
  const links = readLinks_().map(l => ({
    id: l.id, label: l.label, maxUses: l.maxUses, active: l.active,
    created: fmt(l.created, 'yyyy-MM-dd'),
    uses: uses[l.id] || 0,
    url: base + '?r=' + l.id
  }));

  return {
    registrations: registrations.reverse(),     // newest first
    links: links.reverse(),
    statuses: STATUSES,
    today: fmt(new Date(), 'yyyy-MM-dd'),
    sheetUrl: getSpreadsheet_().getUrl(),
    baseUrl: base
  };
}

function adminCreateLink(pass, label, maxUses) {
  checkPass_(pass);
  label = noFormula_(String(label || '').trim().replace(/\s+/g, ' ').slice(0, 80));
  if (label.length < 2) throw new Error('Please give the link a name, e.g. "Nursery · SY 2027".');
  const max = Math.floor(Number(maxUses) || 0);
  if (max < 0) throw new Error('Limit must be a positive number, or left blank for no limit.');

  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  getLinkSheet_().appendRow([id, label, new Date(), max || '', true]);
  return adminGetData(pass);
}

function adminSetLinkActive(pass, id, active) {
  checkPass_(pass);
  const sheet = getLinkSheet_();
  const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (ids[i][0] === id) { sheet.getRange(i + 1, 5).setValue(!!active); return adminGetData(pass); }
  }
  throw new Error('Link not found.');
}

function adminSetStatus(pass, row, stamp, status) {
  checkPass_(pass);
  if (STATUSES.indexOf(status) < 0) throw new Error('Unknown status.');
  const sheet = getRegSheet_();
  row = Number(row);
  if (row < 2 || row > sheet.getLastRow()) throw new Error('Registration not found. Please refresh.');
  const ts = sheet.getRange(row, 1).getValue();
  if (!(ts instanceof Date) || ts.getTime() !== Number(stamp)) {
    throw new Error('The sheet has changed since you loaded it. Please refresh.');
  }
  sheet.getRange(row, 9).setValue(status);
  return { ok: true };
}

function checkPass_(pass) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('admin_fails') || 0);
  if (fails >= 10) throw new Error('Too many wrong passcodes. Please try again in 15 minutes.');
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSCODE');
  if (!real) throw new Error('No admin passcode is set yet. In Apps Script, add ADMIN_PASSCODE under Project Settings > Script Properties.');
  if (String(pass || '') !== real) {
    cache.put('admin_fails', String(fails + 1), 900);
    throw new Error('Wrong passcode.');
  }
}

/* =====================================================================
   Sheets
   ===================================================================== */

function getSpreadsheet_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function getRegSheet_() {
  const sheet = ensureSheet_(REG_SHEET, REG_HEADERS, '#F96419');
  if (!sheet.getRange('A2').getNumberFormat().match(/y/)) {
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sheet.getRange('C:C').setNumberFormat('mmm d, yyyy');
  }
  return sheet;
}

function getLinkSheet_() {
  return ensureSheet_(LINK_SHEET, LINK_HEADERS, '#0B8E97');
}

/** Creates the tab if needed and makes sure its header row is complete. */
function ensureSheet_(name, headers, color) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  const head = sheet.getRange(1, 1, 1, headers.length);
  if (head.getValues()[0].join('|') !== headers.join('|')) {
    head.setValues([headers]).setFontWeight('bold').setBackground(color).setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readLinks_() {
  const sheet = getLinkSheet_();
  const n = sheet.getLastRow() - 1;
  if (n < 1) return [];
  return sheet.getRange(2, 1, n, LINK_HEADERS.length).getValues()
    .filter(r => r[0])
    .map(r => ({
      id: String(r[0]), label: String(r[1]), created: r[2],
      maxUses: Number(r[3]) || 0,
      active: r[4] === true || String(r[4]).toUpperCase() === 'TRUE'
    }));
}

function countUses_(id) {
  const sheet = getRegSheet_();
  const n = sheet.getLastRow() - 1;
  if (n < 1) return 0;
  return sheet.getRange(2, 8, n, 1).getValues().filter(r => r[0] === id).length;
}

function webAppUrl_() {
  return WEB_APP_URL || ScriptApp.getService().getUrl();
}

/** Stop text from being read as a spreadsheet formula. */
function noFormula_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

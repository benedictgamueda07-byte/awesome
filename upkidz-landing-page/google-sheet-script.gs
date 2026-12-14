/**
 * UpKidz: registration form + private dashboard, in ONE script inside your Google Sheet.
 *
 * SETUP
 * 1. In the registrations Sheet: Extensions > Apps Script.
 * 2. Replace everything in the .gs file with this whole file.
 * 3. Click + > HTML, name it exactly: Index   and paste Index.html into it.
 * 4. Change DASHBOARD_KEY below to your own secret (long, no spaces), e.g. upkidz-7Kq29-mangga-Rt84
 * 5. Save. Deploy > Manage deployments > (pencil) Edit > Version: New version > Deploy.
 *      Execute as: Me     Who has access: Anyone      (same as before, the link stays the same)
 *
 * FORM:       the website sends registrations to the web app link (doPost).
 * DASHBOARD:  open the same link + ?key=YOUR_SECRET
 *             e.g. https://script.google.com/macros/s/AKfy.../exec?key=upkidz-7Kq29-mangga-Rt84
 *             Anyone with that full link can see the registrations: keep it private.
 */
const DASHBOARD_KEY = 'CHANGE-ME';
const PROMO_DEADLINE = new Date(2026, 11, 31, 23, 59, 59); // early-bird last day
const PROOF_FOLDER = 'UpKidz Payment Proofs';
const STATUSES = ['New', 'Contacted', 'Reserved', 'Paid in full', 'Cancelled'];
const BRANCHES = ['Alaminos City', 'Lingayen', 'Mangaldan', 'Urdaneta City'];
const COLUMNS = [
  'submitted_at', 'student_name', 'birthday', 'age', 'branch', 'program', 'home_address',
  'parent_name', 'phone', 'email',
  'consent', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'fbclid'
];

function sheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; }

/* ---------------- FORM: the website sends registrations here ---------------- */
function doPost(e) {
  if (!e || !e.parameter) throw new Error('This runs when the website sends a form. Test it from the website, not the Run button.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = sheet_();
    if (sheet.getLastRow() === 0) sheet.appendRow(['received'].concat(COLUMNS));
    const p = e.parameter;
    // A leading ' stops typed text like "=..." from running as a formula
    const clean = function (v) { v = String(v || ''); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    // Save as plain text so phone numbers keep their leading 0 and birthdays stay dd/mm/yyyy
    const values = [new Date()].concat(COLUMNS.map(function (c) { return clean(p[c]); }));
    const r = sheet.getLastRow() + 1;
    sheet.getRange(r, 2, 1, COLUMNS.length).setNumberFormat('@');
    sheet.getRange(r, 1, 1, values.length).setValues([values]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- DASHBOARD: link + ?key=YOUR_SECRET ---------------- */
function doGet(e) {
  const key = e && e.parameter && e.parameter.key;
  if (!key) return ContentService.createTextOutput('UpKidz registration form is connected. (v2: add ?key=YOUR-SECRET to open the dashboard)');
  if (DASHBOARD_KEY === 'CHANGE-ME' || String(DASHBOARD_KEY).length < 12)
    return ContentService.createTextOutput('Dashboard is off: change DASHBOARD_KEY in Code.gs to your own secret (12+ characters), Save, then Deploy a New version.');
  if (!keyOk_(key)) return ContentService.createTextOutput('Wrong key. The word after ?key= must match DASHBOARD_KEY in Code.gs exactly (capitals and dashes too).');
  const t = HtmlService.createTemplateFromFile('Index');
  t.key = key;
  return t.evaluate().setTitle('UpKidz Registrations').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function keyOk_(key) {
  return DASHBOARD_KEY && DASHBOARD_KEY !== 'CHANGE-ME' && DASHBOARD_KEY.length >= 12 && key === DASHBOARD_KEY;
}
function check_(key) { if (!keyOk_(key)) throw new Error('Not allowed. Open the dashboard with the correct ?key= link.'); }

// Adds the dashboard's own columns (status, proof_id) if missing
function headers_(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  ['status', 'proof_id'].forEach(function (c) {
    if (h.indexOf(c) < 0) { h.push(c); sh.getRange(1, h.length).setValue(c); }
  });
  return h;
}

function getRegistrations(key) {
  check_(key);
  const sh = sheet_(), h = headers_(sh), n = sh.getLastRow() - 1;
  const info = { file: sh.getParent().getName(), tab: sh.getName(), dataRows: Math.max(n, 0),
    missing: ['student_name', 'parent_name', 'branch', 'program'].filter(function (c) { return h.indexOf(c) < 0; }) };
  let rows = [];
  if (n > 0) {
    const range = sh.getRange(2, 1, n, h.length), vals = range.getValues(), disp = range.getDisplayValues();
    rows = disp.map(function (r, i) {
      const o = { row: i + 2 };
      h.forEach(function (k, j) { if (k) o[k] = r[j]; });
      const rec = vals[i][0] instanceof Date ? vals[i][0] : new Date(vals[i][0]);
      o.received_ms = isNaN(rec) ? 0 : rec.getTime();
      o.promo = o.received_ms && o.received_ms <= PROMO_DEADLINE.getTime() ? 'Early Bird Term 1 2027' : 'Regular';
      o.status = o.status || 'New';
      o.has_proof = !!o.proof_id;
      delete o.proof_id;
      return o;
    }).filter(function (o) { return o.received || o.student_name || o.parent_name; });
    rows.reverse();
  }
  return JSON.parse(JSON.stringify({ rows: rows, statuses: STATUSES, branches: BRANCHES, info: info }));
}

function updateField(key, row, field, value) {
  check_(key);
  if (field === 'status' && STATUSES.indexOf(value) < 0) throw new Error('Unknown status');
  if (field === 'branch' && BRANCHES.indexOf(value) < 0) throw new Error('Unknown branch');
  if (field !== 'status' && field !== 'branch') throw new Error('This field cannot be changed here');
  const sh = sheet_(), h = headers_(sh);
  sh.getRange(row, h.indexOf(field) + 1).setValue(value);
  return true;
}

function folder_() {
  const it = DriveApp.getFoldersByName(PROOF_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PROOF_FOLDER);
}
function proofCell_(row) { const sh = sheet_(), h = headers_(sh); return sh.getRange(row, h.indexOf('proof_id') + 1); }

function uploadProof(key, row, name, mime, b64) {
  check_(key);
  if (!/^image\/(png|jpe?g|webp|heic|heif)$/i.test(mime)) throw new Error('Please choose a photo (JPG or PNG).');
  const bytes = Utilities.base64Decode(b64);
  if (bytes.length > 8 * 1024 * 1024) throw new Error('Photo is too big (max 8 MB).');
  const cell = proofCell_(row), old = String(cell.getValue() || '');
  const f = folder_().createFile(Utilities.newBlob(bytes, mime, 'row' + row + '-' + String(name).replace(/[^\w.\-]/g, '_')));
  cell.setValue(f.getId());
  if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (err) {} }
  return true;
}

function getProof(key, row) {
  check_(key);
  const id = String(proofCell_(row).getValue() || '');
  if (!id) return null;
  const f = DriveApp.getFileById(id), b = f.getBlob();
  return { url: f.getUrl(), data: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
}

function removeProof(key, row) {
  check_(key);
  const cell = proofCell_(row), id = String(cell.getValue() || '');
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (err) {} }
  cell.setValue('');
  return true;
}

/**
 * UpKidz Registrations Dashboard
 * A private page for your team that reads the registrations Google Sheet.
 *
 * SETUP (once):
 * 1. Go to script.google.com > New project. Name it "UpKidz Dashboard".
 * 2. Paste this whole file into Code.gs.
 * 3. Click + (Files) > HTML, name it exactly: Index   and paste Index.html into it.
 * 4. Put your Sheet's ID below. It's the long part of the Sheet's link:
 *    docs.google.com/spreadsheets/d/  THIS_PART  /edit
 * 5. Deploy > New deployment > Web app
 *      Execute as: User accessing the web app
 *      Who has access: Anyone with Google account
 *    Only people you share the Sheet with (as Editor) can see the data.
 *    Keep this link private. Do NOT put it on the website.
 */
const SHEET_ID = 'PASTE_YOUR_SHEET_ID_HERE';
const PROMO_DEADLINE = new Date(2026, 11, 31, 23, 59, 59); // early-bird last day
const PROOF_FOLDER = 'UpKidz Payment Proofs';
const STATUSES = ['New', 'Contacted', 'Reserved', 'Paid in full', 'Cancelled'];
const BRANCHES = ['Alaminos City', 'Lingayen', 'Mangaldan', 'Urdaneta City'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('UpKidz Registrations')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  const id = String(SHEET_ID).trim();
  if (!id || id === 'PASTE_YOUR_SHEET_ID_HERE') throw new Error('SHEET_ID is not set in Code.gs.');
  if (/docs\.google\.com/.test(id)) throw new Error('SHEET_ID must be only the code between /d/ and /edit, not the whole link.');
  return SpreadsheetApp.openById(id).getSheets()[0];
}

// Adds the dashboard's own columns (status, proof_id) to the Sheet if they're missing
function headers_(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  ['status', 'proof_id'].forEach(function (c) {
    if (h.indexOf(c) < 0) { h.push(c); sh.getRange(1, h.length).setValue(c); }
  });
  return h;
}

function getRegistrations() {
  const sh = sheet_();
  const h = headers_(sh);
  const n = sh.getLastRow() - 1;
  const info = { file: sh.getParent().getName(), tab: sh.getName(), dataRows: Math.max(n, 0),
    missing: ['student_name', 'parent_name', 'branch', 'program'].filter(function (c) { return h.indexOf(c) < 0; }) };
  if (n < 1) return { rows: [], statuses: STATUSES, branches: BRANCHES, info: info };
  const range = sh.getRange(2, 1, n, h.length);
  const vals = range.getValues(), disp = range.getDisplayValues();
  const rows = disp.map(function (r, i) {
    const o = { row: i + 2 };
    h.forEach(function (k, j) { o[k] = r[j]; });
    const rec = vals[i][0] instanceof Date ? vals[i][0] : new Date(vals[i][0]);
    o.received_ms = isNaN(rec) ? 0 : rec.getTime();
    o.promo = o.received_ms && o.received_ms <= PROMO_DEADLINE.getTime() ? 'Early Bird Term 1 2027' : 'Regular';
    o.status = o.status || 'New';
    o.has_proof = !!o.proof_id;
    delete o.proof_id;
    return o;
  }).filter(function (o) { return o.received || o.student_name || o.parent_name; });
  rows.reverse();
  // Plain JSON so the browser always receives it
  return JSON.parse(JSON.stringify({ rows: rows, statuses: STATUSES, branches: BRANCHES, info: info }));
}

function updateField(row, field, value) {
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

function proofCell_(row) {
  const sh = sheet_(), h = headers_(sh);
  return sh.getRange(row, h.indexOf('proof_id') + 1);
}

function uploadProof(row, name, mime, b64) {
  if (!/^image\/(png|jpe?g|webp|heic|heif)$/i.test(mime)) throw new Error('Please choose a photo (JPG or PNG).');
  const bytes = Utilities.base64Decode(b64);
  if (bytes.length > 8 * 1024 * 1024) throw new Error('Photo is too big (max 8 MB).');
  const cell = proofCell_(row), old = String(cell.getValue() || '');
  const f = folder_().createFile(Utilities.newBlob(bytes, mime, 'row' + row + '-' + String(name).replace(/[^\w.\-]/g, '_')));
  cell.setValue(f.getId());
  if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} }
  return true;
}

function getProof(row) {
  const id = String(proofCell_(row).getValue() || '');
  if (!id) return null;
  const f = DriveApp.getFileById(id), b = f.getBlob();
  return { url: f.getUrl(), data: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
}

function removeProof(row) {
  const cell = proofCell_(row), id = String(cell.getValue() || '');
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
  cell.setValue('');
  return true;
}

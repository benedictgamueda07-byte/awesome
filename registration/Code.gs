/**
 * UpKidz — Online Student Registration (Google Apps Script web app)
 *
 * Features: parent form, registration links, programs, promos (e.g. Early Bird with dates),
 *           follow-up status, editing, deleting and printing registrations, and a staff dashboard with KPIs.
 *
 * Files in the Apps Script project:  Code.gs  ·  Index.html  (one page: parent form + staff page)
 *
 * Setup:
 *  1. Open a Google Sheet > Extensions > Apps Script. Paste Code.gs, then add an HTML file
 *     named "Index" and paste Index.html.
 *  2. Staff passcode: click the "UpKidz" logo on the form right after deploying and create one there.
 *     Change it any time from the staff page (Change passcode).
 *  3. Deploy > New deployment > Web app
 *       Execute as: Me   ·   Who has access: Anyone   (parents need no Google account)
 *     Google asks you to allow Sheets and Drive access (Drive keeps the proof-of-payment photos).
 *  4. Parent form: the web app URL (or a generated link). Staff page: click the "UpKidz" logo
 *     at the top of the form, or <web app URL>?page=admin
 *     Generate parent links there; each link looks like <web app URL>?r=XXXXXXXXXXXX
 *
 * Data is kept in tabs that are created automatically: "Registrations", "Links", "Programs" and "Promos".
 */

const SHEET_ID = '';        // leave blank when the script is bound to the sheet
const WEB_APP_URL = '';     // optional: paste the /exec URL if generated links show the wrong address
const ALLOW_DIRECT = true;  // true: the plain web app address opens the form (tracked as "Direct link")
const REG_SHEET = 'Registrations';
const LINK_SHEET = 'Links';
const PROMO_SHEET = 'Promos';
const PROGRAM_SHEET = 'Programs';
const REG_HEADERS = ['Timestamp', 'Student Full Name', 'Birthday', 'Address',
  'Parent/Guardian Name', 'Contact Number', 'Link', 'Link ID', 'Status', 'Promo', 'Promo ID', 'Program', 'Program ID', 'Parent Email',
  'Branch', 'Payment Proof', 'Payment Proof File ID', 'Parent Facebook', 'Staff Notes'];
const COL = { student: 2, birthday: 3, address: 4, parent: 5, contact: 6, status: 9, program: 12, programId: 13,
  email: 14, branch: 15, proofUrl: 16, proofId: 17, facebook: 18, notes: 19 };   // 1-based sheet columns
const LINK_HEADERS = ['Link ID', 'Label', 'Created', 'Max Registrations', 'Active'];
const PROGRAM_HEADERS = ['Program ID', 'Name', 'Description', 'Shown to Parents'];
const PROMO_HEADERS = ['Promo ID', 'Name', 'Details', 'Start Date', 'End Date', 'Link ID', 'Active'];
const STATUSES = ['New', 'Reserved', 'Cancelled'];
const PROOF_FOLDER = 'UpKidz Payment Proofs';   // Google Drive folder for proof-of-payment photos
const DEFAULT_SETTINGS = {       // change these on the staff page: Settings
  paymentNote: 'For online payment, please message us and we will send you the payment details.',
  messageUrl: '',                // e.g. https://m.me/YourFacebookPage
  branches: ['Alaminos', 'Lingayen', 'Mangaldan', 'Urdaneta']
};
const DEFAULT_PROGRAMS = [        // added once, when the Programs tab is first created
  ['Toddler', 'Ages 2–3'],
  ['Nursery', 'Ages 3–4'],
  ['Kindergarten', 'Ages 4–5']
];

/* =====================================================================
   Pages
   ===================================================================== */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const t = HtmlService.createTemplateFromFile('Index');
  t.page = p.page === 'admin' ? 'admin' : 'form';
  t.token = ''; t.linkOk = false; t.linkMessage = ''; t.promo = null; t.programs = [];
  t.baseUrl = webAppUrl_();
  t.settings = getSettings_();

  if (t.page === 'form') {
    t.token = String(p.r || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 32);
    const check = checkLink_(t.token);
    t.linkOk = check.ok;
    t.linkMessage = check.message || '';
    if (check.ok) {
      t.promo = promoForPage_(currentPromo_(t.token));
      t.programs = readPrograms_().filter(g => g.active).map(g => ({ id: g.id, name: g.name, description: g.description }));
    }
  }
  return t.evaluate()
    .setTitle(t.page === 'admin' ? 'UpKidz · Registrations' : 'UpKidz Online Registration')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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
    const promo = currentPromo_(clean.token);
    const programs = readPrograms_().filter(g => g.active);
    const program = programs.filter(g => g.id === clean.programId)[0] || null;
    if (programs.length && !program) throw new Error('Please choose a program.');
    const branches = getSettings_().branches;
    if (branches.length && branches.indexOf(clean.branch) < 0) throw new Error('Please choose a branch.');

    getRegSheet_().appendRow([
      new Date(),
      clean.studentName,
      clean.birthday,
      clean.address,
      clean.parentName,
      "'" + clean.contact,       // keep leading zeros / "+" as text
      check.link.label,
      check.link.id,
      'New',
      promo ? promo.name : '',
      promo ? promo.id : '',
      program ? program.name : '',
      program ? program.id : '',
      clean.email,
      clean.branch
    ]);
    return { ok: true, promo: promo ? promo.name : '' };
  } finally {
    lock.releaseLock();
  }
}

/** Is this link usable? Returns { ok, message, link }. */
function checkLink_(token) {
  const closed = 'This registration link is not active. Please ask the school for a new link.';
  if (!token) {
    return ALLOW_DIRECT ? { ok: true, link: { id: '', label: 'Direct link' } } : { ok: false, message: closed };
  }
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
    programId: String(d.programId || ''),
    studentName: s(d.studentName),
    address: String(d.address == null ? '' : d.address).trim(),
    parentName: s(d.parentName),
    contact: s(d.contact),
    email: s(d.email).toLowerCase(),
    branch: s(d.branch)
  };

  if (out.studentName.length < 2) throw new Error("Please enter the student's full name.");
  if (out.parentName.length < 2) throw new Error("Please enter the parent/guardian's name.");
  if (out.address.length < 5) throw new Error('Please enter a complete address.');

  const digits = out.contact.replace(/\D/g, '');
  if (!/^[+\d][\d\s()-]*$/.test(out.contact) || digits.length < 7 || digits.length > 15) {
    throw new Error('Please enter a valid contact number.');
  }
  if (out.email.length > 120 || !/^[^\s@"'<>=+]+@[^\s@"'<>]+\.[a-z]{2,}$/i.test(out.email)) {
    throw new Error('Please enter a valid email address.');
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
   Staff page (Index.html?page=admin). Every call checks the passcode on the server.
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
    status: r[8] === 'Confirmed' ? 'Reserved' : (STATUSES.indexOf(r[8]) >= 0 ? r[8] : 'New'),
    promo: String(r[9] || ''),
    promoId: String(r[10] || ''),
    program: String(r[11] || ''),
    programId: String(r[12] || ''),
    email: String(r[13] || ''),
    branch: String(r[14] || ''),
    hasProof: !!r[16],
    facebook: String(r[17] || ''),
    notes: String(r[18] || '')
  })).filter(r => r.student);

  const uses = {};
  registrations.forEach(r => uses[r.linkId] = (uses[r.linkId] || 0) + 1);
  const links = readLinks_().map(l => ({
    id: l.id, label: l.label, maxUses: l.maxUses, active: l.active,
    created: fmt(l.created, 'yyyy-MM-dd'),
    uses: uses[l.id] || 0,
    url: base + '?r=' + l.id
  }));

  const promoUses = {};
  registrations.forEach(r => { if (r.promoId) promoUses[r.promoId] = (promoUses[r.promoId] || 0) + 1; });
  const promos = readPromos_().map(p => ({
    id: p.id, name: p.name, details: p.details, linkId: p.linkId, active: p.active,
    start: p.start, end: p.end, uses: promoUses[p.id] || 0
  }));

  const programUses = {};
  registrations.forEach(r => { if (r.programId) programUses[r.programId] = (programUses[r.programId] || 0) + 1; });
  const programs = readPrograms_().map(g => ({
    id: g.id, name: g.name, description: g.description, active: g.active, uses: programUses[g.id] || 0
  }));

  return {
    registrations: registrations.reverse(),     // newest first
    links: links.reverse(),
    promos: promos.reverse(),
    programs: programs,
    settings: getSettings_(),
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
  setCell_(getLinkSheet_(), id, 5, !!active, 'Link not found.');
  return adminGetData(pass);
}

/** Create (no p.id) or update a promo. p = { id, name, details, start, end, linkId } with dates as yyyy-MM-dd. */
function adminSavePromo(pass, p) {
  checkPass_(pass);
  p = p || {};
  const name = noFormula_(String(p.name || '').trim().replace(/\s+/g, ' ').slice(0, 60));
  const details = noFormula_(String(p.details || '').trim().replace(/\s+/g, ' ').slice(0, 160));
  if (name.length < 2) throw new Error('Please give the promo a name, e.g. "Early Bird".');
  const start = parseYmd_(p.start), end = parseYmd_(p.end);
  if (!start || !end) throw new Error('Please set a start date and an end date.');
  if (end < start) throw new Error('The end date must be on or after the start date.');
  const linkId = String(p.linkId || '');
  if (linkId && !readLinks_().some(l => l.id === linkId)) throw new Error('That link no longer exists.');

  const sheet = getPromoSheet_();
  if (p.id) {
    const row = findRow_(sheet, p.id);
    if (!row) throw new Error('Promo not found. Please refresh.');
    sheet.getRange(row, 2, 1, 5).setValues([[name, details, start, end, linkId]]);
  } else {
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    sheet.appendRow([id, name, details, start, end, linkId, true]);
  }
  return adminGetData(pass);
}

/** Create (no g.id) or update a program. g = { id, name, description } */
function adminSaveProgram(pass, g) {
  checkPass_(pass);
  g = g || {};
  const name = noFormula_(String(g.name || '').trim().replace(/\s+/g, ' ').slice(0, 60));
  const description = noFormula_(String(g.description || '').trim().replace(/\s+/g, ' ').slice(0, 200));
  if (name.length < 2) throw new Error('Please give the program a name, e.g. "Nursery".');
  const sheet = getProgramSheet_();
  if (g.id) {
    const row = findRow_(sheet, g.id);
    if (!row) throw new Error('Program not found. Please refresh.');
    sheet.getRange(row, 2, 1, 2).setValues([[name, description]]);
  } else {
    sheet.appendRow([Utilities.getUuid().replace(/-/g, '').slice(0, 10), name, description, true]);
  }
  return adminGetData(pass);
}

/** Show or hide a program on the parent form. */
function adminSetProgramActive(pass, id, active) {
  checkPass_(pass);
  setCell_(getProgramSheet_(), id, 4, !!active, 'Program not found.');
  return adminGetData(pass);
}

function adminSetPromoActive(pass, id, active) {
  checkPass_(pass);
  setCell_(getPromoSheet_(), id, 7, !!active, 'Promo not found.');
  return adminGetData(pass);
}

/* =====================================================================
   Promos
   ===================================================================== */

/** The promo running today for this link (link-specific promos win, then the one ending soonest). */
function currentPromo_(linkId) {
  const today = ymd_(new Date());
  return readPromos_()
    .filter(p => p.active && p.start <= today && today <= p.end && (!p.linkId || p.linkId === linkId))
    .sort((a, b) => (b.linkId ? 1 : 0) - (a.linkId ? 1 : 0) || (a.end < b.end ? -1 : a.end > b.end ? 1 : 0))[0] || null;
}

function promoForPage_(p) {
  if (!p) return null;
  const end = parseYmd_(p.end);
  return {
    name: p.name,
    details: p.details,
    endText: Utilities.formatDate(end, Session.getScriptTimeZone(), 'MMMM d, yyyy')
  };
}

function readPrograms_() {
  const sheet = getProgramSheet_();
  const n = sheet.getLastRow() - 1;
  if (n < 1) return [];
  return sheet.getRange(2, 1, n, PROGRAM_HEADERS.length).getValues()
    .filter(r => r[0])
    .map(r => ({
      id: String(r[0]), name: String(r[1]), description: String(r[2] || ''),
      active: r[3] === true || String(r[3]).toUpperCase() === 'TRUE'
    }));
}

function readPromos_() {
  const sheet = getPromoSheet_();
  const n = sheet.getLastRow() - 1;
  if (n < 1) return [];
  return sheet.getRange(2, 1, n, PROMO_HEADERS.length).getValues()
    .filter(r => r[0])
    .map(r => ({
      id: String(r[0]), name: String(r[1]), details: String(r[2] || ''),
      start: ymd_(r[3]), end: ymd_(r[4]), linkId: String(r[5] || ''),
      active: r[6] === true || String(r[6]).toUpperCase() === 'TRUE'
    }))
    .filter(p => p.start && p.end);
}

function ymd_(d) {
  return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
}

function parseYmd_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return d.getMonth() === Number(m[2]) - 1 ? d : null;
}

/** Change a registration's status and/or branch. changes = { status, branch } */
function adminUpdateRegistration(pass, row, stamp, changes) {
  checkPass_(pass);
  changes = changes || {};
  return withLock_(() => {
    const sheet = getRegSheet_();
    row = regRow_(sheet, row, stamp);
    if (changes.status != null) {
      if (STATUSES.indexOf(changes.status) < 0) throw new Error('Unknown status.');
      sheet.getRange(row, COL.status).setValue(changes.status);
    }
    if (changes.branch != null) {
      const branch = String(changes.branch);
      if (branch && getSettings_().branches.indexOf(branch) < 0) throw new Error('Unknown branch.');
      sheet.getRange(row, COL.branch).setValue(branch);
    }
    return { ok: true };
  });
}

/**
 * Edit the student and parent details of a registration. d holds only the fields that changed:
 * { studentName, birthday (yyyy-MM-dd), address, programId, parentName, contact, email, facebook, notes }
 */
function adminEditRegistration(pass, row, stamp, d) {
  checkPass_(pass);
  const cells = editedCells_(d || {});       // checks everything before anything is written
  withLock_(() => {
    const sheet = getRegSheet_();
    row = regRow_(sheet, row, stamp);
    cells.forEach(c => sheet.getRange(row, c[0]).setValue(c[1]));
  });
  return adminGetData(pass);
}

/** Validates edited details and returns them as [column, value] pairs. */
function editedCells_(d) {
  const line = (v, max) => String(v).trim().replace(/\s+/g, ' ').slice(0, max);
  const text = v => v ? "'" + v : '';        // always plain text: never a formula, number or date
  const cells = [];

  if (d.studentName != null) {
    const v = line(d.studentName, 120);
    if (v.length < 2) throw new Error("Please enter the student's full name.");
    cells.push([COL.student, text(v)]);
  }
  if (d.birthday != null) {
    const v = parseYmd_(d.birthday);
    if (!v || v > new Date() || Number(String(d.birthday).slice(0, 4)) < 1900) {
      throw new Error('Please enter a valid birthday (not in the future).');
    }
    cells.push([COL.birthday, v]);
  }
  if (d.address != null) {
    const v = String(d.address).trim().slice(0, 400);
    if (v.length < 5) throw new Error('Please enter a complete address.');
    cells.push([COL.address, text(v)]);
  }
  if (d.programId != null) {
    const id = String(d.programId);
    const program = readPrograms_().filter(g => g.id === id)[0];
    if (id && !program) throw new Error('That program no longer exists. Please refresh.');
    cells.push([COL.program, program ? text(program.name) : ''], [COL.programId, text(id)]);
  }
  if (d.parentName != null) {
    const v = line(d.parentName, 120);
    if (v.length < 2) throw new Error("Please enter the parent/guardian's name.");
    cells.push([COL.parent, text(v)]);
  }
  if (d.contact != null) {
    const v = line(d.contact, 30), digits = v.replace(/\D/g, '');
    if (!/^[+(\d][\d\s()-]*$/.test(v) || digits.length < 7 || digits.length > 15) {
      throw new Error('Please enter a valid contact number.');
    }
    cells.push([COL.contact, text(v)]);
  }
  if (d.email != null) {
    const v = line(d.email, 200).toLowerCase();
    if (v.length > 120 || !/^[^\s@"'<>]+@[^\s@"'<>]+\.[a-z]{2,}$/.test(v)) {
      throw new Error('Please enter a valid email address.');
    }
    cells.push([COL.email, text(v)]);
  }
  if (d.facebook != null) cells.push([COL.facebook, text(line(d.facebook, 200))]);
  if (d.notes != null) cells.push([COL.notes, text(String(d.notes).trim().slice(0, 1000))]);
  return cells;
}

/** Deletes a registration for good. Only works while its status is Cancelled. */
function adminDeleteRegistration(pass, row, stamp) {
  checkPass_(pass);
  const proofId = withLock_(() => {
    const sheet = getRegSheet_();
    row = regRow_(sheet, row, stamp);
    if (sheet.getRange(row, COL.status).getValue() !== 'Cancelled') {
      throw new Error('Only cancelled registrations can be deleted. Please refresh.');
    }
    const id = String(sheet.getRange(row, COL.proofId).getValue() || '');
    // Google Sheets refuses to delete the last row under the header.
    if (sheet.getMaxRows() <= 2) sheet.insertRowAfter(sheet.getMaxRows());
    sheet.deleteRow(row);
    return id;
  });
  if (proofId) { try { DriveApp.getFileById(proofId).setTrashed(true); } catch (e) {} }
  return adminGetData(pass);
}

/** Runs fn while no one else can change the sheet, so a deleted row can't shift another change onto the wrong student. */
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/** Returns the proof-of-payment photo of one registration as a data URL (or null). */
function adminGetProof(pass, row, stamp) {
  checkPass_(pass);
  const sheet = getRegSheet_();
  row = regRow_(sheet, row, stamp);
  const id = String(sheet.getRange(row, COL.proofId).getValue() || '');
  if (!id) return null;
  try {
    const file = DriveApp.getFileById(id);
    const blob = file.getBlob();
    return {
      dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()),
      url: file.getUrl(),
      name: file.getName()
    };
  } catch (e) {
    return { missing: true };
  }
}

/** Saves a proof-of-payment photo (base64 JPEG/PNG) to Drive and links it to the registration. */
function adminUploadProof(pass, row, stamp, base64, mime) {
  checkPass_(pass);
  mime = String(mime || '');
  if (!/^image\/(jpeg|png|webp)$/.test(mime)) throw new Error('Please upload a photo (JPG or PNG).');
  base64 = String(base64 || '');
  if (base64.length > 10 * 1024 * 1024) throw new Error('The photo is too large. Please use a smaller photo.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getRegSheet_();
    row = regRow_(sheet, row, stamp);
    const student = String(sheet.getRange(row, 2).getValue()).replace(/^'/, '').replace(/[\\/:*?"<>|]/g, '').slice(0, 60);
    const date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const ext = mime === 'image/png' ? 'png' : mime === 'image/webp' ? 'webp' : 'jpg';
    const file = getProofFolder_().createFile(
      Utilities.newBlob(Utilities.base64Decode(base64), mime, student + ' - proof of payment ' + date + '.' + ext));

    const oldId = String(sheet.getRange(row, COL.proofId).getValue() || '');
    sheet.getRange(row, COL.proofUrl, 1, 2).setValues([[file.getUrl(), file.getId()]]);
    if (oldId) { try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) {} }
  } finally {
    lock.releaseLock();
  }
  return adminGetProof(pass, row, stamp);
}

function adminRemoveProof(pass, row, stamp) {
  checkPass_(pass);
  const id = withLock_(() => {
    const sheet = getRegSheet_();
    row = regRow_(sheet, row, stamp);
    const oldId = String(sheet.getRange(row, COL.proofId).getValue() || '');
    sheet.getRange(row, COL.proofUrl, 1, 2).clearContent();
    return oldId;
  });
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
  return { ok: true };
}

/** Checks that row still holds the registration the staff page loaded (by its timestamp). */
function regRow_(sheet, row, stamp) {
  row = Number(row);
  if (!(row >= 2 && row <= sheet.getLastRow())) throw new Error('Registration not found. Please refresh.');
  const ts = sheet.getRange(row, 1).getValue();
  if (!(ts instanceof Date) || ts.getTime() !== Number(stamp)) {
    throw new Error('The sheet has changed since you loaded it. Please refresh.');
  }
  return row;
}

function getProofFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PROOF_FOLDER_ID');
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }
  const folder = DriveApp.createFolder(PROOF_FOLDER);
  props.setProperty('PROOF_FOLDER_ID', folder.getId());
  return folder;
}

function adminSaveSettings(pass, st) {
  checkPass_(pass);
  st = st || {};
  const note = String(st.paymentNote || '').trim().slice(0, 400);
  const url = String(st.messageUrl || '').trim().slice(0, 300);
  if (url && !/^https?:\/\/[^\s"'<>]+$/i.test(url)) {
    throw new Error('The "Message us" link must start with https:// (for example https://m.me/YourPage).');
  }
  const branches = [];
  (Array.isArray(st.branches) ? st.branches : []).forEach(b => {
    b = noFormula_(String(b || '').trim().replace(/\s+/g, ' ').slice(0, 40));
    if (b && branches.indexOf(b) < 0) branches.push(b);
  });
  if (branches.length > 30) throw new Error('Please list at most 30 branches.');
  PropertiesService.getScriptProperties().setProperty('SETTINGS',
    JSON.stringify({ paymentNote: note, messageUrl: url, branches: branches }));
  return adminGetData(pass);
}

function getSettings_() {
  let saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty('SETTINGS') || '{}'); } catch (e) {}
  return {
    paymentNote: saved.paymentNote != null ? String(saved.paymentNote) : DEFAULT_SETTINGS.paymentNote,
    messageUrl: saved.messageUrl != null ? String(saved.messageUrl) : DEFAULT_SETTINGS.messageUrl,
    branches: Array.isArray(saved.branches) ? saved.branches.map(String) : DEFAULT_SETTINGS.branches.slice()
  };
}

/** Tells the staff page whether a passcode still has to be created. */
function adminStatus() {
  return { needsSetup: !PropertiesService.getScriptProperties().getProperty('ADMIN_PASSCODE') };
}

/** First-time setup: only works while no passcode exists. */
function adminSetupPasscode(newPass) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('ADMIN_PASSCODE')) throw new Error('A passcode is already set. Please log in.');
    props.setProperty('ADMIN_PASSCODE', checkNewPass_(newPass));
  } finally {
    lock.releaseLock();
  }
  return adminGetData(newPass);
}

function adminChangePasscode(pass, newPass) {
  checkPass_(pass);
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASSCODE', checkNewPass_(newPass));
  return { ok: true };
}

function checkNewPass_(p) {
  p = String(p || '');
  if (p.length < 6) throw new Error('The passcode must be at least 6 characters.');
  if (p.length > 64) throw new Error('The passcode is too long.');
  return p;
}

function checkPass_(pass) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('admin_fails') || 0);
  if (fails >= 10) throw new Error('Too many wrong passcodes. Please try again in 15 minutes.');
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSCODE');
  if (!real) throw new Error('No staff passcode yet. Reload this page to create one.');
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

function getProgramSheet_() {
  const isNew = !getSpreadsheet_().getSheetByName(PROGRAM_SHEET);
  const sheet = ensureSheet_(PROGRAM_SHEET, PROGRAM_HEADERS, '#F96419');
  if (isNew) {
    // Starter programs so the dropdown shows right away. Edit or hide them in the staff page > Programs.
    const id = () => Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    sheet.getRange(2, 1, DEFAULT_PROGRAMS.length, 4)
      .setValues(DEFAULT_PROGRAMS.map(g => [id(), g[0], g[1], true]));
  }
  return sheet;
}

function getPromoSheet_() {
  const sheet = ensureSheet_(PROMO_SHEET, PROMO_HEADERS, '#1F2A44');
  sheet.getRange('D:E').setNumberFormat('mmm d, yyyy');
  return sheet;
}

/** Row number (1-based) of the row whose first cell is id, or 0. */
function findRow_(sheet, id) {
  const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 1;
  return 0;
}

function setCell_(sheet, id, col, value, notFound) {
  const row = findRow_(sheet, id);
  if (!row) throw new Error(notFound);
  sheet.getRange(row, col).setValue(value);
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

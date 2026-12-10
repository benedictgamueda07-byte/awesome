/**
 * UpKidz — Online Student Registration (Google Apps Script web app)
 *
 * Setup:
 *  1. Open a Google Sheet > Extensions > Apps Script.
 *  2. Paste this file into Code.gs and create an HTML file named "Index" with Index.html.
 *  3. Deploy > New deployment > Web app
 *       Execute as: Me   ·   Who has access: Anyone (or Anyone with Google account)
 *  4. Share the web app URL with parents.
 *
 * Submissions are added to the "Registrations" tab (created automatically).
 * To use a different spreadsheet, put its ID in SHEET_ID.
 */

const SHEET_ID = '';                 // leave blank when the script is bound to the sheet
const SHEET_NAME = 'Registrations';
const HEADERS = [
  'Timestamp', 'Reference No.',
  'Student Full Name', 'Birthday', 'Address',
  'Parent/Guardian Name', 'Contact Number'
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('UpKidz · Student Registration')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Called from the page with google.script.run.submitRegistration(data). */
function submitRegistration(data) {
  const clean = validate_(data);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_();
    const ref = makeReference_(sheet);
    sheet.appendRow([
      new Date(),
      ref,
      clean.studentName,
      clean.birthday,
      clean.address,
      clean.parentName,
      "'" + clean.contact          // keep leading zeros / "+" as text
    ]);
    return { ok: true, reference: ref };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- helpers ---------- */

function validate_(d) {
  if (!d || typeof d !== 'object') throw new Error('No form data received.');
  const s = v => String(v == null ? '' : v).trim().replace(/\s+/g, ' ');

  const out = {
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

  // Stop values from being read as spreadsheet formulas.
  ['studentName', 'address', 'parentName'].forEach(k => {
    if (/^[=+\-@]/.test(out[k])) out[k] = "'" + out[k];
  });
  return out;
}

function getSheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setBackground('#F96419').setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sheet.getRange('D:D').setNumberFormat('mmm d, yyyy');
  }
  return sheet;
}

function makeReference_(sheet) {
  const year = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  const n = Math.max(sheet.getLastRow(), 1);   // header row counts as 1, so first entry = 0001
  return 'UK-' + year + '-' + String(n).padStart(4, '0');
}

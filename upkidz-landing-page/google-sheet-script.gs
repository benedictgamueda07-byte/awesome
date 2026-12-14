/**
 * UpKidz enrollment form -> Google Sheet
 *
 * 1. Create a new Google Sheet (e.g. "UpKidz Registrations").
 * 2. In the Sheet: Extensions > Apps Script. Delete what's there and paste this whole file.
 * 3. Click Deploy > New deployment > type "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 * 4. Click Deploy, allow the permissions, and copy the "Web app URL".
 * 5. Paste that URL into config.js as FORM_ENDPOINT.
 *
 * Every registration becomes a new row. Turn on email alerts in the Sheet:
 * Tools > Notification settings > "Any changes are made" > "Email - right away".
 */
const COLUMNS = [
  'submitted_at', 'student_name', 'birthday', 'age', 'branch', 'program', 'home_address',
  'parent_name', 'phone', 'email',
  'consent', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'fbclid'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(['received'].concat(COLUMNS));
    const p = e.parameter || {};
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

// Opening the link in a browser shows this instead of an error
function doGet() {
  return ContentService.createTextOutput('UpKidz registration form is connected.');
}

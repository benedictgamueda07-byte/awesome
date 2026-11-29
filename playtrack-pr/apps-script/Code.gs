/**
 * UpKidz PlayTrack – Progress Reports (Google Apps Script backend)
 *
 * The website is served from this script, and all data is stored in the
 * Google Sheet this script is attached to (one tab per table).
 * Each row = one record. Column "Data" (hidden) holds the full record;
 * the other columns are a readable copy so the Academic Head can browse the Sheet.
 * Please edit data through the website, not directly in the Sheet.
 *
 * @OnlyCurrentDoc
 */

var TABLES = {
  Children:     ['Full name', 'Nickname', 'Pronoun', 'Birthdate', 'Program', 'Package start', 'Package end'],
  Months:       ['Label', 'Start', 'End'],
  Themes:       ['Month', 'Week', 'Theme', 'Goal',
                 'Prepared: Focus & Independence', 'Prepared: Social Confidence', 'Prepared: Communication and Language',
                 'Prepared: Curiosity and Discovery', 'Prepared: Body & Movement', 'Prepared: Thinking and Problem Solving', 'Try at Home'],
  Sessions:     ['Date', 'Theme'],
  Observations: ['Session date', 'Theme', 'Child', 'Attendance',
                 'Level: Focus & Independence', 'Level: Social Confidence', 'Level: Communication and Language',
                 'Level: Curiosity and Discovery', 'Level: Body & Movement', 'Level: Thinking and Problem Solving',
                 'Note: Focus & Independence', 'Note: Social Confidence', 'Note: Communication and Language',
                 'Note: Curiosity and Discovery', 'Note: Body & Movement', 'Note: Thinking and Problem Solving',
                 'Quick observations', "Child's words", 'Other notes'],
  Reports:      ['Child', 'Month', 'Status', 'Date reported', 'Areas of Strength', 'Comments/Suggestions'],
  Config:       []
};
var FIXED = ['ID', 'Updated', 'Updated by', 'Data']; // columns A–D
var MAX_CELL = 49000;

/** Serves the website. */
function doGet() {
  setup_();
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('PlayTrack Progress Reports')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Used by Index.html to include the other HTML files. */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/** Creates any missing tabs and header rows. Safe to run many times. */
function setup_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    var headers = FIXED.concat(TABLES[name]);
    var first = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    if (first.join('|') !== headers.join('|')) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#E0F6F9');
      sh.setFrozenRows(1);
      sh.hideColumns(4); // the Data column
    }
  });
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
}

/** Run this once from the editor (select "setup" ▶ Run) to create the tabs. */
function setup() { setup_(); }

/** Returns all data to the website. */
function getData() {
  setup_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var state = { children: [], months: [], themes: [], sessions: [], obs: {}, reports: {} };
  var hasConfig = false;
  Object.keys(TABLES).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    var last = sh.getLastRow();
    if (last < 2) return;
    var rows = sh.getRange(2, 1, last - 1, 4).getValues();
    rows.forEach(function (r) {
      var id = String(r[0]); if (!id || !r[3]) return;
      var data;
      try { data = JSON.parse(r[3]); } catch (e) { return; }
      if (name === 'Children') state.children.push(data);
      else if (name === 'Months') state.months.push(data);
      else if (name === 'Themes') state.themes.push(data);
      else if (name === 'Sessions') state.sessions.push(data);
      else if (name === 'Observations') {
        var p = id.split('|');
        state.obs[p[0]] = state.obs[p[0]] || {};
        state.obs[p[0]][p[1]] = data;
      } else if (name === 'Reports') state.reports[id] = data;
      else if (name === 'Config') { state[id] = data; hasConfig = true; }
    });
  });
  return JSON.stringify({ state: state, hasConfig: hasConfig, user: Session.getActiveUser().getEmail() });
}

/**
 * Saves changed records.
 * batch = { upserts: [{table, id, data (JSON string), view: [...]}], deletes: [{table, id}] }
 */
function saveChanges(batch) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var who = Session.getActiveUser().getEmail() || '';
    var now = new Date();
    var byTable = {};
    (batch.upserts || []).forEach(function (u) { (byTable[u.table] = byTable[u.table] || { up: [], del: [] }).up.push(u); });
    (batch.deletes || []).forEach(function (d) { (byTable[d.table] = byTable[d.table] || { up: [], del: [] }).del.push(d); });

    Object.keys(byTable).forEach(function (name) {
      if (!TABLES.hasOwnProperty(name)) throw new Error('Unknown table: ' + name);
      var sh = ss.getSheetByName(name);
      var width = FIXED.length + TABLES[name].length;
      var last = sh.getLastRow();
      var ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
      var rowOf = {};
      ids.forEach(function (id, i) { rowOf[id] = i + 2; });

      byTable[name].up.forEach(function (u) {
        if (u.data.length > MAX_CELL) throw new Error('A record is too large to save (' + name + '). Use a smaller photo or shorter text.');
        var view = (u.view || []).slice(0, TABLES[name].length).map(function (v) {
          v = v == null ? '' : String(v);
          if (/^[=+\-@]/.test(v)) v = "'" + v;   // never let text become a formula
          return v.length > MAX_CELL ? v.slice(0, MAX_CELL) : v;
        });
        while (view.length < TABLES[name].length) view.push('');
        var row = [u.id, now, who, u.data].concat(view);
        if (rowOf[u.id]) {
          sh.getRange(rowOf[u.id], 1, 1, width).setValues([row]);
        } else {
          sh.appendRow(row);
          rowOf[u.id] = sh.getLastRow();
        }
      });

      // delete from the bottom up so row numbers stay valid
      byTable[name].del.map(function (d) { return rowOf[d.id]; })
        .filter(function (r) { return r; })
        .sort(function (a, b) { return b - a; })
        .forEach(function (r) { sh.deleteRow(r); });
    });
    return true;
  } finally {
    lock.releaseLock();
  }
}

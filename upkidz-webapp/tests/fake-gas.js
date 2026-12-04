// Minimal in-memory stand-ins for the Apps Script services used by Code.gs.
(function (root) {
  function colToNum(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }
  function Range(sheet, r, c, nr, nc) { this.s = sheet; this.r = r; this.c = c; this.nr = nr || 1; this.nc = nc || 1; }
  Range.prototype.getValues = function () {
    var out = [];
    for (var i = 0; i < this.nr; i++) {
      var row = [];
      for (var j = 0; j < this.nc; j++) {
        var v = (this.s.data[this.r - 1 + i] || [])[this.c - 1 + j];
        row.push(v === undefined || v === null ? '' : v);
      }
      out.push(row);
    }
    return out;
  };
  Range.prototype.getValue = function () { return this.getValues()[0][0]; };
  Range.prototype.setValues = function (vals) {
    if (vals.length !== this.nr || vals[0].length !== this.nc) throw new Error('setValues size mismatch ' + vals.length + 'x' + vals[0].length + ' vs ' + this.nr + 'x' + this.nc);
    for (var i = 0; i < this.nr; i++) {
      var rr = this.r - 1 + i;
      while (this.s.data.length <= rr) this.s.data.push([]);
      for (var j = 0; j < this.nc; j++) this.s.data[rr][this.c - 1 + j] = vals[i][j];
    }
    return this;
  };
  Range.prototype.setValue = function (v) { return this.setValues([[v]]); };
  Range.prototype.clearContent = function () { var b = []; for (var i = 0; i < this.nr; i++) { b.push([]); for (var j = 0; j < this.nc; j++) b[i].push(''); } return this.setValues(b); };
  ['setFontWeight', 'setBackground', 'setFontColor', 'setNumberFormat'].forEach(function (k) {
    Range.prototype[k] = function () { return this; };
  });
  function Sheet(name) { this.name = name; this.data = []; }
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.getRange = function (a, b, c, d) {
    if (typeof a === 'string') { var m = /^([A-Z]+)(\d+)$/.exec(a); return new Range(this, +m[2], colToNum(m[1]), 1, 1); }
    return new Range(this, a, b, c, d);
  };
  Sheet.prototype.getLastRow = function () {
    for (var i = this.data.length - 1; i >= 0; i--) {
      if ((this.data[i] || []).some(function (v) { return v !== '' && v !== undefined && v !== null; })) return i + 1;
    }
    return 0;
  };
  Sheet.prototype.getLastColumn = function () {
    var mx = 0;
    this.data.forEach(function (r) { for (var j = (r || []).length - 1; j >= 0; j--) if (r[j] !== '' && r[j] !== undefined && r[j] !== null) { mx = Math.max(mx, j + 1); break; } });
    return mx;
  };
  Sheet.prototype.appendRow = function (row) { var r = this.getLastRow(); this.getRange(r + 1, 1, 1, row.length).setValues([row]); };
  Sheet.prototype.setFrozenRows = function () { };
  Sheet.prototype.deleteRow = function (r) { this.data.splice(r - 1, 1); };
  function Spreadsheet() { this.sheets = {}; }
  Spreadsheet.prototype.getSheetByName = function (n) { return this.sheets[n] || null; };
  Spreadsheet.prototype.insertSheet = function (n) { this.sheets[n] = new Sheet(n); return this.sheets[n]; };
  Spreadsheet.prototype.getId = function () { return 'fake-id'; };
  Spreadsheet.prototype.getUrl = function () { return 'https://docs.google.com/spreadsheets/d/fake-id'; };
  Spreadsheet.prototype.getOwner = function () { return root.__sheetOwner === null ? null : { getEmail: function () { return root.__sheetOwner || root.__ownerEmail; } }; };
  Spreadsheet.prototype.getEditors = function () { return (root.__editors || []).map(function (e) { return { getEmail: function () { return e; } }; }); };
  Spreadsheet.prototype.addEditor = function (e) { (root.__editors = root.__editors || []).push(e); return this; };
  Spreadsheet.prototype.removeEditor = function (e) { root.__editors = (root.__editors || []).filter(function (x) { return x !== e; }); return this; };
  var SS = new Spreadsheet();
  root.__fakeSpreadsheet = SS;
  root.__standalone = false;          // true = script not attached to a sheet
  root.__created = 0;
  root.SpreadsheetApp = { flush: function () { }, getActiveSpreadsheet: function () { return root.__standalone ? null : SS; }, openById: function () { return SS; },
    create: function () { root.__created++; return SS; },
    getUi: function () { return { alert: function (m) { root.__lastAlert = m; },
      createMenu: function () { var o = { addItem: function () { return o; }, addSeparator: function () { return o; }, addToUi: function () { } }; return o; } }; } };
  root.LockService = { getScriptLock: function () { return { waitLock: function () { if (root.__lockBusy) throw new Error('Lock timeout'); }, tryLock: function () { return !root.__lockBusy; }, releaseLock: function () { } }; } };
  var props = {};
  root.PropertiesService = { getScriptProperties: function () { return { getProperty: function (k) { return props[k]; }, setProperty: function (k, v) { props[k] = v; }, deleteProperty: function (k) { delete props[k]; } }; } };
  root.__activeEmail = 'owner@example.com';   // visitor
  root.__ownerEmail = 'owner@example.com';    // account that deployed the web app
  root.Session = { getActiveUser: function () { return { getEmail: function () { return root.__activeEmail; } }; },
    getEffectiveUser: function () { return { getEmail: function () { return root.__ownerEmail; } }; },
    getScriptTimeZone: function () { return 'Asia/Manila'; } };
  root.Logger = { log: function () { } };
  root.Utilities = { formatDate: function (d) { return d.toISOString().slice(0, 10); } };
  root.HtmlService = { createTemplateFromFile: function () { return { evaluate: function () { var o = { setTitle: function () { return o; }, addMetaTag: function () { return o; }, setFaviconUrl: function () { return o; } }; return o; } }; },
    createHtmlOutputFromFile: function () { var o = { getContent: function () { return ''; }, setTitle: function () { return o; }, addMetaTag: function () { return o; } }; return o; } };
})(typeof globalThis !== 'undefined' ? globalThis : this);

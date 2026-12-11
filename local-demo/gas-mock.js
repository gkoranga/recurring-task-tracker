/**
 * Minimal in-memory emulation of the Google Apps Script services used by Code.gs
 * (SpreadsheetApp, MailApp, FormApp, ScriptApp, PropertiesService, LockService,
 * Session, Utilities, HtmlService). It lets the real, unmodified Code.gs run locally.
 */
'use strict';
const crypto = require('crypto');

const MAX_ROWS = 400, MAX_COLS = 26;

function colToNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function numToCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function isDate(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function cloneVal(v) {
  if (isDate(v)) return new Date(v.getTime());
  if (typeof v === 'string' && v.startsWith("'")) return v.slice(1); // Sheets strips the leading apostrophe
  return v === undefined || v === null ? '' : v;
}

class Cell {
  constructor() { this.v = ''; this.bg = null; this.bold = false; this.size = null; this.color = null; this.fmt = null;
    this.checkbox = false; this.list = null; this.note = ''; this.wrap = false; }
}

class Sheet {
  constructor(ss, name) {
    this.ss = ss; this.name = name; this.cells = {}; this.colWidths = {}; this.rowHeights = {}; this.merges = [];
    this.frozenRows = 0;
  }
  cell(r, c) { const k = r + ',' + c; return this.cells[k] || (this.cells[k] = new Cell()); }
  peek(r, c) { return this.cells[r + ',' + c]; }
  getName() { return this.name; }
  getMaxRows() { return MAX_ROWS; }
  getMaxColumns() { return MAX_COLS; }
  getLastRow() { let m = 0; for (const k in this.cells) { const c = this.cells[k]; if (c.v !== '' && c.v !== null) m = Math.max(m, +k.split(',')[0]); } return m; }
  getLastColumn() { let m = 0; for (const k in this.cells) { const c = this.cells[k]; if (c.v !== '' && c.v !== null) m = Math.max(m, +k.split(',')[1]); } return m; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const [s, e] = a.split(':');
      const p = x => { const m = x.match(/^([A-Z]+)(\d*)$/i); return [m[2] ? +m[2] : null, colToNum(m[1])]; };
      const [r1, c1] = p(s);
      if (!e) return new Range(this, r1, c1, 1, 1);
      let [r2, c2] = p(e); if (r2 === null) r2 = MAX_ROWS;
      return new Range(this, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
    }
    return new Range(this, a, b, c || 1, d || 1);
  }
  appendRow(vals) { const r = this.getLastRow() + 1; vals.forEach((v, i) => { this.cell(r, i + 1).v = cloneVal(v); }); return this; }
  clear() { this.cells = {}; this.merges = []; return this; }
  setFrozenRows(n) { this.frozenRows = n; }
  setColumnWidth(c, w) { this.colWidths[c] = w; return this; }
  setRowHeight(r, h) { this.rowHeights[r] = h; return this; }
  autoResizeColumns() { return this; }
}

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  each(fn) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) fn(this.sh.cell(this.r + i, this.c + j), i, j); return this; }
  eachExisting(fn) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) { const x = this.sh.peek(this.r + i, this.c + j); if (x) fn(x, i, j); } return this; }
  getSheet() { return this.sh; }
  getRow() { return this.r; } getColumn() { return this.c; } getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
  getA1Notation() { return numToCol(this.c) + this.r + (this.nr * this.nc > 1 ? ':' + numToCol(this.c + this.nc - 1) + (this.r + this.nr - 1) : ''); }
  getValues() { const out = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) { const x = this.sh.peek(this.r + i, this.c + j); row.push(x ? cloneVal(x.v) : ''); } out.push(row); } return out; }
  getValue() { return this.getValues()[0][0]; }
  setValues(v) {
    if (v.length !== this.nr || v[0].length !== this.nc) throw new Error('setValues dimension mismatch ' + this.getA1Notation() + ' got ' + v.length + 'x' + v[0].length);
    return this.each((c, i, j) => { c.v = cloneVal(v[i][j]); });
  }
  setValue(v) { return this.each(c => { c.v = cloneVal(v); }); }
  clearContent() { return this.eachExisting(c => { c.v = ''; }); }
  clearDataValidations() { return this.eachExisting(c => { c.checkbox = false; c.list = null; }); }
  insertCheckboxes() { return this.each(c => { c.checkbox = true; if (c.v === '') c.v = false; }); }
  setDataValidation(rule) { return this.each(c => { if (rule && rule.list) c.list = rule.list; }); }
  setBackground(col) { return this.each(c => { c.bg = col; }); }
  setBackgrounds(a) { return this.each((c, i, j) => { c.bg = a[i][j]; }); }
  setFontWeight(w) { return this.each(c => { c.bold = w === 'bold'; }); }
  setFontSize(s) { return this.each(c => { c.size = s; }); }
  setFontColor(col) { return this.each(c => { c.color = col; }); }
  setNumberFormat(f) { return this.each(c => { c.fmt = f; }); }
  setWrap(w) { return this.each(c => { c.wrap = w; }); }
  setNote(n) { this.sh.cell(this.r, this.c).note = n; return this; }
  setVerticalAlignment() { return this; }
  merge() { this.sh.merges.push({ r: this.r, c: this.c, nr: this.nr, nc: this.nc }); return this; }
}

class Spreadsheet {
  constructor() { this.sheets = [new Sheet(this, 'Sheet1')]; this.toasts = []; this.tz = 'Asia/Kolkata'; }
  getId() { return 'local-demo-spreadsheet'; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/local-demo-spreadsheet/edit'; }
  getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
  getSheets() { return this.sheets.slice(); }
  insertSheet(n, i) { const s = new Sheet(this, n); this.sheets.splice(i === undefined ? this.sheets.length : i, 0, s); return s; }
  deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); }
  setSpreadsheetTimeZone(tz) { this.tz = tz; }
  toast(msg) { this.toasts.push(msg); }
}

function chain(obj) { return new Proxy(obj, { get: (t, k) => (k in t ? t[k] : () => chain(t)) }); }

function createServices(clock, log, opts = {}) {
  const ss = new Spreadsheet();
  const props = {};
  const triggers = [];
  const mailbox = [];
  const forms = [];
  const uiAlerts = [];

  const ui = {
    createMenu: () => chain({ addToUi() { } }),
    alert: (m, buttons) => { uiAlerts.push(m); return buttons ? 'YES' : 'OK'; },
    ButtonSet: { YES_NO: 'YES_NO' }, Button: { YES: 'YES', NO: 'NO' }
  };

  const validation = () => {
    const rule = {};
    const b = {
      requireValueInList(l) { rule.list = l; return b; },
      requireValueInRange(r) { rule.list = r.getValues().map(x => x[0]).filter(String); rule.range = r; return b; },
      setAllowInvalid() { return b; }, build() { return rule; }
    };
    return b;
  };

  const SpreadsheetApp = {
    getActiveSpreadsheet: () => (opts.standalone && !ss.created ? null : (opts.standalone ? null : ss)),
    openById: () => ss, create: () => { ss.created = true; return ss; }, getUi: () => ui, newDataValidation: validation
  };

  const triggerBuilder = (fn) => {
    const t = { fn, kind: '' };
    const b = {
      forSpreadsheet() { t.kind = 'spreadsheet'; return b; }, onEdit() { t.kind += ':onEdit'; return b; }, onOpen() { t.kind += ':onOpen'; return b; },
      timeBased() { t.kind = 'time'; return b; }, everyHours(h) { t.kind += ':every ' + h + 'h'; return b; },
      forForm() { t.kind = 'form'; return b; }, onFormSubmit() { t.kind += ':onFormSubmit'; return b; },
      create() { const tr = { getHandlerFunction: () => fn, kind: t.kind }; triggers.push(tr); return tr; }
    };
    return b;
  };

  const ScriptApp = {
    getProjectTriggers: () => triggers.slice(),
    deleteTrigger: (t) => { const i = triggers.indexOf(t); if (i >= 0) triggers.splice(i, 1); },
    newTrigger: triggerBuilder
  };

  const MailApp = { sendEmail(o) { mailbox.push(Object.assign({ at: clock.now() }, o)); log('📧 ' + o.subject + ' → ' + o.to); } };

  const FormApp = {
    create(title) {
      const f = { title, items: [], id: 'form-' + (forms.length + 1) };
      const item = (type) => { const it = { type }; const b = chain({ setTitle(x) { it.title = x; return b; }, setChoiceValues(v) { it.choices = v; return b; } }); f.items.push(it); return b; };
      const api = chain({
        addListItem: () => item('list'), addParagraphTextItem: () => item('paragraph'),
        getPublishedUrl: () => 'https://docs.google.com/forms/d/e/LOCAL-DEMO-FORM/viewform', getId: () => f.id
      });
      forms.push(f);
      return api;
    }
  };

  const PropertiesService = { getScriptProperties: () => ({ getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = String(v); } }) };
  const LockService = { getScriptLock: () => ({ waitLock() { }, releaseLock() { } }) };
  const OWNER = 'demo.owner@gmail.com';
  const Session = {
    getScriptTimeZone: () => 'Asia/Kolkata',
    getActiveUser: () => ({ getEmail: () => OWNER }), getEffectiveUser: () => ({ getEmail: () => OWNER })
  };
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const p2 = n => String(n).padStart(2, '0');
  const Utilities = {
    formatDate(d, tz, f) { // process runs with TZ=Asia/Kolkata
      return f.replace(/yyyy|MMM|dd|HH|mm/g, t => ({ yyyy: d.getFullYear(), MMM: MON[d.getMonth()], dd: p2(d.getDate()), HH: p2(d.getHours()), mm: p2(d.getMinutes()) })[t]);
    },
    getUuid: () => crypto.randomUUID(),
    computeHmacSha256Signature: (v, k) => [...crypto.createHmac('sha256', k).update(v).digest()],
    base64EncodeWebSafe: b => Buffer.from(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_')
  };
  const HtmlService = { createHtmlOutput: h => ({ getContent: () => h }) };
  const Logger = { log: m => log('Logger: ' + m) };

  return { ss, props, triggers, mailbox, forms, uiAlerts,
    globals: { SpreadsheetApp, ScriptApp, MailApp, FormApp, PropertiesService, LockService, Session, Utilities, HtmlService, Logger } };
}

module.exports = { createServices, numToCol, isDate };

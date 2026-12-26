// A small in-memory imitation of the Google Apps Script spreadsheet API, just big enough to run
// apps_script/Code.gs unchanged. Unknown (cosmetic) methods are chainable no-ops.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

function nop(obj) {
  const proxy = new Proxy(obj, {
    get(t, p) {
      if (p in t) return t[p];
      if (typeof p === 'symbol' || p === 'then') return undefined;
      return () => proxy;
    },
  });
  return proxy;
}

class Protection {
  constructor(sheet, range) { this.sheet = sheet; this.range = range; this.desc = ''; this.editors = new Set(['owner@test']); this.removed = false; }
  setDescription(d) { this.desc = d; return this; }
  getDescription() { return this.desc; }
  addEditor(u) { this.editors.add(typeof u === 'string' ? u : u.getEmail()); return this; }
  addEditors(list) { list.forEach((e) => this.editors.add(e)); return this; }
  getEditors() { return [...this.editors].map((e) => ({ getEmail: () => e })); }
  removeEditors(list) { list.forEach((u) => this.editors.delete(typeof u === 'string' ? u : u.getEmail())); return this; }
  canDomainEdit() { return false; }
  setDomainEdit() { return this; }
  remove() { this.removed = true; this.sheet.protections = this.sheet.protections.filter((p) => p !== this); }
}

class Range {
  constructor(sheet, r, c, nr = 1, nc = 1) { Object.assign(this, { sheet, r, c, nr, nc }); this.self = nop(this); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(this.sheet.get(this.r + i, this.c + j)); out.push(row); }
    return out;
  }
  getValue() { return this.sheet.get(this.r, this.c); }
  setValues(v) {
    if (v.length !== this.nr || (v[0] || []).length !== this.nc) throw new Error(`setValues size mismatch: range ${this.nr}x${this.nc} vs data ${v.length}x${(v[0] || []).length}`);
    v.forEach((row, i) => row.forEach((x, j) => this.sheet.set(this.r + i, this.c + j, x)));
    return this.self;
  }
  setValue(x) { this.sheet.set(this.r, this.c, x); return this.self; }
  setNumberFormat(f) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sheet.formats.set(`${this.r + i},${this.c + j}`, f); return this.self; }
  setDataValidation(v) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sheet.validation.set(`${this.r + i},${this.c + j}`, v); return this.self; }
  protect() { const p = new Protection(this.sheet, this); this.sheet.protections.push(p); return p; }
}

class Sheet {
  constructor(ss, name) {
    this.ss = ss; this.name = name; this.cells = new Map(); this.maxRows = 1000; this.maxCols = 26;
    this.protections = []; this.formats = new Map(); this.validation = new Map(); this.frozen = 0; this.charts = [];
    this.self = nop(this);
  }
  get(r, c) { if (r < 1 || c < 1 || r > this.maxRows || c > this.maxCols) throw new Error(`out of grid ${r},${c}`); const v = this.cells.get(`${r},${c}`); return v === undefined ? '' : v; }
  set(r, c, v) { if (r < 1 || c < 1 || r > this.maxRows || c > this.maxCols) throw new Error(`out of grid ${r},${c}`); this.cells.set(`${r},${c}`, v); }
  getName() { return this.name; }
  getRange(r, c, nr = 1, nc = 1) {
    if (typeof r === 'string') {   // A1 notation: 'C4' or 'A1:B3'
      const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(r);
      const col = (L) => L.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
      if (!m) throw new Error('bad A1 range ' + r);
      const r1 = +m[2], c1 = col(m[1]), r2 = m[4] ? +m[4] : r1, c2 = m[3] ? col(m[3]) : c1;
      [r, c, nr, nc] = [r1, c1, r2 - r1 + 1, c2 - c1 + 1];
    }
    if (r + nr - 1 > this.maxRows || c + nc - 1 > this.maxCols) throw new Error('range outside grid'); return new Range(this, r, c, nr, nc).self; }
  getLastRow() { let m = 0; for (const [k, v] of this.cells) if (v !== '') m = Math.max(m, +k.split(',')[0]); return m; }
  getLastColumn() { let m = 0; for (const [k, v] of this.cells) if (v !== '') m = Math.max(m, +k.split(',')[1]); return m; }
  getMaxRows() { return this.maxRows; }
  getMaxColumns() { return this.maxCols; }
  insertRowsAfter(after, n) { if (after !== this.maxRows) throw new Error('fake: only appending rows supported'); this.maxRows += n; }
  setFrozenRows(n) { this.frozen = n; }
  getProtections(type) { return this.protections.filter((p) => (type === 'SHEET' ? p.sheetLevel : !p.sheetLevel)); }
  getCharts() { return this.charts; }
  removeChart(c) { this.charts = this.charts.filter((x) => x !== c); }
  insertChart(c) { this.charts.push(c); }
  protect() { const p = new Protection(this, { r: 1, c: 1, nr: this.maxRows, nc: this.maxCols, sheetLevel: true }); p.sheetLevel = true; this.protections.push(p); return p; }
  clear() { this.cells.clear(); this.formats.clear(); this.validation.clear(); return this.self; }
}

class Spreadsheet {
  constructor() { this.sheets = [new Sheet(this, 'Sheet1').self]; }
  getSheets() { return this.sheets.slice(); }
  getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
  insertSheet(n, idx) { if (this.getSheetByName(n)) throw new Error('duplicate sheet name ' + n); const s = new Sheet(this, n).self; if (idx === undefined) this.sheets.push(s); else this.sheets.splice(idx, 0, s); return s; }
  getName() { return 'MBU CPR'; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/FAKE/edit'; }
  getSpreadsheetTimeZone() { return 'Asia/Kolkata'; }
}

// Loads apps_script/Code.gs into an isolated context wired to a fake spreadsheet.
function loadCode(token = 'tok') {
  const ss = new Spreadsheet();
  const sandbox = {
    console,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => nop({ ButtonSet: { OK: 'OK', YES_NO: 'YES_NO', OK_CANCEL: 'OK_CANCEL' }, Button: { YES: 'YES', NO: 'NO', OK: 'OK', CANCEL: 'CANCEL' },
        alert() { sandbox.__alerts.push([...arguments].join(' | ')); return sandbox.__answer; },
        prompt() { sandbox.__alerts.push([...arguments].join(' | ')); return { getSelectedButton: () => sandbox.__promptButton, getResponseText: () => sandbox.__promptText }; } }),
      newDataValidation: () => nop({ requireCheckbox() { return this; }, build: () => ({ checkbox: true }) }),
      newConditionalFormatRule: () => nop({ build: () => ({}) }),
      ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' },
    },
    ContentService: {
      MimeType: { JSON: 'JSON' },
      createTextOutput: (s) => ({ getContent: () => s, setMimeType() { return this; } }),
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@test' }), getActiveUser: () => ({ getEmail: () => sandbox.__me }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (sandbox.__props.has(k) ? sandbox.__props.get(k) : null), setProperty: (k, v) => { sandbox.__props.set(k, v); } }) },
    UrlFetchApp: { fetch(url, opts) { sandbox.__fetches.push({ url, opts }); const r = sandbox.__ghReply(url, opts); return { getResponseCode: () => r.code, getContentText: () => r.text || '' }; } },
    Utilities: {   // only the calls Code.gs uses; ignores the zone (the test machine's zone is used)
      formatDate: (d, tz, fmt) => 'FMT(' + new Date(d).toISOString() + ')',
      parseDate(str, tz, fmt) {
        if (fmt !== 'yyyy-MM-dd HH:mm' || !tz) throw new Error('unexpected parseDate use');
        const m = /^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/.exec(str);
        if (!m) throw new Error('parseDate: bad input ' + str);
        return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
      },
    },
    __alerts: [], __answer: 'YES', __me: 'owner@test', __promptButton: 'OK', __promptText: '', __props: new Map(), __fetches: [], __ghReply: () => ({ code: 204 }),
  };
  const ctx = vm.createContext(sandbox);
  const code = fs.readFileSync(path.join(__dirname, '..', 'apps_script', 'Code.gs'), 'utf8')
    .replace("const TOKEN = 'change-me-to-a-long-random-string';", `const TOKEN = '${token}';`);
  vm.runInContext(code, ctx, { filename: 'Code.gs' });
  const call = (body) => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(body) } }).getContent());
  return { ss, ctx, call, run: (src) => vm.runInContext(src, ctx), sandbox };
}

module.exports = { loadCode, nop };

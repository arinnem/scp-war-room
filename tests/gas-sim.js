// Mô phỏng tối thiểu dịch vụ Google Apps Script để chạy Code.js/Setup.js trong Node.
// Đây là bộ giả lập MÔI TRƯỜNG (Sheets/Forms/Drive…), không giả lập mã cần kiểm thử.
const fs = require('fs');

/** Utilities.unzip mô phỏng: đọc zip (stored hoặc deflate) theo central directory. */
function unzipSim(bytes) {
  const zlib = require('zlib');
  const b = Buffer.from(bytes.map((x) => x & 255));
  let eocd = -1;
  for (let i = b.length - 22; i >= 0; i--) if (b.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('Invalid zip');
  const n = b.readUInt16LE(eocd + 10); let p = b.readUInt32LE(eocd + 16); const out = [];
  for (let k = 0; k < n; k++) {
    const method = b.readUInt16LE(p + 10), csize = b.readUInt32LE(p + 20), nlen = b.readUInt16LE(p + 28), xlen = b.readUInt16LE(p + 30), clen = b.readUInt16LE(p + 32), off = b.readUInt32LE(p + 42);
    const name = b.slice(p + 46, p + 46 + nlen).toString('utf8');
    const lh = off + 30 + b.readUInt16LE(off + 26) + b.readUInt16LE(off + 28);
    const raw = b.slice(lh, lh + csize), data = method === 8 ? zlib.inflateRawSync(raw) : raw;
    out.push({ getName: () => name, getDataAsString: () => data.toString('utf8') });
    p += 46 + nlen + xlen + clen;
  }
  return out;
}
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

function makeClock(iso) {
  const clock = { ms: new Date(iso).getTime() };
  class FD extends Date {
    constructor(...a) { if (a.length === 0) super(clock.ms); else super(...a); }
    static now() { return clock.ms; }
  }
  clock.Date = FD;
  clock.set = (s) => { clock.ms = new Date(s).getTime(); };
  return clock;
}

function fmt(date, tz, pattern) {
  const v = new Date(date.getTime() + 7 * 3600000);
  const p = (n, l = 2) => String(n).padStart(l, '0');
  return pattern.replace(/yyyy|MM|dd|HH|mm|ss/g, (t) => ({
    yyyy: v.getUTCFullYear(), MM: p(v.getUTCMonth() + 1), dd: p(v.getUTCDate()), HH: p(v.getUTCHours()), mm: p(v.getUTCMinutes()), ss: p(v.getUTCSeconds()),
  })[t]);
}

class Range {
  constructor(sh, r, c, nr = 1, nc = 1) { Object.assign(this, { sh, r, c, nr, nc }); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(this.sh.get(this.r + i, this.c + j)); out.push(row); }
    return out;
  }
  getFormulas() {
    const out = [];
    for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(this.sh.getFormula(this.r + i, this.c + j)); out.push(row); }
    return out;
  }
  getFormula() { return this.sh.getFormula(this.r, this.c); }
  setValues(v) {
    if (v.length !== this.nr || v.some((r) => r.length !== this.nc)) throw new Error(`setValues kích thước sai ${v.length}x${v[0] && v[0].length} vs ${this.nr}x${this.nc}`);
    v.forEach((row, i) => row.forEach((x, j) => this.sh.put(this.r + i, this.c + j, x))); return this;
  }
  setValue(x) { this.sh.put(this.r, this.c, x); return this; }
  setFormula(f) { this.sh.putFormula(this.r, this.c, f); return this; }
  setFormulas(fs) {
    if (fs.length !== this.nr || fs.some((r) => r.length !== this.nc)) throw new Error('setFormulas kích thước sai');
    fs.forEach((row, i) => row.forEach((f, j) => this.sh.putFormula(this.r + i, this.c + j, f))); return this;
  }
  getRow() { return this.r; }
  getColumn() { return this.c; }
  getSheet() { return this.sh; }
  getDataValidation() { return this.sh.getValidation(this.r, this.c); }
  setDataValidation(rule) {
    for (let i = 0; i < this.nr; i++) {
      for (let j = 0; j < this.nc; j++) this.sh.putValidation(this.r + i, this.c + j, rule || null);
    }
    return this;
  }
  getNumberFormat() { return this.sh.getNumFmt(this.r, this.c); }
  getNumberFormats() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = [];
      for (let j = 0; j < this.nc; j++) row.push(this.sh.getNumFmt(this.r + i, this.c + j));
      out.push(row);
    }
    return out;
  }
  setNumberFormat(fmtStr) {
    for (let i = 0; i < this.nr; i++) {
      for (let j = 0; j < this.nc; j++) this.sh.putNumFmt(this.r + i, this.c + j, fmtStr || '');
    }
    return this;
  }
}
['setFontWeight', 'setBackground', 'setWrap', 'setFontColor', 'setFontSize', 'setHorizontalAlignment'].forEach((m) => {
  Range.prototype[m] = function () { return this; };
});

let SID = 1;
class Sheet {
  constructor(ss, name) { this.ss = ss; this.name = name; this.rows = []; this.formulas = []; this.validations = []; this.numFmts = []; this.id = SID++; }
  get(r, c) { const row = this.rows[r - 1]; const v = row ? row[c - 1] : undefined; return v === undefined || v === null ? '' : v; }
  getFormula(r, c) { const row = this.formulas[r - 1]; const f = row ? row[c - 1] : undefined; return f || ''; }
  getValidation(r, c) { const row = this.validations[r - 1]; return (row ? row[c - 1] : null) || null; }
  putValidation(r, c, rule) { while (this.validations.length < r) this.validations.push([]); this.validations[r - 1][c - 1] = rule; }
  getNumFmt(r, c) { const row = this.numFmts[r - 1]; return (row ? row[c - 1] : '') || ''; }
  putNumFmt(r, c, fmtStr) { while (this.numFmts.length < r) this.numFmts.push([]); this.numFmts[r - 1][c - 1] = fmtStr; }
  put(r, c, x) {
    while (this.rows.length < r) this.rows.push([]);
    this.rows[r - 1][c - 1] = x;
    if (typeof x === 'string' && x.startsWith('=')) {
      this.putFormula(r, c, x);
    } else if (this.formulas[r - 1]) {
      this.formulas[r - 1][c - 1] = '';
    }
  }
  putFormula(r, c, f) {
    while (this.formulas.length < r) this.formulas.push([]);
    this.formulas[r - 1][c - 1] = f ? String(f) : '';
    // Keep any previously seeded cached value in this.rows so tests mimic evaluated Sheets cells
    while (this.rows.length < r) this.rows.push([]);
    if (this.rows[r - 1][c - 1] === undefined) this.rows[r - 1][c - 1] = f || '';
  }
  getName() { return this.name; }
  setName(n) { this.name = n; return this; }
  getSheetId() { return this.id; }
  getLastRow() { for (let i = this.rows.length; i > 0; i--) if ((this.rows[i - 1] || []).some((x) => x !== '' && x !== undefined && x !== null)) return i; return 0; }
  getLastColumn() { return Math.max(0, ...this.rows.map((r) => r.length)); }
  getRange(r, c, nr = 1, nc = 1) { return new Range(this, r, c, nr, nc); }
  deleteRow(r) {
    this.rows.splice(r - 1, 1);
    if (this.formulas[r - 1]) this.formulas.splice(r - 1, 1);
    if (this.validations[r - 1]) this.validations.splice(r - 1, 1);
    if (this.numFmts[r - 1]) this.numFmts.splice(r - 1, 1);
  }
  clear() { this.rows = []; this.formulas = []; this.validations = []; this.numFmts = []; return this; }
  setFrozenRows() { return this; }
  getActiveRange() { return new Range(this, this.ss.activeRow || 2, 1); }
  table() { const [h, ...rest] = this.rows; if (!h) return []; return rest.filter((r) => r && r.some((x) => x !== '' && x != null)).map((r) => Object.fromEntries(h.map((k, i) => [k, r[i] === undefined ? '' : r[i]]))); }
}
class SS {
  constructor(name) { this.name = name; this.id = 'ss_' + crypto.randomBytes(4).toString('hex'); this.sheets = [new Sheet(this, 'Sheet1')]; }
  getId() { return this.id; }
  getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
  insertSheet(n) { const s = new Sheet(this, n); this.sheets.push(s); return s; }
  deleteSheet(s) {
    if (this.sheets.length <= 1) throw new Error('You cannot delete the only sheet in a spreadsheet');
    const idx = this.sheets.indexOf(s);
    if (idx < 0) throw new Error('Sheet does not belong to this spreadsheet');
    this.sheets.splice(idx, 1);
  }
  getSheets() { return this.sheets.slice(); }
  setSpreadsheetTimeZone() { return this; }
  getActiveSheet() { return this.getSheetByName(this.activeSheet) || this.sheets[0]; }
}

function load(opts = {}) {
  const clock = makeClock(opts.now || '2026-11-27T10:00:00+07:00');
  const files = {}; const mails = []; const triggers = []; const forms = [];
  const main = new SS('SCP War Room');
  const ui = opts.ui || { alerts: [], sidebars: [], alert(m) { this.alerts.push(m); }, showSidebar(o) { this.sidebars.push(o); } };
  const builder = () => {
    const rule = { kind: '', values: null, range: null, min: null, max: null, allowInvalid: true, showDropdown: true };
    const b = {
      requireValueInList: (vals, showDrop = true) => { rule.kind = 'VALUE_IN_LIST'; rule.values = vals.slice(); rule.showDropdown = !!showDrop; return b; },
      requireValueInRange: (rng, showDrop = true) => { rule.kind = 'VALUE_IN_RANGE'; rule.range = `${rng.getSheet().getName()}!R${rng.r}C${rng.c}:R${rng.r + rng.nr - 1}C${rng.c + rng.nc - 1}`; rule.showDropdown = !!showDrop; return b; },
      requireNumberBetween: (mn, mx) => { rule.kind = 'NUMBER_BETWEEN'; rule.min = mn; rule.max = mx; return b; },
      setAllowInvalid: (allow) => { rule.allowInvalid = !!allow; return b; },
      build: () => Object.assign({}, rule, {
        getCriteriaType: () => rule.kind,
        getCriteriaValues: () => rule.kind === 'VALUE_IN_LIST' ? [rule.values] : rule.kind === 'NUMBER_BETWEEN' ? [rule.min, rule.max] : [rule.range],
        getAllowInvalid: () => rule.allowInvalid,
      }),
    };
    return b;
  };
  const SpreadsheetApp = {
    getActive: () => main,
    create: (n) => { const s = new SS(n); files[s.id] = s; return s; },
    openById: (id) => files[id] || (() => { throw new Error('Không có file ' + id); })(),
    flush: () => {},
    newDataValidation: builder,
    getUi: () => { if (!opts.ui) throw new Error('Cannot call getUi from this context'); return ui; },
  };
  const mkItem = (form, type) => {
    const it = { type, title: '', choices: [], getTitle: () => it.title, getType: () => type,
      setTitle: (t) => { it.title = t; return it; }, setChoiceValues: (c) => { it.choices = c; return it; }, setRequired: () => it,
      setHelpText: () => it, setValidation: () => it, asListItem: () => it, asCheckboxItem: () => it };
    form.items.push(it); return it;
  };
  const FormApp = {
    ItemType: { LIST: 'LIST', CHECKBOX: 'CHECKBOX', TEXT: 'TEXT' },
    DestinationType: { SPREADSHEET: 'SPREADSHEET' },
    createTextValidation: () => { const v = { requireNumberBetween: () => v, requireTextMatchesPattern: () => v, setHelpText: () => v, build: () => ({}) }; return v; },
    create: (title) => {
      const f = { id: 'form_' + forms.length, title, items: [] };
      const chain = ['setTitle', 'setDescription', 'setCollectEmail', 'setAllowResponseEdits', 'setLimitOneResponsePerUser', 'setConfirmationMessage'];
      chain.forEach((m) => { f[m] = () => f; });
      f.addListItem = () => mkItem(f, 'LIST'); f.addCheckboxItem = () => mkItem(f, 'CHECKBOX'); f.addTextItem = () => mkItem(f, 'TEXT');
      f.addParagraphTextItem = () => mkItem(f, 'PARAGRAPH'); f.addDateItem = () => mkItem(f, 'DATE');
      f.getItems = () => f.items; f.getId = () => f.id; f.getPublishedUrl = () => 'https://docs.google.com/forms/d/' + f.id + '/viewform';
      f.setDestination = () => { const s = main.insertSheet('Form Responses ' + (forms.length)); s.put(1, 1, 'Dấu thời gian'); f.items.forEach((it, i) => s.put(1, i + 2, it.title)); f.sheet = s; return f; };
      forms.push(f); return f;
    },
    openById: (id) => forms.find((f) => f.id === id),
  };
  const ctx = {
    Date: clock.Date, Math, JSON, String, Number, Object, Array, RegExp, Error, isNaN, isFinite, parseInt, console,
    SpreadsheetApp, FormApp,
    Utilities: {
      formatDate: fmt, getUuid: () => crypto.randomUUID(),
      base64Decode: (s) => Array.from(Buffer.from(s, 'base64')),
      newBlob: (bytes, type, name) => ({ bytes, type, name }),
      unzip: (blob) => unzipSim(blob.bytes),
    },
    LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
    ScriptApp: {
      getService: () => ({ getUrl: () => opts.webUrl === undefined ? 'https://script.google.com/macros/s/TEST/exec' : opts.webUrl }),
      getProjectTriggers: () => triggers.slice(), deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      WeekDay: { FRIDAY: 'FRIDAY' },
      newTrigger: (fn) => { const t = { fn, getHandlerFunction: () => fn }; const c = new Proxy({}, { get: (_, k) => (k === 'create' ? () => { triggers.push(t); return t; } : () => c) }); return c; },
    },
    DriveApp: { Access: { ANYONE_WITH_LINK: 'A' }, Permission: { VIEW: 'V' }, getFileById: (id) => ({ setSharing: (a, p) => { files[id].sharing = a + p; } }) },
    MailApp: { sendEmail: (m) => mails.push(m) },
    HtmlService: {
      XFrameOptionsMode: { DEFAULT: 'D' },
      createTemplateFromFile: (n) => { const t = { name: n, evaluate: () => { const o = { tpl: t, setTitle: () => o, addMetaTag: () => o, setXFrameOptionsMode: () => o, setWidth: () => o, setHeight: () => o }; return o; } }; return t; },
      createHtmlOutputFromFile: (n) => { const o = { name: n, setTitle: () => o, setWidth: () => o, setHeight: () => o }; return o; },
    },
    ContentService: {
      MimeType: { JSON: 'application/json', TEXT: 'text/plain' },
      createTextOutput: (content) => {
        const out = { content: String(content || ''), mimeType: 'text/plain', getContent: () => out.content, getMimeType: () => out.mimeType, setMimeType: (m) => { out.mimeType = m; return out; } };
        return out;
      },
    },
    Logger: { log: () => {} },
  };
  vm.createContext(ctx);
  const dir = path.join(__dirname, '..', 'apps-script');
  for (const f of ['Core.js', 'Reports.js', 'Qr.js', 'Phieu.js', 'Code.js', 'Setup.js', 'Outlook.js']) {
    const src = fs.readFileSync(path.join(dir, f), 'utf8').replace(/\nif \(typeof module !== 'undefined'\) module\.exports = \w+;\s*$/, '\n');
    vm.runInContext(src, ctx, { filename: f });
  }
  const sheet = (n) => main.getSheetByName(n);
  const submit = (tab, obj) => {
    const s = sheet(tab); const head = s.rows[0]; const r = s.getLastRow() + 1;
    head.forEach((h, i) => s.put(r, i + 1, i === 0 ? new clock.Date() : (obj[h] === undefined ? '' : obj[h])));
    ctx.onFormSubmitHandler({ range: s.getRange(r, 1, 1, head.length) });
  };
  return { ctx, clock, main, files, mails, triggers, forms, sheet, submit, ui };
}
module.exports = { load, unzipSim };

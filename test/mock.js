// Strict mock of the Apps Script Spreadsheet API, enough to run Code.gs end to end.
// Records everything, validates bounds/merges/freezes/formulas, and can render HTML previews.
'use strict';
const fs = require('fs');
const vm = require('vm');
const path = require('path');

const errors = [];
const warnings = [];
// Every API error is recorded, even if the script catches it: real Apps Script can report it later, outside the try/catch.
function fail(msg) { errors.push('API error: ' + msg); throw new Error(msg); }

function colToNum(s) { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function numToCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function parseA1(a1) {
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(a1);
  if (!m) fail('Bad A1 notation: ' + a1);
  const r1 = +m[2], c1 = colToNum(m[1]);
  const r2 = m[4] ? +m[4] : r1, c2 = m[3] ? colToNum(m[3]) : c1;
  return { r: Math.min(r1, r2), c: Math.min(c1, c2), nr: Math.abs(r2 - r1) + 1, nc: Math.abs(c2 - c1) + 1 };
}

// Strict proxy: calling an unknown method throws (catches API typos).
const CALLS = {};
function strict(obj, label) {
  return new Proxy(obj, {
    get(t, k) {
      if (k in t) { if (typeof t[k] === 'function' && /^(Range|Sheet|Spreadsheet)$/.test(label)) CALLS[label + '.' + String(k)] = (CALLS[label + '.' + String(k)] || 0) + 1; return t[k]; }
      if (typeof k === 'symbol' || k === 'then' || k === 'toJSON' || k === 'inspect') return undefined;
      fail(`${label}.${String(k)} is not a real Apps Script method (mock)`);
    },
  });
}

class Cell { constructor() { this.v = ''; this.f = null; this.fmt = {}; } }

let SHEET_ID = 1000;
class Sheet {
  constructor(ss, name) {
    this.ss = ss; this.name = name; this.id = SHEET_ID++;
    this.rows = 1000; this.cols = 26; this.cells = new Map();
    this.merges = []; this.colW = {}; this.rowH = {}; this.frozenR = 0; this.frozenC = 0;
    this.charts = []; this.cf = []; this.dv = new Map(); this.prot = []; this.hidden = false; this.tab = null;
    this.gridlinesHidden = false;
  }
  key(r, c) { return r + ',' + c; }
  cell(r, c) { const k = this.key(r, c); let x = this.cells.get(k); if (!x) { x = new Cell(); this.cells.set(k, x); } return x; }
  peek(r, c) { return this.cells.get(this.key(r, c)); }
  checkBounds(r, c, nr, nc, what) {
    if (r < 1 || c < 1 || nr < 1 || nc < 1 || r + nr - 1 > this.rows || c + nc - 1 > this.cols)
      fail(`${this.name}: range ${numToCol(c)}${r} (${nr}x${nc}) outside grid ${this.rows}x${this.cols} [${what}]`);
  }
}

function api(s) { // Sheet API wrapper
  const o = {
    getName: () => s.name, setName: n => { s.name = n; return P; }, getSheetId: () => s.id,
    getMaxRows: () => s.rows, getMaxColumns: () => s.cols,
    getLastRow: () => { let m = 0; for (const [k, c] of s.cells) if (c.v !== '' || c.f) m = Math.max(m, +k.split(',')[0]); return m; },
    getLastColumn: () => { let m = 0; for (const [k, c] of s.cells) if (c.v !== '' || c.f) m = Math.max(m, +k.split(',')[1]); return m; },
    insertRowsAfter: (a, n) => { s.rows += n; return P; },
    insertColumnsAfter: (a, n) => { s.cols += n; return P; },
    deleteRows: (a, n) => { if (a + n - 1 > s.rows) fail('deleteRows out of range'); s.rows -= n; for (const k of [...s.cells.keys()]) if (+k.split(',')[0] > s.rows) s.cells.delete(k); return P; },
    deleteColumns: (a, n) => { if (a + n - 1 > s.cols) fail('deleteColumns out of range'); s.cols -= n; for (const k of [...s.cells.keys()]) if (+k.split(',')[1] > s.cols) s.cells.delete(k); return P; },
    getRange: (a, b, c, d) => {
      if (typeof a === 'string') { const p = parseA1(a); s.checkBounds(p.r, p.c, p.nr, p.nc, a); return range(s, p.r, p.c, p.nr, p.nc); }
      const nr = c === undefined ? 1 : c, nc = d === undefined ? 1 : d;
      s.checkBounds(a, b, nr, nc, 'getRange(' + [a, b, c, d].join(',') + ')');
      return range(s, a, b, nr, nc);
    },
    setColumnWidth: (c, w) => { if (c > s.cols) fail(`${s.name}: setColumnWidth(${c}) beyond ${s.cols}`); s.colW[c] = w; return P; },
    setColumnWidths: (c, n, w) => { for (let i = 0; i < n; i++) s.colW[c + i] = w; return P; },
    setRowHeight: (r, h) => { if (r > s.rows) fail(`${s.name}: setRowHeight(${r}) beyond ${s.rows}`); s.rowH[r] = h; return P; },
    setRowHeights: (r, n, h) => { if (r + n - 1 > s.rows) fail(`${s.name}: setRowHeights beyond grid`); for (let i = 0; i < n; i++) s.rowH[r + i] = h; return P; },
    setRowHeightsForced: (r, n, h) => o.setRowHeights(r, n, h),
    setFrozenRows: n => { checkFreeze(s, n, s.frozenC); s.frozenR = n; return P; },
    setFrozenColumns: n => { checkFreeze(s, s.frozenR, n); s.frozenC = n; return P; },
    setHiddenGridlines: b => { s.gridlinesHidden = b; return P; },
    setTabColor: c => { s.tab = c; return P; },
    hideSheet: () => { s.hidden = true; return P; },
    hideColumns: (c, n) => { if (c < 1 || c + (n || 1) - 1 > s.cols) fail(`${s.name}: hideColumns ${c}+${n} outside grid`); s.hiddenCols = (s.hiddenCols || []).concat([[c, n || 1]]); },
    showColumns: (c, n) => { if (c < 1 || c + (n || 1) - 1 > s.cols) fail(`${s.name}: showColumns ${c}+${n} outside grid`); s.hiddenCols = []; },
    showSheet: () => { s.hidden = false; return P; },
    activate: () => P,
    getCharts: () => s.charts.slice(), removeChart: c => { s.charts = s.charts.filter(x => x !== c); },
    insertChart: c => { s.charts.push(c); },
    newChart: () => chartBuilder(s),
    getProtections: () => s.prot.map(p => strict({ remove: () => { s.prot = s.prot.filter(x => x !== p); } }, 'Protection')),
    clearConditionalFormatRules: () => { s.cf = []; },
    getConditionalFormatRules: () => s.cf.slice(),
    setConditionalFormatRules: rules => { rules.forEach(r => validateCF(s, r)); s.cf = rules; },
    getParent: () => SSAPI,
  };
  const P = strict(o, 'Sheet');
  return P;
}

function checkFreeze(s, fr, fc) {
  for (const m of s.merges) {
    if (fc > 0 && m.c <= fc && m.c + m.nc - 1 > fc) fail(`${s.name}: cannot freeze ${fc} columns: merge ${numToCol(m.c)}${m.r}:${numToCol(m.c + m.nc - 1)}${m.r + m.nr - 1} crosses it`);
    if (fr > 0 && m.r <= fr && m.r + m.nr - 1 > fr) fail(`${s.name}: cannot freeze ${fr} rows: merge crosses it`);
  }
}

function range(s, r, c, nr, nc) {
  const each = fn => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) fn(s.cell(r + i, c + j), i, j); };
  const dims = (arr, what) => {
    if (!Array.isArray(arr) || arr.length !== nr || arr.some(x => !Array.isArray(x) || x.length !== nc))
      fail(`${s.name}!${a1()}: ${what} dimensions ${arr.length}x${(arr[0] || []).length} do not match ${nr}x${nc}`);
  };
  const a1 = () => `${numToCol(c)}${r}` + (nr > 1 || nc > 1 ? `:${numToCol(c + nc - 1)}${r + nr - 1}` : '');
  const setFmt = (k, v) => { each(x => { x.fmt[k] = v; }); return R; };
  const o = {
    getA1Notation: a1, getRow: () => r, getColumn: () => c, getNumRows: () => nr, getNumColumns: () => nc, getSheet: () => api(s),
    getLastRow: () => r + nr - 1, getLastColumn: () => c + nc - 1,
    setValue: v => { each(x => { if (typeof v === 'string' && v.startsWith('=')) { x.f = v; x.v = ''; lintLater(s, x, v); } else { x.v = v; x.f = null; } }); return R; },
    setValues: vals => { dims(vals, 'setValues'); each((x, i, j) => { const v = vals[i][j]; if (typeof v === 'string' && v.startsWith('=')) { x.f = v; x.v = ''; } else { x.v = v; x.f = null; } }); return R; },
    setFormula: f => { if (!String(f).startsWith('=')) fail(`${s.name}!${a1()}: setFormula without "=": ${f}`); if (nr * nc > 1 && !s.merges.some(m => m.r === r && m.c === c && m.nr === nr && m.nc === nc)) warnings.push(`${s.name}!${a1()}: setFormula on multi-cell range`); each(x => { x.f = f; x.v = ''; }); return R; },
    setFormulas: fs_ => { dims(fs_, 'setFormulas'); each((x, i, j) => { const f = fs_[i][j]; if (f === '' || f === null) { x.f = null; return; } if (!String(f).startsWith('=')) fail(`${s.name}: setFormulas entry without "=": ${f}`); x.f = f; x.v = ''; }); return R; },
    setFormulaR1C1: f => { each(x => { x.f = '[R1C1]' + f; }); return R; },
    getValue: () => { const x = s.peek(r, c); return x ? x.v : ''; },
    getValues: () => { const out = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const x = s.peek(r + i, c + j); row.push(x ? x.v : ''); } out.push(row); } return out; },
    getFormulas: () => { const out = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const x = s.peek(r + i, c + j); row.push(x && x.f ? x.f : ''); } out.push(row); } return out; },
    getNumberFormats: () => { const out = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const x = s.peek(r + i, c + j); row.push(x && x.fmt.numfmt ? x.fmt.numfmt : 'General'); } out.push(row); } return out; },
    setNumberFormats: f => { dims(f, 'setNumberFormats'); each((x, i, j) => { x.fmt.numfmt = f[i][j]; }); return R; },
    setBackground: v => setFmt('bg', v), setBackgrounds: v => { dims(v, 'setBackgrounds'); each((x, i, j) => { x.fmt.bg = v[i][j]; }); return R; },
    setFontColor: v => setFmt('color', v), setFontSize: v => setFmt('size', v), setFontWeight: v => setFmt('weight', v),
    setFontFamily: v => setFmt('family', v), setFontStyle: v => setFmt('style', v), setFontLine: v => setFmt('line', v),
    setHorizontalAlignment: v => { if (!['left', 'center', 'right', 'normal', null].includes(v)) fail('bad h-align ' + v); return setFmt('halign', v); },
    setVerticalAlignment: v => { if (!['top', 'middle', 'bottom', null].includes(v)) fail('bad v-align ' + v); return setFmt('valign', v); },
    setWrap: v => setFmt('wrap', v), setWrapStrategy: v => setFmt('wrapStrategy', v),
    setNumberFormat: v => setFmt('numfmt', v),
    setBorder: (...a) => { if (a.length !== 8 && a.length !== 6) fail('setBorder needs 6 or 8 args'); each((x, i, j) => {
      const b = x.fmt.border || {}; if (a[0] && i === 0) b.t = 1; if (a[2] && i === nr - 1) b.b = 1; if (a[1] && j === 0) b.l = 1; if (a[3] && j === nc - 1) b.r = 1;
      if (a[5] && i < nr - 1) b.b = 1; if (a[4] && j < nc - 1) b.r = 1; x.fmt.border = b; }); return R; },
    setNote: v => setFmt('note', v), clearNote: () => R,
    merge: () => { addMerge(s, r, c, nr, nc); return R; },
    mergeAcross: () => { for (let i = 0; i < nr; i++) addMerge(s, r + i, c, 1, nc); return R; },
    mergeVertically: () => { for (let j = 0; j < nc; j++) addMerge(s, r, c + j, nr, 1); return R; },
    breakApart: () => { s.merges = s.merges.filter(m => !(m.r >= r && m.c >= c && m.r + m.nr <= r + nr && m.c + m.nc <= c + nc)); return R; },
    clear: () => { each(x => { x.v = ''; x.f = null; x.fmt = {}; }); return R; },
    clearContent: () => { each(x => { x.v = ''; x.f = null; }); return R; },
    clearDataValidations: () => { each((x, i, j) => s.dv.delete(s.key(r + i, c + j))); return R; },
    setDataValidation: rule => { each((x, i, j) => s.dv.set(s.key(r + i, c + j), rule)); return R; },
    insertCheckboxes: () => { each((x, i, j) => { s.dv.set(s.key(r + i, c + j), { type: 'checkbox' }); x.v = false; x.f = null; }); return R; },
    setRichTextValue: rt => { if (!rt || !rt.__rt) fail('setRichTextValue needs RichTextValue'); each(x => { x.v = rt.text; x.f = null; x.rich = rt; }); return R; },
    protect: () => { const p = { desc: '', range: a1() }; s.prot.push(p); return strict({ setDescription: d => { p.desc = d; return PR; }, setWarningOnly: () => PR, remove: () => { } }, 'Protection'); },
    activate: () => R,
    offset: (dr, dc, nnr, nnc) => range(s, r + dr, c + dc, nnr || nr, nnc || nc),
  };
  const PR = strict({ setDescription: () => PR, setWarningOnly: () => PR }, 'Protection');
  const R = strict(o, 'Range');
  R.__info = { s, r, c, nr, nc };
  return R;
}

function addMerge(s, r, c, nr, nc) {
  if (nr === 1 && nc === 1) return;
  for (const m of s.merges) {
    const overlap = !(r + nr - 1 < m.r || m.r + m.nr - 1 < r || c + nc - 1 < m.c || m.c + m.nc - 1 < c);
    if (overlap) fail(`${s.name}: merge ${numToCol(c)}${r}:${numToCol(c + nc - 1)}${r + nr - 1} overlaps existing merge ${numToCol(m.c)}${m.r}:${numToCol(m.c + m.nc - 1)}${m.r + m.nr - 1}`);
  }
  if (s.frozenC > 0 && c <= s.frozenC && c + nc - 1 > s.frozenC) fail(`${s.name}: merge crosses frozen columns`);
  if (s.frozenR > 0 && r <= s.frozenR && r + nr - 1 > s.frozenR) fail(`${s.name}: merge crosses frozen rows`);
  s.merges.push({ r, c, nr, nc });
}

function chartBuilder(s) {
  const ch = { type: null, ranges: [], pos: null, opts: {} };
  const o = {
    setChartType: t => { if (!t) fail('chart type undefined'); ch.type = t; return B; },
    addRange: rg => { const i = rg.__info; if (i.s !== s) warnings.push(`${s.name}: chart uses range from another sheet`); ch.ranges.push(rg.getA1Notation()); return B; },
    setPosition: (r, c, ox, oy) => { if (r > s.rows || c > s.cols) fail(`${s.name}: chart anchor ${r},${c} outside grid`); ch.pos = [r, c, ox, oy]; return B; },
    setOption: (k, v) => { ch.opts[k] = v; return B; },
    setTransposeRowsAndColumns: () => B, setNumHeaders: () => B,
    setHiddenDimensionStrategy: v => { if (!v) fail('hidden dimension strategy undefined'); ch.hidden = v; return B; },
    build: () => { if (!ch.type || !ch.ranges.length || !ch.pos) fail(`${s.name}: incomplete chart`); return ch; },
  };
  const B = strict(o, 'EmbeddedChartBuilder');
  return B;
}

const lintQueue = [];
function lintLater(s, x, f) { lintQueue.push([s, f]); }

function validateCF(s, rule) {
  if (!rule.__cf) fail('not a CF rule');
  if (rule.formula) {
    const f = rule.formula.replace(/"[^"]*"/g, '""');
    if (/[A-Za-z_][A-Za-z0-9_ ]*!|'[^']+'!/.test(f)) errors.push(`${s.name}: conditional format formula refers to another sheet directly (use INDIRECT): ${rule.formula}`);
    const names = (f.match(/\b[A-Z][A-Z0-9_]*_[A-Z0-9_]+\b/g) || []);
    names.forEach(n => { if (n === 'DASH_M' || /^(CFG|L|DASH|PROJ|EVENT|TRIP|TODAY)_/.test(n)) errors.push(`${s.name}: CF formula uses named range ${n} (not allowed)`); });
  }
}

/* ───────── Global services ───────── */
const SSDATA = { sheets: [], named: {}, tz: 'Africa/Johannesburg', active: null };
const SSAPI = strict({
  getSheetByName: n => { const s = SSDATA.sheets.find(x => x.name === n); return s ? api(s) : null; },
  getSheets: () => SSDATA.sheets.map(api),
  insertSheet: (n, i) => { if (SSDATA.sheets.find(x => x.name === n)) fail('sheet exists ' + n); const s = new Sheet(SSAPI, n); SSDATA.sheets.splice(i === undefined ? SSDATA.sheets.length : i, 0, s); return api(s); },
  deleteSheet: sh => { const n = sh.getName(); SSDATA.sheets = SSDATA.sheets.filter(x => x.name !== n); },
  setActiveSheet: sh => { SSDATA.active = sh.getName(); return sh; },
  moveActiveSheet: pos => { const i = SSDATA.sheets.findIndex(x => x.name === SSDATA.active); const [s] = SSDATA.sheets.splice(i, 1); SSDATA.sheets.splice(pos - 1, 0, s); },
  getSpreadsheetTimeZone: () => SSDATA.tz,
  setNamedRange: (n, rg) => { SSDATA.named[n] = rg.__info; },
  removeNamedRange: n => { if (!SSDATA.named[n]) fail('no named range ' + n); delete SSDATA.named[n]; },
  getRangeByName: n => { const i = SSDATA.named[n]; if (!i) return null; return range(i.s, i.r, i.c, i.nr, i.nc); },
  getRange: a1 => { const m = /^(?:'([^']+)'|([^!]+))!(.+)$/.exec(a1); if (!m) fail('getRange needs sheet: ' + a1); const s = SSDATA.sheets.find(x => x.name === (m[1] || m[2])); if (!s) fail('no sheet ' + a1); return api(s).getRange(m[3]); },
  toast: (m) => { console.log('[toast]', m); },
  getNamedRanges: () => Object.keys(SSDATA.named).map(n => ({ getName: () => n })),
  getName: () => SSDATA.title || 'Untitled spreadsheet', rename: n => { SSDATA.title = n; },
}, 'Spreadsheet');

function dvBuilder() {
  const rule = { kind: null };
  const o = {
    requireValueInList: (l, show) => { if (!Array.isArray(l)) fail('list must be array'); rule.kind = 'list'; rule.list = l; return B; },
    requireValueInRange: (rg, show) => { if (!rg) fail('requireValueInRange got null range (named range missing?)'); rule.kind = 'range'; rule.range = rg.getA1Notation(); return B; },
    requireDate: () => { rule.kind = 'date'; return B; },
    requireNumberBetween: (a, b) => { rule.kind = 'num'; return B; },
    requireNumberGreaterThanOrEqualTo: a => { rule.kind = 'num'; return B; },
    requireCheckbox: () => { rule.kind = 'checkbox'; return B; },
    setAllowInvalid: () => B, setHelpText: () => B,
    build: () => { if (!rule.kind) fail('empty DV'); return rule; },
  };
  const B = strict(o, 'DataValidationBuilder');
  return B;
}
function cfBuilder() {
  const rule = { __cf: true };
  const o = {
    whenFormulaSatisfied: f => { if (!String(f).startsWith('=')) fail('CF formula needs ='); rule.formula = f; return B; },
    whenTextEqualTo: t => B, whenNumberLessThan: n => B,
    setBackground: c => { rule.bg = c; return B; }, setFontColor: c => { rule.color = c; return B; },
    setBold: b => { rule.bold = b; return B; }, setItalic: b => B, setStrikethrough: b => { rule.strike = b; return B; },
    setGradientMinpoint: c => { rule.grad = true; return B; }, setGradientMaxpoint: c => B,
    setRanges: rs => { if (!rs.length) fail('CF without ranges'); rule.ranges = rs.map(r => r.getA1Notation()); return B; },
    build: () => { if (!rule.ranges) fail('CF without ranges'); if (!rule.formula && !rule.grad) fail('CF without condition'); return rule; },
  };
  const B = strict(o, 'ConditionalFormatRuleBuilder');
  return B;
}
function rtBuilder() {
  const rt = { __rt: true, text: '', links: [], styles: [] };
  const o = {
    setText: t => { rt.text = t; return B; },
    setLinkUrl: (a, b, u) => { if (a < 0 || b > rt.text.length || a >= b) fail('bad rich-text link range'); rt.links.push([a, b, u]); return B; },
    setTextStyle: (a, b, st) => { if (a < 0 || b > rt.text.length) fail('bad rich-text style range'); rt.styles.push([a, b, st]); return B; },
    build: () => rt,
  };
  const B = strict(o, 'RichTextValueBuilder');
  return B;
}
function tsBuilder() {
  const st = {};
  const o = { setForegroundColor: c => { st.color = c; return B; }, setBold: b => { st.bold = b; return B; }, setUnderline: b => B, setFontSize: n => B, setItalic: b => B, setFontFamily: f => B, build: () => st };
  const B = strict(o, 'TextStyleBuilder');
  return B;
}
const props = {};
const ctx = {
  SpreadsheetApp: strict({
    getActiveSpreadsheet: () => SSAPI, flush: () => { },
    getUi: () => { throw new Error('Cannot call SpreadsheetApp.getUi() from this context.'); },
    newDataValidation: dvBuilder, newConditionalFormatRule: cfBuilder, newRichTextValue: rtBuilder, newTextStyle: tsBuilder,
    ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' }, BorderStyle: { SOLID: 'SOLID', SOLID_THICK: 'SOLID_THICK', SOLID_MEDIUM: 'SOLID_MEDIUM', DOTTED: 'DOTTED' },
    WrapStrategy: { CLIP: 'CLIP', OVERFLOW: 'OVERFLOW', WRAP: 'WRAP' },
  }, 'SpreadsheetApp'),
  Charts: { ChartType: { PIE: 'PIE', LINE: 'LINE', COLUMN: 'COLUMN', BAR: 'BAR', AREA: 'AREA' }, ChartHiddenDimensionStrategy: { SHOW_BOTH: 'SHOW_BOTH', IGNORE_BOTH: 'IGNORE_BOTH', IGNORE_ROWS: 'IGNORE_ROWS', IGNORE_COLUMNS: 'IGNORE_COLUMNS' } },
  PropertiesService: { getDocumentProperties: () => strict({ getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { if (String(v).length > 9000) fail('property too big'); props[k] = String(v); }, deleteProperty: k => { delete props[k]; } }, 'Properties') },
  Utilities: { formatDate: (d, tz, f) => process.env.MOCK_TODAY || '2026-12-10' },
  Logger: { log: m => console.log('[log]', m) },
  console,
};

/* ───────── Formula lint ───────── */
const KNOWN = new Set(('IF IFERROR AND OR NOT SUM SUMIFS SUMPRODUCT COUNTIF COUNTIFS COUNTA COUNT AVERAGE AVERAGEIFS MIN MAX N INDEX MATCH VLOOKUP FILTER SORT ARRAY_CONSTRAIN ARRAYFORMULA ' +
  'TEXTJOIN TEXT DATE YEAR MONTH DAY WEEKDAY WEEKNUM ISOWEEKNUM EOMONTH TODAY NOW HOUR CHOOSE INDIRECT HYPERLINK SPARKLINE IMAGE ROUNDUP ROUND NPER MID UPPER ROW COLUMN MOD ' +
  'ISNUMBER ISERROR FIND CHAR LET ABS LEFT LEN').split(' '));
function lintFormula(sheet, where, f) {
  if (f.startsWith('[R1C1]')) return;
  const body = f.slice(1);
  // strings
  let depthP = 0, depthB = 0, inS = false;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i];
    if (ch === '"') { if (inS && body[i + 1] === '"') { i++; continue; } inS = !inS; continue; }
    if (inS) continue;
    if (ch === '(') depthP++; if (ch === ')') depthP--; if (ch === '{') depthB++; if (ch === '}') depthB--;
    if (depthP < 0 || depthB < 0) { errors.push(`${where}: unbalanced brackets: ${f}`); return; }
  }
  if (inS || depthP || depthB) { errors.push(`${where}: unbalanced quotes/brackets: ${f}`); return; }
  const noStr = body.replace(/"(?:[^"]|"")*"/g, '""');
  for (const m of noStr.matchAll(/([A-Z_][A-Z0-9_.]*)\s*\(/g)) if (!KNOWN.has(m[1])) errors.push(`${where}: unknown function ${m[1]}`);
  // sheet refs
  for (const m of noStr.matchAll(/(?:'([^']+)'|\b([A-Za-z][A-Za-z0-9]*))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)/g)) {
    const sn = m[1] || m[2];
    const s = SSDATA.sheets.find(x => x.name === sn);
    if (!s) { errors.push(`${where}: refers to missing sheet "${sn}"`); continue; }
    const p = parseA1(m[3]);
    if (p.r + p.nr - 1 > s.rows || p.c + p.nc - 1 > s.cols) errors.push(`${where}: ${sn}!${m[3]} outside that sheet's grid ${s.rows}x${s.cols}`);
  }
  // local refs within bounds
  const local = noStr.replace(/(?:'[^']+'|\b[A-Za-z][A-Za-z0-9]*)!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?/g, '');
  for (const m of local.matchAll(/(?<![A-Za-z_0-9])\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z_0-9(])/g)) {
    const c = colToNum(m[1]), r = +m[2];
    if (r > sheet.rows || c > sheet.cols) errors.push(`${where}: local ref ${m[0]} outside grid ${sheet.rows}x${sheet.cols}`);
  }
  // named ranges & LET names
  const letNames = new Set();
  for (const m of noStr.matchAll(/LET\(/g)) { // top-level args of LET: name, value, name, value, ..., expr
    let d = 0, cur = '', args = [];
    for (let i = m.index + 4; i < noStr.length; i++) { const ch = noStr[i];
      if (ch === '(' || ch === '{') d++; else if (ch === ')' || ch === '}') { if (d === 0) { args.push(cur); break; } d--; }
      if (ch === ',' && d === 0) { args.push(cur); cur = ''; } else cur += ch; }
    args.slice(0, -1).forEach((p, i) => { if (i % 2 === 0) letNames.add(p.trim()); });
  }
  for (const m of local.matchAll(/(?<![A-Za-z0-9_$'!])([A-Z][A-Z0-9]*_[A-Z0-9_]+)(?![A-Za-z0-9_(!])/g)) {
    if (!SSDATA.named[m[1]] && !letNames.has(m[1])) errors.push(`${where}: unknown named range ${m[1]}`);
  }
  for (const m of local.matchAll(/(?<![A-Za-z0-9_$'!"])([a-z][a-z0-9]*)(?![A-Za-z0-9_(!"])/g)) {
    if (!letNames.has(m[1]) && !['true', 'false'].includes(m[1])) errors.push(`${where}: stray lowercase token "${m[1]}" in ${f.slice(0, 120)}`);
  }
}

function spillCheck(s) {
  for (const [k, x] of s.cells) {
    if (!x.f) continue;
    const m = /ARRAY_CONSTRAIN\(.*,(\d+),(\d+)\)\s*,\s*"[^"]*"\)\)\s*$|ARRAY_CONSTRAIN\(.*,(\d+),(\d+)\)\s*,\s*""\)\)\s*$/.exec(x.f);
    const top = /^=(ARRAYFORMULA\()?IFERROR\(ARRAY_CONSTRAIN\(/.test(x.f) || /^=ARRAYFORMULA\(IFERROR\(ARRAY_CONSTRAIN\(/.test(x.f);
    if (!top) continue;
    const mm = /,(\d+),(\d+)\),(?:"(?:[^"]|"")*")\)\)$/.exec(x.f);
    if (!mm) { warnings.push(`${s.name} ${k}: spill formula, could not read size`); continue; }
    const nr = +mm[1], nc = +mm[2];
    const [r0, c0] = k.split(',').map(Number);
    if (r0 + nr - 1 > s.rows || c0 + nc - 1 > s.cols) errors.push(`${s.name}!${numToCol(c0)}${r0}: spill ${nr}x${nc} runs off the grid`);
    for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) {
      if (!i && !j) continue;
      const y = s.peek(r0 + i, c0 + j);
      if (y && (y.f || (y.v !== '' && y.v !== null && y.v !== false))) errors.push(`${s.name}!${numToCol(c0)}${r0}: spill ${nr}x${nc} blocked by ${numToCol(c0 + j)}${r0 + i}`);
      if (s.dv.get(s.key(r0 + i, c0 + j))?.type === 'checkbox') errors.push(`${s.name}!${numToCol(c0)}${r0}: spill blocked by checkbox`);
      for (const m of s.merges) if (r0 + i >= m.r && r0 + i < m.r + m.nr && c0 + j >= m.c && c0 + j < m.c + m.nc) { errors.push(`${s.name}!${numToCol(c0)}${r0}: spill hits merged cell ${numToCol(c0 + j)}${r0 + i}`); break; }
    }
  }
}

/* ───────── Run ───────── */
function run(codePath) {
  const code = fs.readFileSync(codePath, 'utf8');
  vm.createContext(ctx);
  vm.runInContext(code, ctx, { filename: 'Code.gs' });
  // default sheet like a new spreadsheet
  SSDATA.sheets.push(new Sheet(SSAPI, 'Sheet1'));
  const t0 = Date.now();
  let guard = 0;
  do { vm.runInContext('setup()', ctx); guard++; } while (props.PLANNER_BUILT !== 'yes' && guard < 5);
  if (props.PLANNER_BUILT !== 'yes') errors.push('setup did not finish');
  // lint every formula
  for (const s of SSDATA.sheets) {
    for (const [k, x] of s.cells) if (x.f) { const [r, c] = k.split(',').map(Number); lintFormula(s, `${s.name}!${numToCol(c)}${r}`, x.f); }
    for (const rule of s.cf) if (rule.formula) lintFormula(s, `${s.name} CF`, rule.formula);
    spillCheck(s);
  }
  for (const [n, i] of Object.entries(SSDATA.named)) if (i.r + i.nr - 1 > i.s.rows || i.c + i.nc - 1 > i.s.cols) errors.push(`named range ${n} outside grid of ${i.s.name}`);
  return { ms: Date.now() - t0 };
}

module.exports = { run, SSDATA, errors, warnings, props, ctx, numToCol, CALLS };

if (require.main === module) {
  const res = run(process.env.CODE || path.join(__dirname, '..', 'Code.gs'));
  const uniq = a => [...new Set(a)];
  console.log(`Sheets: ${SSDATA.sheets.length}  named ranges: ${Object.keys(SSDATA.named).length}  build ${res.ms} ms`);
  let formulas = 0, charts = 0, cf = 0;
  SSDATA.sheets.forEach(s => { for (const x of s.cells.values()) if (x.f) formulas++; charts += s.charts.length; cf += s.cf.length; });
  console.log(`Formulas: ${formulas}  charts: ${charts}  CF rules: ${cf}  examples: ${JSON.parse(props.EXAMPLES || '[]').length}`);
  console.log(`\nERRORS (${uniq(errors).length}):`); uniq(errors).slice(0, 80).forEach(e => console.log('  ✗ ' + e));
  console.log(`\nWARNINGS (${uniq(warnings).length}):`); uniq(warnings).slice(0, 30).forEach(e => console.log('  ! ' + e));
  process.exitCode = uniq(errors).length ? 1 : 0;
}

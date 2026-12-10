// Builds the planner with the mock, then calculates every formula with HyperFormula
// (a Google-Sheets-compatible engine) and reports errors. Also writes HTML previews.
// Usage: HF_PATH=/path/to/node_modules/hyperformula MOCK_TODAY=2027-03-10 node test/eval.js [outDir]
'use strict';
process.env.MOCK_TODAY = process.env.MOCK_TODAY || '2027-03-10';
const path = require('path');
const fs = require('fs');
const mock = require('./mock.js');
const HFmod = require(process.env.HF_PATH || 'hyperformula');
const { HyperFormula, FunctionPlugin, FunctionArgumentType } = HFmod;

// Google-Sheets-style TEXT(): HyperFormula's TEXT only knows a few formats.
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONF = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DOWF = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
function gtext(v, f) {
  if (typeof v === 'symbol' || v === null || v === undefined) v = 0;
  if (typeof v === 'string') { const n = Number(v); if (v === '' || isNaN(n)) return v; v = n; }
  if (typeof v === 'boolean') v = v ? 1 : 0;
  if (/^0%$/.test(f)) return Math.round(v * 100) + '%';
  if (/^#,##0(\.0+)?$/.test(f)) { const d = (f.split('.')[1] || '').length; return v.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }); }
  if (/^0$/.test(f)) return String(Math.round(v));
  if (/^h:mm$/.test(f)) { const m = Math.round((v % 1) * 1440); return Math.floor(m / 60) + ':' + String(m % 60).padStart(2, '0'); }
  const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
  return f.replace(/dddd|ddd|dd|d|mmmm|mmm|yyyy|yy/g, t => ({ dddd: DOWF[d.getUTCDay()], ddd: DOW[d.getUTCDay()], dd: String(d.getUTCDate()).padStart(2, '0'),
    d: d.getUTCDate(), mmmm: MONF[d.getUTCMonth()], mmm: MON[d.getUTCMonth()], yyyy: d.getUTCFullYear(), yy: String(d.getUTCFullYear()).slice(2) })[t]);
}
class GTextPlugin extends FunctionPlugin {
  gtextFn(ast, state) {
    return this.runFunction(ast.args, state, this.metadata('GTEXT'), (v, f) => gtext(v, f));
  }
}
GTextPlugin.implementedFunctions = { GTEXT: { method: 'gtextFn', parameters: [{ argumentType: FunctionArgumentType.SCALAR }, { argumentType: FunctionArgumentType.STRING }] } };
HyperFormula.registerFunctionPlugin(GTextPlugin, { enGB: { GTEXT: 'GTEXT' }, enUS: { GTEXT: 'GTEXT' } });

// Google-Sheets FILTER and SORT semantics (HyperFormula's differ). Results are padded to the
// predicted size with empty cells; ARRAY_CONSTRAIN crops them like Sheets would show them.
const HFDIR = process.env.HF_PATH || require.resolve('hyperformula').replace(/commonjs.*$/, '');
const { EmptyValue } = require(path.join(HFDIR, 'commonjs/interpreter/InterpreterValue'));
const { SimpleRangeValue } = require(path.join(HFDIR, 'commonjs/SimpleRangeValue'));
const { ArraySize } = require(path.join(HFDIR, 'commonjs/ArraySize'));
const { CellError, ErrorType } = require(path.join(HFDIR, 'commonjs/Cell'));
const { InterpreterState } = require(path.join(HFDIR, 'commonjs/interpreter/InterpreterState'));
const isEmptyRow = row => row.every(v => v === EmptyValue || v === '' || v === null);
function pad(rows, h, w) {
  const out = rows.map(r => r.slice());
  while (out.length < h) out.push(Array(w).fill(EmptyValue));
  return out;
}
class GArrayPlugin extends FunctionPlugin {
  sizeOfFirst(ast, state) {
    if (!ast.args.length) return ArraySize.error();
    return this.arraySizeForAst(ast.args[0], new InterpreterState(state.formulaAddress, true));
  }
  gfilter(ast, state) {
    return this.runFunction(ast.args, state, this.metadata('GFILTER'), (range, ...conds) => {
      const data = range.data, h = data.length, w = h ? data[0].length : 0;
      const truthy = v => v === true || (typeof v === 'number' && v !== 0);
      const rowsOk = [];
      if (h === 1 && conds.every(c => c.data.length === 1 && c.data[0].length === w) && w > 1) { // filter columns of a row
        const keep = [];
        for (let j = 0; j < w; j++) if (conds.every(c => truthy(c.data[0][j]))) keep.push(data[0][j]);
        if (!keep.length) return new CellError(ErrorType.NA, 'No matches are found in FILTER evaluation.');
        while (keep.length < w) keep.push(EmptyValue);
        return SimpleRangeValue.onlyValues([keep]);
      }
      for (let i = 0; i < h; i++) {
        let ok = true;
        for (const c of conds) {
          const cd = c.data;
          if (cd.length === h && cd[0].length === 1) { if (!truthy(cd[i][0])) ok = false; }
          else if (cd.length === 1 && cd[0].length === h) { if (!truthy(cd[0][i])) ok = false; }
          else return new CellError(ErrorType.VALUE, `GFILTER condition size ${cd.length}x${cd[0].length} vs range ${h}x${w}`);
        }
        if (ok) rowsOk.push(data[i]);
      }
      if (!rowsOk.length) return new CellError(ErrorType.NA, 'No matches are found in FILTER evaluation.');
      return SimpleRangeValue.onlyValues(pad(rowsOk, h, w));
    });
  }
  gsort(ast, state) {
    return this.runFunction(ast.args, state, this.metadata('GSORT'), (range, ...spec0) => {
      const spec = spec0.filter(x => x !== undefined && x !== EmptyValue);
      const data = range.data.map(r => r.slice());
      const real = data.filter(r => !isEmptyRow(r)), empty = data.filter(isEmptyRow);
      const keys = [];
      for (let i = 0; i < spec.length; i += 2) keys.push([Number(spec[i]) - 1, spec[i + 1] !== false]);
      if (!keys.length) keys.push([0, true]);
      const raw = v => (v && typeof v === 'object' && 'val' in v ? v.val : v);
      const rank = v0 => { const v = raw(v0); return rankRaw(v); };
      const rankRaw = v => (v === EmptyValue || v === '' ? [3, 0] : typeof v === 'number' ? [0, v] : typeof v === 'boolean' ? [2, +v] : [1, String(v).toLowerCase()]);
      real.sort((a, b) => {
        for (const [c, asc] of keys) {
          const x = rank(a[c]), y = rank(b[c]);
          if (x[0] === 3 && y[0] !== 3) return 1;
          if (y[0] === 3 && x[0] !== 3) return -1;
          if (x[0] !== y[0]) return asc ? x[0] - y[0] : y[0] - x[0];
          if (x[1] < y[1]) return asc ? -1 : 1;
          if (x[1] > y[1]) return asc ? 1 : -1;
        }
        return 0;
      });
      return SimpleRangeValue.onlyValues(real.concat(empty));
    });
  }
}
GArrayPlugin.implementedFunctions = {
  GFILTER: { method: 'gfilter', sizeOfResultArrayMethod: 'sizeOfFirst', enableArrayArithmeticForArguments: true,
    parameters: [{ argumentType: FunctionArgumentType.RANGE }, { argumentType: FunctionArgumentType.RANGE }], repeatLastArgs: 1 },
  GSORT: { method: 'gsort', sizeOfResultArrayMethod: 'sizeOfFirst', enableArrayArithmeticForArguments: true,
    parameters: [{ argumentType: FunctionArgumentType.RANGE }, { argumentType: FunctionArgumentType.ANY, optionalArg: true }], repeatLastArgs: 1 },
};
HyperFormula.registerFunctionPlugin(GArrayPlugin, { enGB: { GFILTER: 'GFILTER', GSORT: 'GSORT' }, enUS: { GFILTER: 'GFILTER', GSORT: 'GSORT' } });

const OUT = process.argv[2] || path.join(__dirname, 'out');
fs.mkdirSync(OUT, { recursive: true });
mock.run(process.env.CODE || path.join(__dirname, '..', 'Code.gs'));
if (mock.errors.length) { console.log('Mock errors first:', mock.errors.slice(0, 10)); process.exit(1); }
const { SSDATA, numToCol } = mock;
const [TY, TM, TD] = process.env.MOCK_TODAY.split('-').map(Number);

/* ───────── formula transforms ───────── */
function args(str, open) { // split top-level args of the call whose "(" is at index `open`
  let d = 0, cur = '', out = [], inS = false;
  for (let i = open + 1; i < str.length; i++) {
    const ch = str[i];
    if (ch === '"') { inS = !inS; cur += ch; continue; }
    if (!inS) {
      if (ch === '(' || ch === '{') d++;
      else if (ch === ')' || ch === '}') { if (d === 0) { out.push(cur); return { args: out, end: i }; } d--; }
      else if (ch === ',' && d === 0) { out.push(cur); cur = ''; continue; }
    }
    cur += ch;
  }
  throw new Error('unbalanced: ' + str);
}
function replaceCalls(f, name, fn) {
  const re = new RegExp('(?<![A-Z_])' + name + '\\(', 'g');
  let out = '', last = 0, m;
  // scan outside strings only
  for (let i = 0; i < f.length; i++) {
    if (f[i] === '"') { const j = f.indexOf('"', i + 1); i = j; continue; }
    if (f.startsWith(name + '(', i) && !/[A-Z_]/.test(f[i - 1] || '')) {
      const a = args(f, i + name.length);
      out += f.slice(last, i) + fn(a.args.map(x => replaceCalls(x, name, fn)));
      last = a.end + 1; i = a.end;
    }
  }
  return out + f.slice(last);
}
function inlineLet(f) {
  return replaceCalls(f, 'LET', a => {
    let body = a[a.length - 1];
    const pairs = [];
    for (let i = 0; i < a.length - 1; i += 2) pairs.push([a[i].trim(), a[i + 1]]);
    // substitute later names into earlier definitions, then into body
    for (let i = pairs.length - 1; i >= 0; i--) {
      const re = new RegExp('(?<![A-Za-z0-9_"])' + pairs[i][0] + '(?![A-Za-z0-9_(])', 'g');
      body = body.replace(re, '(' + pairs[i][1] + ')');
      for (let j = i + 1; j < pairs.length; j++) pairs[j][1] = pairs[j][1].replace(re, '(' + pairs[i][1] + ')');
    }
    return '(' + body + ')';
  });
}
function outsideStrings(f, fn) { // apply fn to the parts of f that are not inside "..."
  return f.split(/("(?:[^"]|"")*")/g).map((p, i) => (i % 2 ? p : fn(p))).join('');
}
// INDEX(range, 0, k) → whole column (Sheets supports it, HyperFormula does not): use OFFSET instead.
function indexZero(f) {
  return replaceCalls(f, 'INDEX', a => {
    if (a.length === 3 && a[1].trim() === '0') {
      const m = /^((?:'[^']+'|[A-Za-z][A-Za-z0-9]*)!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(a[0].trim());
      if (m) {
        const k = indexZero.evalK ? indexZero.evalK(a[2]) : NaN;
        if (!(k >= 1)) return 'NA()';
        const c = colNum(m[2]) + k - 1;
        return `${m[1] || ''}$${numToCol(c)}$${m[3]}:$${numToCol(c)}$${m[5]}`;
      }
    }
    return `INDEX(${a.join(',')})`;
  });
}
function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
// {a,b,c} → HSTACK(a,b,c); {a;b;c} → VSTACK(a,b,c) when the literal holds references or functions.
function stackLiterals(f) {
  let out = '', i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') { const j = f.indexOf('"', i + 1); out += f.slice(i, j + 1); i = j + 1; continue; }
    if (ch === '{') {
      let d = 0, j = i, inS = false;
      for (; j < f.length; j++) {
        if (f[j] === '"') inS = !inS;
        if (inS) continue;
        if (f[j] === '{' || f[j] === '(') d++;
        if (f[j] === '}' || f[j] === ')') { d--; if (d === 0) break; }
      }
      const inner = f.slice(i + 1, j);
      const plain = inner.replace(/"(?:[^"]|"")*"/g, '');
      if (/[A-Z]+\d|\(|!|[A-Z]_[A-Z]/.test(plain)) {
        const parts = [], sep = /;/.test(plain) ? ';' : ',';
        let dd = 0, cur = '', s = false;
        for (const c of inner) {
          if (c === '"') s = !s;
          if (!s && (c === '(' || c === '{')) dd++;
          if (!s && (c === ')' || c === '}')) dd--;
          if (!s && dd === 0 && c === sep) { parts.push(cur); cur = ''; continue; }
          cur += c;
        }
        parts.push(cur);
        out += (sep === ';' ? 'VSTACK(' : 'HSTACK(') + parts.map(stackLiterals).join(',') + ')';
      } else out += f.slice(i, j + 1);
      i = j + 1; continue;
    }
    out += ch; i++;
  }
  return out;
}
function baseTransform(f) {
  f = inlineLet(f);
  f = stackLiterals(f);
  f = outsideStrings(f, p => p.replace(/\b(TRUE|FALSE)\b(?!\()/g, '$1()').replace(/(?<![A-Z_])TEXT\(/g, 'GTEXT(')
    .replace(/(?<![A-Z_])FILTER\(/g, 'GFILTER(').replace(/(?<![A-Z_])SORT\(/g, 'GSORT('));
  f = f.replace(/TODAY\(\)/g, `DATE(${TY},${TM},${TD})`).replace(/NOW\(\)/g, `(DATE(${TY},${TM},${TD})+0.4)`);
  f = replaceCalls(f, 'SPARKLINE', a => `(${a[0]})`);
  f = replaceCalls(f, 'IMAGE', a => '""');
  // HyperFormula does not register dependencies for references inside {array literals}:
  // add a never-evaluated COUNTA over the same references so calculation order is right.
  const refs = new Set();
  const noStr = f.replace(/"(?:[^"]|"")*"/g, '""');
  for (const lit of noStr.match(/\{[^{}]*\}/g) || [])
    for (const m of lit.matchAll(/(?:'[^']+'|[A-Za-z][A-Za-z0-9]*)!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?|\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+|\b[A-Z][A-Z0-9]*_[A-Z0-9_]+\b(?!\()/g)) refs.add(m[0]);
  if (refs.size) f = `=IF(FALSE(),COUNTA(${[...refs].join(',')}),${f.slice(1)})`;
  return f;
}

/* ───────── build HF workbook ───────── */
let indirectMap = new Map(); // key sheet!cell#n -> resolved ref
function toHF(pass) {
  const sheets = {};
  const pending = [];
  for (const s of SSDATA.sheets) {
    const grid = [];
    for (let r = 1; r <= s.rows; r++) { const row = []; for (let c = 1; c <= s.cols; c++) row.push(null); grid.push(row); }
    for (const [k, x] of s.cells) {
      const [r, c] = k.split(',').map(Number);
      if (x.f && process.env.DROP && process.env.DROP.split(',').includes(s.name)) continue;
      if (x.f && s.name === 'Lists') { // dropdown-only helper (VSTACK of two FILTERs crashes HyperFormula): fill expected values
        const inc = SSDATA.named.L_INCCAT, exp = SSDATA.named.L_EXPCAT, vals = [];
        for (const nr of [inc, exp]) for (let i = 0; i < nr.nr; i++) { const y = nr.s.peek(nr.r + i, nr.c); if (y && y.v !== '') vals.push(y.v); }
        vals.forEach((v, i) => { grid[r - 1 + i][c - 1] = v; });
        continue;
      }
      if (x.f) {
        let f = baseTransform(x.f), n = 0;
        f = replaceCalls(f, 'INDIRECT', a => {
          const key = `${s.name}!${numToCol(c)}${r}#${n++}`;
          if (pass === 1) { pending.push([key, s.name, a[0]]); return 'NA()'; }
          return indirectMap.get(key) || 'NA()';
        });
        f = indexZero(f);
        grid[r - 1][c - 1] = f;
      } else if (x.v !== '' && x.v !== null && x.v !== undefined) grid[r - 1][c - 1] = x.v;
    }
    sheets[s.name] = grid;
  }
  const named = Object.entries(SSDATA.named).map(([n, i]) => ({ name: n,
    expression: `='${i.s.name}'!$${numToCol(i.c)}$${i.r}` + (i.nr > 1 || i.nc > 1 ? `:$${numToCol(i.c + i.nc - 1)}$${i.r + i.nr - 1}` : '') }));
  const hf = HyperFormula.buildFromSheets(sheets, { licenseKey: 'gpl-v3', useWildcards: true, useArrayArithmetic: false, dateFormats: ['DD/MM/YYYY'], maxRows: 5000, maxColumns: 100 }, named);
  return { hf, pending };
}

console.time('pass1');
let { hf, pending } = toHF(1);
console.timeEnd('pass1');
for (const [key, sheetName, arg] of pending) {
  const sid = hf.getSheetId(sheetName);
  const v = hf.calculateFormula('=' + baseTransform(arg), sid);
  if (typeof v === 'string' && /!/.test(v)) {
    const m = /^'?(.*?)'?!(.+)$/.exec(v);
    if (m && hf.getSheetId(m[1]) !== undefined) indirectMap.set(key, `'${m[1]}'!${m[2]}`);
  }
}
console.log(`INDIRECT resolved: ${indirectMap.size}/${pending.length}`);
{ const hf1 = hf; indexZero.evalK = expr => { const v = hf1.calculateFormula('=' + baseTransform(expr), 0); return typeof v === 'number' ? v : NaN; }; }
console.time('pass2');
hf = toHF(2).hf;
console.timeEnd('pass2');

if (process.env.DEBUG_CELL) {
  for (const ref of process.env.DEBUG_CELL.split(';')) {
    const [sn, a1] = ref.split('!');
    const s = SSDATA.sheets.find(x => x.name === sn);
    const addr = hf.simpleCellAddressFromString(a1, hf.getSheetId(sn));
    const x = s.peek(addr.row + 1, addr.col + 1);
    const tf = hf.getCellFormula(addr);
    console.log('\nDEBUG', ref, '\n  formula :', x.f, '\n  engine  :', tf);
    const m = /^=(?:IF\(FALSE\(\),COUNTA\([^)]*\),)?ARRAYFORMULA\(IFERROR\((.*),("[^"]*")\)\)\)?$/.exec(tf);
    if (m) {
      const v = hf.calculateFormula('=ARRAYFORMULA(' + m[1] + ')', hf.getSheetId(sn));
      console.log('  inner   :', Array.isArray(v) ? JSON.stringify(v.slice(0, 4)) : v);
    }
  }
}

/* ───────── report errors ───────── */
const errs = new Map();
for (const s of SSDATA.sheets) {
  const sid = hf.getSheetId(s.name);
  const vals = hf.getSheetValues(sid);
  vals.forEach((row, r) => row.forEach((v, c) => {
    if (v && typeof v === 'object' && v.type) {
      const x = s.peek(r + 1, c + 1);
      const f = x && x.f ? x.f : '(spilled)';
      const key = s.name + ' ' + v.type + ' ' + (v.message || '');
      if (!errs.has(key)) errs.set(key, []);
      errs.get(key).push(`${numToCol(c + 1)}${r + 1}: ${f.slice(0, 160)}`);
    }
  }));
}
console.log(`\nError groups: ${errs.size}`);
for (const [k, list] of errs) console.log(`  ✗ ${k}  (${list.length} cells)\n      e.g. ${list[0]}`);

/* ───────── spot checks ───────── */
function val(sheet, a1) { const sid = hf.getSheetId(sheet); return hf.getCellValue(hf.simpleCellAddressFromString(a1, sid)); }
const checks = [
  ['Calc', 'B2'], ['Calc', 'B6'], ['Calc', 'B8'], ['Calc', 'B9'],
  ['Dashboard', 'C6'], ['Dashboard', 'C7'], ['Dashboard', 'H6'], ['Dashboard', 'C9'], ['Dashboard', 'C10'], ['Dashboard', 'F9'], ['Dashboard', 'F10'],
  ['Dashboard', 'B23'], ['Dashboard', 'C23'], ['Dashboard', 'C24'], ['Dashboard', 'F23'], ['Dashboard', 'G23'], ['Dashboard', 'J17'], ['Dashboard', 'L17'],
  ['Dashboard', 'J31'], ['Dashboard', 'L31'], ['Dashboard', 'C38'], ['Dashboard', 'B38'], ['Dashboard', 'G38'], ['Dashboard', 'N38'], ['Dashboard', 'N39'], ['Dashboard', 'N42'], ['Dashboard', 'N47'],
  ['Day', 'G6'], ['Day', 'I6'], ['Day', 'C12'], ['Day', 'C14'], ['Day', 'E10'], ['Day', 'F10'], ['Day', 'F11'], ['Day', 'F17'], ['Day', 'F24'], ['Day', 'E24'], ['Day', 'I25'], ['Day', 'J25'],
  ['Week', 'D6'], ['Week', 'F6'], ['Week', 'B8'], ['Week', 'E12'], ['Week', 'E13'], ['Week', 'B47'],
  ['Calendar', 'F6'], ['Calendar', 'B8'], ['Calendar', 'B9'],
  ['Budget', 'B9'], ['Budget', 'C9'], ['Budget', 'E9'], ['Budget', 'B10'], ['Budget', 'D15'], ['Budget', 'D33'], ['Budget', 'E10'],
  ['Goals', 'B6'], ['Goals', 'C8'], ['Goals', 'E8'], ['Goals', 'E35'],
  ['Habits Mar', 'B6'], ['Habits Mar', 'AI6'], ['Habits Mar', 'C23'], ['Habits Mar', 'C8'],
  ['Month', 'F34'], ['Month', 'G34'], ['Month', 'J34'], ['Month', 'J37'],
  ['Year', 'B6'], ['Year', 'E17'], ['Year', 'F19'], ['Wellness', 'P12'], ['Savings', 'V7'], ['Debt', 'X7'], ['Debt', 'Y7'],
  ['Bills', 'T7'], ['Bills', 'C39'], ['Contacts', 'J24'], ['Reviews', 'D25'], ['Money Year', 'C9'], ['Transactions', 'K9'], ['Lists', 'F2'], ['Lists', 'F12'],
];
console.log('\nSpot checks (today = ' + process.env.MOCK_TODAY + '):');
for (const [s, a] of checks) {
  let v = val(s, a);
  if (v && typeof v === 'object') v = '#' + v.type;
  console.log(`  ${s}!${a} = ${JSON.stringify(v)}`);
}

module.exports = { hf };
fs.writeFileSync(path.join(OUT, 'values.json'), JSON.stringify(SSDATA.sheets.map(s => ({ name: s.name, values: hf.getSheetValues(hf.getSheetId(s.name)) })), (k, v) => (v && typeof v === 'object' && v.type ? '#' + v.type : v)));
require('./render.js').renderAll(SSDATA, hf, OUT, { TY, TM, TD });

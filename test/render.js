// Renders each sheet (with HyperFormula-computed values) to static HTML for visual QA.
'use strict';
const fs = require('fs');
const path = require('path');

const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONF = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DOWF = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function fmtDate(v, f) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
  const D = d.getUTCDate(), M = d.getUTCMonth(), Y = d.getUTCFullYear(), W = d.getUTCDay();
  return f.replace(/dddd|ddd|dd|d|mmmm|mmm|yyyy|yy/g, t => ({ dddd: DOWF[W], ddd: DOW[W], dd: String(D).padStart(2, '0'), d: D, mmmm: MONF[M], mmm: MON[M], yyyy: Y, yy: String(Y).slice(2) })[t]);
}
function fmtTime(v, f) {
  const mins = Math.round((v % 1) * 1440), h = Math.floor(mins / 60), m = mins % 60, h12 = ((h + 11) % 12) + 1, ap = h < 12 ? 'am' : 'pm';
  if (!/am\/pm/i.test(f)) return `${h}:${String(m).padStart(2, '0')}`;
  return f.includes('mm') ? `${h12}:${String(m).padStart(2, '0')} ${ap}` : `${h12} ${ap}`;
}
function fmt(v, f) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'object') return '#' + (v.type || 'ERR');
  if (typeof v !== 'number' || !f) return String(v);
  if (f === '@') return String(v);
  if (/%/.test(f)) return (v * 100).toFixed(/0\.0/.test(f) ? 1 : 0) + '%';
  if (/h:mm|h am/.test(f)) return fmtTime(v, f);
  if (/[dmy]/.test(f.replace(/"[^"]*"/g, ''))) return fmtDate(v, f.replace(/"[^"]*"/g, ''));
  const cur = /"([^"]+)"#/.exec(f), suffix = /0"([^"]+)"$/.exec(f);
  const dec = /\.(0+)/.exec(f.split(';')[0]);
  let s = Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: dec ? dec[1].length : 0, maximumFractionDigits: dec ? dec[1].length : 0 });
  if (!/#,##/.test(f)) s = s.replace(/,/g, '');
  return (v < 0 ? '-' : '') + (cur ? cur[1] : '') + s + (suffix ? suffix[1] : '');
}

function renderSheet(s, hf, opts) {
  const sid = hf.getSheetId(s.name);
  const vals = hf.getSheetValues(sid);
  const maxR = Math.min(s.rows, opts.maxRows || 80), maxC = s.cols;
  const covered = new Set(), span = new Map();
  for (const m of s.merges) {
    span.set(m.r + ',' + m.c, m);
    for (let i = 0; i < m.nr; i++) for (let j = 0; j < m.nc; j++) if (i || j) covered.add((m.r + i) + ',' + (m.c + j));
  }
  const w = c => s.colW[c] || 100, h = r => s.rowH[r] || 21;
  let html = `<table style="border-collapse:collapse;table-layout:fixed;width:${Array.from({ length: maxC }, (_, i) => w(i + 1)).reduce((a, b) => a + b, 0)}px">`;
  html += '<colgroup>' + Array.from({ length: maxC }, (_, i) => `<col style="width:${w(i + 1)}px">`).join('') + '</colgroup>';
  for (let r = 1; r <= maxR; r++) {
    html += `<tr style="height:${h(r)}px">`;
    for (let c = 1; c <= maxC; c++) {
      const k = r + ',' + c;
      if (covered.has(k)) continue;
      const x = s.peek(r, c) || { fmt: {}, v: '' };
      const f = x.fmt || {};
      const m = span.get(k);
      const st = [`background:${f.bg || '#fff'}`, `color:${f.color || '#222'}`, `font-size:${(f.size || 10) * 1.33}px`,
        `font-weight:${f.weight === 'bold' ? 700 : 400}`, `text-align:${f.halign || 'left'}`, `vertical-align:${f.valign || 'bottom'}`,
        `white-space:${f.wrap ? 'normal' : 'nowrap'}`, 'overflow:hidden', 'padding:0 3px', 'font-family:Inter,Arial,sans-serif'];
      if (f.style === 'italic') st.push('font-style:italic');
      const b = f.border || {};
      if (b.b) st.push('border-bottom:1px solid #E7E4DE'); if (b.t) st.push('border-top:1px solid #E7E4DE');
      if (b.l) st.push('border-left:1px solid #E7E4DE'); if (b.r) st.push('border-right:1px solid #E7E4DE');
      let v = vals[r - 1] ? vals[r - 1][c - 1] : null;
      let content;
      const dv = s.dv.get(s.key(r, c));
      if (dv && dv.type === 'checkbox') content = v === true ? '☑' : '☐';
      else if (x.f && /SPARKLINE\(/.test(x.f) && typeof v === 'number') {
        const col = (/"color1","(#[0-9A-Fa-f]{6})"/.exec(x.f) || [])[1] || '#8DBA89';
        content = `<div style="height:8px;width:${Math.max(0, Math.min(1, v)) * 100}%;background:${col};border-radius:4px"></div>`;
      } else if (x.rich) content = esc(x.v);
      else content = esc(fmt(v, f.numfmt)).replace(/\n/g, '<br>');
      // Sheets lets unwrapped, unclipped text overflow into empty cells on the right
      if (!m && !f.wrap && f.wrapStrategy !== 'CLIP' && content && !/^<div/.test(content) && (f.halign || 'left') === 'left') {
        let room = w(c);
        for (let cc = c + 1; cc <= maxC; cc++) {
          const nv = vals[r - 1] ? vals[r - 1][cc - 1] : null;
          const nx = s.peek(r, cc);
          if ((nv !== null && nv !== undefined && nv !== '') || covered.has(r + ',' + cc) || span.has(r + ',' + cc) || (nx && nx.rich)) break;
          room += w(cc);
        }
        content = `<div style="position:relative;z-index:2;width:${room - 6}px;overflow:hidden">${content}</div>`;
        st[st.indexOf('overflow:hidden')] = 'overflow:visible';
      }
      html += `<td${m ? ` colspan="${m.nc}" rowspan="${m.nr}"` : ''} style="${st.join(';')}">${content}</td>`;
    }
    html += '</tr>';
  }
  html += '</table>';
  // charts
  const left = c => { let x = 0; for (let i = 1; i < c; i++) x += w(i); return x; };
  const top = r => { let y = 0; for (let i = 1; i < r; i++) y += h(i); return y; };
  const charts = s.charts.map(ch => `<div style="position:absolute;left:${left(ch.pos[1])}px;top:${top(ch.pos[0])}px;width:${ch.opts.width}px;height:${ch.opts.height}px;
    border:1px dashed #A291D8;background:rgba(255,255,255,.85);font:12px Inter,Arial;padding:6px;box-sizing:border-box">
    <b>${esc(ch.opts.title || '')}</b><br><span style="color:#888">${ch.type} chart · ${ch.ranges.join(', ')}</span></div>`).join('');
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(s.name)}</title></head>
<body style="margin:0;background:#ddd"><div style="position:relative;display:inline-block">${html}${charts}</div></body></html>`;
}

function renderAll(SSDATA, hf, out, opts) {
  const dir = path.join(out, 'html');
  fs.mkdirSync(dir, { recursive: true });
  for (const s of SSDATA.sheets) {
    const maxRows = { Goals: 130, Month: 60, Dashboard: 68, 'Start Here': 86, Day: 40, Week: 56, Budget: 64, Reviews: 42 }[s.name] || 60;
    fs.writeFileSync(path.join(dir, s.name.replace(/ /g, '_') + '.html'), renderSheet(s, hf, { maxRows }));
  }
  console.log('HTML previews in', dir);
}
module.exports = { renderAll };

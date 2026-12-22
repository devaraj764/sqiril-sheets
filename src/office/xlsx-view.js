// Copied from Sqiril Copilot (packages/core/lib/brain/xlsx-view.js, MIT) so this app runs on its own, with one addition: each cell also carries its raw
// value and number format (the editor needs the number, not the text Excel would show). Keep in step with it.
// An Excel workbook for the viewer, the way Excel would show it: values formatted by their number format (dates as dates, 0.5 as 50%),
// plus fills, fonts, borders, alignment, column widths, row heights and merged cells. No dependencies: .xlsx is a zip of XML.
// Formulas are not calculated: the value Excel saved is shown, and the formula is kept for the formula bar. Best effort, never throws
// out of `workbook` (it returns null when the file is not readable).
import { unzip } from './extract.js';
import { calculate } from './calc.js';
import { chartsOf } from './chart.js';

const MAX_ROWS = 2000, MAX_COLS = 80, MAX_CELLS = 25000, MAX_SHEETS = 30;
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const decode = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => {
  if (e[0] === '#') { const c = e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return c > 0 && c < 0x110000 ? String.fromCodePoint(c) : ''; }
  return ENT[e] ?? m;
});
const attr = (s, name) => new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(s)?.[1];
const flag = (x, tag) => { const m = new RegExp(`<${tag}(?:\\s+val="([^"]*)")?\\s*/?>`).exec(x); return !!m && m[1] !== '0' && m[1] !== 'false'; };
const section = (xml, tag) => new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`).exec(xml)?.[1] ?? '';
const items = (xml, tag) => [...xml.matchAll(new RegExp(`<${tag}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${tag}>)`, 'g'))].map((m) => ({ attrs: m[1], body: m[2] ?? '' }));

/** "A" = 0, "B" = 1, "AA" = 26 */
const colIndex = (ref) => { let n = 0; for (const ch of /^[A-Z]+/.exec(ref)?.[0] ?? '') n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const rowIndex = (ref) => Number(/\d+/.exec(ref)?.[0] ?? 1) - 1;

// --- colours -------------------------------------------------------------------------------------------------------
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080'];
function themeColours(xml) {
  const s = section(xml ?? '', 'a:clrScheme');
  const get = (n) => { const b = section(s, `a:${n}`); return /(?:lastClr|val)="([0-9A-Fa-f]{6})"/.exec(b)?.[1] ?? null; };
  // Excel's theme index order puts the two light/dark pairs the other way round.
  return [get('lt1') ?? 'FFFFFF', get('dk1') ?? '000000', get('lt2') ?? 'EEECE1', get('dk2') ?? '1F497D', ...['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n) => get(n) ?? '808080')];
}
function tinted(hex, tint) {
  if (!tint) return hex;
  const ch = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  return ch.map((c) => Math.round(tint > 0 ? c + (255 - c) * tint : c * (1 + tint)).toString(16).padStart(2, '0')).join('');
}
function colourOf(xml, theme) {
  if (!xml) return '';
  const a = /<(?:color|fgColor|bgColor)\b([^>]*)\/?>/.exec(xml)?.[1];
  if (!a) return '';
  const rgb = attr(a, 'rgb'), th = attr(a, 'theme'), ix = attr(a, 'indexed'), tint = Number(attr(a, 'tint') ?? 0);
  if (rgb && /^[0-9A-Fa-f]{8}$/.test(rgb)) return `#${tinted(rgb.slice(2), tint)}`;
  if (th !== undefined && theme[Number(th)]) return `#${tinted(theme[Number(th)], tint)}`;
  if (ix !== undefined && INDEXED[Number(ix)]) return `#${INDEXED[Number(ix)]}`;
  return '';
}

// --- number formats ------------------------------------------------------------------------------------------------
const BUILTIN = { 0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 14: 'dd mmm yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'dd mmm yyyy h:mm', 37: '#,##0;(#,##0)', 38: '#,##0;(#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;(#,##0.00)', 41: '#,##0', 42: '#,##0', 43: '#,##0.00', 44: '#,##0.00', 45: 'mm:ss', 46: 'h:mm:ss', 47: 'mm:ss.0', 48: '0.0E+0', 49: '@' };
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/** Pieces of a format section: quoted text, escaped characters and [..] tags are literal or dropped, the rest is format letters. */
function pieces(code) {
  const out = []; let cur = '', i = 0;
  const flush = () => { if (cur) { out.push({ f: cur }); cur = ''; } };
  while (i < code.length) {
    const ch = code[i];
    if (ch === '"') { const e = code.indexOf('"', i + 1); flush(); out.push({ lit: code.slice(i + 1, e < 0 ? code.length : e) }); i = e < 0 ? code.length : e + 1; }
    else if (ch === '\\' || ch === '_') { flush(); out.push({ lit: ch === '_' ? ' ' : code[i + 1] ?? '' }); i += 2; }
    else if (ch === '*') { flush(); i += 2; }
    else if (ch === '[') {
      const e = code.indexOf(']', i); const tag = code.slice(i + 1, e < 0 ? code.length : e);
      const cur$ = /^\$([^-\]]*)/.exec(tag);
      if (cur$) { flush(); out.push({ lit: cur$[1] }); } else if (/^(h+|m+|s+)$/i.test(tag)) cur += tag[0]; // elapsed time [h]
      i = e < 0 ? code.length : e + 1;
    } else { cur += ch; i++; }
  }
  flush();
  return out;
}
const isDateCode = (code) => pieces(code).some((p) => p.f && /[ymdhs]/i.test(p.f.replace(/General|E[+-]/gi, '')) );

function dateText(v, parts, d1904) {
  const t = new Date((d1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) + Math.round(v * 86400000));
  const Y = t.getUTCFullYear(), M = t.getUTCMonth(), D = t.getUTCDate(), W = t.getUTCDay(), h = t.getUTCHours(), mi = t.getUTCMinutes(), s = t.getUTCSeconds();
  const ampm = parts.some((p) => p.f && /AM\/PM|A\/P/i.test(p.f));
  const toks = [];
  for (const p of parts) {
    if (p.lit !== undefined) { toks.push({ lit: p.lit }); continue; }
    for (const m of p.f.matchAll(/AM\/PM|A\/P|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|\.0+|[^a-z]+/gi)) toks.push(/^[a-z]/i.test(m[0]) || /^\.0/.test(m[0]) ? { t: m[0] } : { lit: m[0] });
  }
  const sig = toks.filter((x) => x.t);
  const out = toks.map((tk, n) => {
    if (tk.lit !== undefined) return tk.lit;
    const t0 = tk.t, l = t0.toLowerCase();
    if (l === 'yyyy') return String(Y).padStart(4, '0');
    if (l === 'yy') return String(Y % 100).padStart(2, '0');
    if (l[0] === 'm') {
      const at = sig.indexOf(tk), prev = sig[at - 1]?.t?.toLowerCase(), next = sig[at + 1]?.t?.toLowerCase();
      if (l.length <= 2 && ((prev && prev[0] === 'h') || (next && next[0] === 's'))) return l === 'mm' ? String(mi).padStart(2, '0') : String(mi);
      return l === 'mmmmm' ? MONTHS[M][0] : l === 'mmmm' ? MONTHS[M] : l === 'mmm' ? MONTHS[M].slice(0, 3) : l === 'mm' ? String(M + 1).padStart(2, '0') : String(M + 1);
    }
    if (l === 'dddd') return DAYS[W];
    if (l === 'ddd') return DAYS[W].slice(0, 3);
    if (l === 'dd') return String(D).padStart(2, '0');
    if (l === 'd') return String(D);
    if (l[0] === 'h') { const hh = ampm ? (h % 12 || 12) : h; return l === 'hh' ? String(hh).padStart(2, '0') : String(hh); }
    if (l === 'ss') return String(s).padStart(2, '0');
    if (l === 's') return String(s);
    if (l === 'am/pm') return h < 12 ? 'AM' : 'PM';
    if (l === 'a/p') return h < 12 ? 'A' : 'P';
    return t0;
  });
  void toks;
  return out.join('');
}

function general(v) {
  if (!Number.isFinite(v)) return String(v);
  if (v !== 0 && (Math.abs(v) >= 1e11 || Math.abs(v) < 1e-9)) return v.toExponential(5).replace(/\.?0+e/, 'e').replace('e+', 'E+').replace('e-', 'E-');
  return String(Number(v.toPrecision(10)));
}

function numberText(v, parts) {
  const pct = parts.some((p) => p.f?.includes('%'));
  let x = Math.abs(pct ? v * 100 : v);
  const fmt = parts.map((p) => p.f ?? '').join('');
  const run = /[#0?,.]+/.exec(fmt.replace(/E[+-]/i, 'E'));
  let before = '', after = '', core = '';
  if (!run) return parts.map((p) => p.lit ?? p.f?.replace('%', '') ?? '').join('');
  let seenRun = false;
  for (const p of parts) {
    if (p.lit !== undefined) { (seenRun ? (after += p.lit) : (before += p.lit)); continue; }
    let rest = p.f;
    while (rest) {
      const m = /[#0?,.]+/.exec(rest);
      if (!m || seenRun && !m) { (seenRun ? (after += rest.replace(/%/g, pct ? '%' : '')) : (before += rest)); break; }
      if (seenRun) { after += rest.replace(/%/g, '%'); break; }
      before += rest.slice(0, m.index).replace(/General/i, ''); core = m[0]; seenRun = true; rest = rest.slice(m.index + m[0].length);
      if (rest) { after += rest; break; }
    }
  }
  const dot = core.indexOf('.');
  const intPart = dot < 0 ? core : core.slice(0, dot), decPart = dot < 0 ? '' : core.slice(dot + 1);
  const decMax = (decPart.match(/[0#?]/g) ?? []).length, decMin = (decPart.match(/0/g) ?? []).length;
  const group = /\d|#|0/.test(intPart) && intPart.includes(',');
  const minInt = (intPart.match(/0/g) ?? []).length;
  if (/E[+-]/i.test(fmt)) return (v < 0 ? '-' : '') + before + Math.abs(v).toExponential(decMax).replace('e+', 'E+').replace('e-', 'E-') + after;
  let s = x.toFixed(Math.min(decMax, 15));
  if (decMax > decMin) { let [i, d = ''] = s.split('.'); while (d.length > decMin && d.endsWith('0')) d = d.slice(0, -1); s = d ? `${i}.${d}` : i; }
  let [i, d] = s.split('.');
  i = i.padStart(minInt, '0'); if (i === '0' && !minInt && x < 1 && decMax) i = '';
  if (group) i = i.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return before + (i || (d ? '' : '0')) + (d ? `.${d}` : '') + after;
}

/** The text Excel would show for a number in a given format code. */
export function formatNumber(v, code, d1904 = false) {
  if (!code || /^general$/i.test(code)) return general(v);
  if (code === '@') return general(v);
  const secs = []; { let cur = '', q = false; for (const ch of code) { if (ch === '"') q = !q; if (ch === ';' && !q) { secs.push(cur); cur = ''; } else cur += ch; } secs.push(cur); }
  let use = secs[0], val = v, sign = '';
  if (v < 0 && secs.length > 1) { use = secs[1]; val = -v; } else if (v === 0 && secs.length > 2) use = secs[2]; else if (v < 0) sign = '-';
  const parts = pieces(use);
  if (isDateCode(use) && !/^[\s]*$/.test(use)) return dateText(val, parts, d1904);
  if (!parts.some((p) => p.f && /[#0?]/.test(p.f))) return sign + parts.map((p) => p.lit ?? p.f).join('');
  return sign + numberText(val, parts);
}

// --- styles ----------------------------------------------------------------------------------------------------------
const EDGE = { thin: '1px solid', hair: '1px solid', medium: '2px solid', thick: '3px solid', dotted: '1px dotted', dashed: '1px dashed', double: '3px double', mediumDashed: '2px dashed', dashDot: '1px dashed', mediumDashDot: '2px dashed', dashDotDot: '1px dashed' };

function readStyles(xml, theme) {
  const fmts = {};
  for (const n of items(xml, 'numFmt')) fmts[attr(n.attrs, 'numFmtId')] = decode(attr(n.attrs, 'formatCode') ?? '');
  const fonts = items(section(xml, 'fonts'), 'font').map((f) => ({ b: flag(f.body, 'b'), i: flag(f.body, 'i'), u: flag(f.body, 'u'), st: flag(f.body, 'strike'), c: colourOf(f.body, theme), sz: Number(attr(/<sz\b([^>]*)\/?>/.exec(f.body)?.[1] ?? '', 'val') ?? 0) }));
  const fills = items(section(xml, 'fills'), 'fill').map((f) => {
    const pf = /<patternFill\b([^>]*)/.exec(f.body)?.[1] ?? '';
    return attr(pf, 'patternType') === 'solid' ? colourOf(/<fgColor\b[^>]*\/?>/.exec(f.body)?.[0], theme) : '';
  });
  const borders = items(section(xml, 'borders'), 'border').map((b) => {
    const edge = (side) => {
      const e = new RegExp(`<${side}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${side}>)`).exec(b.body);
      const st = e && attr(e[1], 'style');
      return st && EDGE[st] ? `${EDGE[st]} ${colourOf(e[2], theme) || '#000000'}` : '';
    };
    return { bt: edge('top'), bb: edge('bottom'), bl: edge('left'), br: edge('right') };
  });
  const list = [], seen = new Map(), xfs = [];
  for (const x of items(section(xml, 'cellXfs'), 'xf')) {
    const id = attr(x.attrs, 'numFmtId') ?? '0', f = fonts[Number(attr(x.attrs, 'fontId') ?? 0)] ?? {}, bg = fills[Number(attr(x.attrs, 'fillId') ?? 0)] ?? '', bd = borders[Number(attr(x.attrs, 'borderId') ?? 0)] ?? {};
    const al = /<alignment\b([^>]*)/.exec(x.body)?.[1] ?? '';
    const st = {};
    if (f.b) st.b = 1; if (f.i) st.i = 1; if (f.u) st.u = 1; if (f.st) st.st = 1;
    if (f.c && f.c !== '#000000') st.c = f.c; if (f.sz && f.sz !== 11) st.sz = f.sz; if (bg && bg.toLowerCase() !== '#ffffff') st.bg = bg;
    const h = attr(al, 'horizontal'), v = attr(al, 'vertical');
    if (h && h !== 'general') st.h = h === 'centerContinuous' ? 'center' : h; if (v && v !== 'bottom') st.v = v;
    if (attr(al, 'wrapText') === '1') st.w = 1; if (Number(attr(al, 'indent') ?? 0)) st.ind = Number(attr(al, 'indent'));
    for (const k of ['bt', 'bb', 'bl', 'br']) if (bd[k]) st[k] = bd[k];
    const key = JSON.stringify(st);
    if (!seen.has(key)) { seen.set(key, list.length); list.push(st); }
    xfs.push({ style: seen.get(key), code: fmts[id] ?? BUILTIN[id] ?? 'General', look: st });
  }
  return { styles: list, xfs };
}

// --- sheets ----------------------------------------------------------------------------------------------------------
const csvCell = (s) => (/[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);

function readSheet(xml, name, shared, xfs, d1904, budget) {
  const defW = Number(attr(/<sheetFormatPr\b([^>]*)/.exec(xml)?.[1] ?? '', 'defaultColWidth') ?? 0) || 8.43;
  const defH = Number(attr(/<sheetFormatPr\b([^>]*)/.exec(xml)?.[1] ?? '', 'defaultRowHeight') ?? 0) || 15;
  const widthPx = (w) => Math.round(w * 7 + 5);
  const widths = [];
  for (const c of items(section(xml, 'cols'), 'col')) {
    const lo = Number(attr(c.attrs, 'min')) - 1, hi = Math.min(Number(attr(c.attrs, 'max')) - 1, MAX_COLS - 1), w = Number(attr(c.attrs, 'width') ?? defW);
    for (let i = lo; i <= hi; i++) widths[i] = attr(c.attrs, 'hidden') === '1' ? 0 : widthPx(w);
  }
  const rows = []; let maxR = -1, maxC = -1, cut = false;
  for (const r of items(section(xml, 'sheetData'), 'row')) {
    const ri = Number(attr(r.attrs, 'r') ?? rows.length + 1) - 1;
    if (ri >= MAX_ROWS) { cut = true; break; }
    if (attr(r.attrs, 'hidden') === '1') continue;
    const ht = Number(attr(r.attrs, 'ht') ?? 0), cells = [];
    for (const c of items(r.body, 'c')) {
      const ref = attr(c.attrs, 'r'), ci = ref ? colIndex(ref) : cells.length;
      if (ci >= MAX_COLS) { cut = true; continue; }
      const t = attr(c.attrs, 't'), xf = xfs[Number(attr(c.attrs, 's') ?? 0)] ?? { style: 0, code: 'General', look: {} };
      const v = /<v>([\s\S]*?)<\/v>/.exec(c.body)?.[1], f = /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(c.body)?.[1];
      let text = '', k = 0;
      if (t === 's' && v !== undefined) text = shared[Number(v)] ?? '';
      else if (t === 'inlineStr') text = decode([...c.body.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => m[1]).join(''));
      else if (t === 'str') text = decode(v ?? '');
      else if (t === 'b') { text = v === '1' ? 'TRUE' : 'FALSE'; k = 2; }
      else if (t === 'e') { text = decode(v ?? ''); k = 2; }
      else if (v !== undefined && v !== '') { const n = Number(v); if (Number.isFinite(n)) { text = formatNumber(n, xf.code, d1904); k = 1; } else text = decode(v); }
      const styled = !!xf.look && Object.keys(xf.look).some((x) => x === 'bg' || /^b[tblr]$/.test(x)); // an empty cell is kept only when it has a fill or a border
      if (!text && !styled && !f) continue; // a formula Excel has not calculated yet still has to be shown (and edited)
      if (budget.left-- <= 0) { cut = true; break; }
      // [column, shown text, style, kind (1 number, 2 boolean or error), formula or '', raw value, number format, formula not calculated yet]: the last three are added in this copy (the editor needs them).
      const raw = t === 's' || t === 'inlineStr' || t === 'str' ? text : t === 'b' ? v === '1' : t === 'e' ? text : (v !== undefined && v !== '' && Number.isFinite(Number(v)) ? Number(v) : text);
      cells.push([ci, text, xf.style, k, f ? decode(f).slice(0, 300) : '', raw, xf.code, !!f && v === undefined]);
      maxC = Math.max(maxC, ci);
    }
    if (cells.length || ht) { rows.push([ri, ht ? Math.round(ht * 1.333) : 0, cells]); maxR = Math.max(maxR, ri); }
  }
  const merges = items(section(xml, 'mergeCells'), 'mergeCell').map((m) => {
    const [a, b = a] = (attr(m.attrs, 'ref') ?? '').split(':');
    return a ? [rowIndex(a), colIndex(a), rowIndex(b), colIndex(b)] : null;
  }).filter((m) => m && m[0] <= MAX_ROWS && m[1] < MAX_COLS);
  for (const m of merges) { maxR = Math.max(maxR, Math.min(m[2], MAX_ROWS - 1)); maxC = Math.max(maxC, Math.min(m[3], MAX_COLS - 1)); }
  const nc = maxC + 1, wide = Array.from({ length: nc }, (_, i) => widths[i] ?? widthPx(defW));
  // a plain-text copy (formatted values) for the table view
  const grid = new Map();
  for (const [ri, , cells] of rows) for (const c of cells) { if (!grid.has(ri)) grid.set(ri, []); grid.get(ri)[c[0]] = c[1]; }
  const csv = [...grid.entries()].sort((a, b) => a[0] - b[0]).map(([, r]) => Array.from({ length: Math.max(nc, r.length) }, (_, i) => csvCell(r[i] ?? '')).join(',')).join('\n');
  return {
    name, csv, rows, merges, widths: wide, nrows: maxR + 1, ncols: nc, defH: Math.round(defH * 1.333),
    grid: attr(/<sheetView\b([^>]*)/.exec(xml)?.[1] ?? '', 'showGridLines') !== '0', ...(cut ? { cut: true } : {}),
  };
}

/** { styles, sheets } for an .xlsx buffer, or null. Sheets come in workbook order; hidden ones are left out. */
export function workbook(buf) {
  const z = unzip(buf, (n) => /^xl\/(workbook\.xml|styles\.xml|sharedStrings\.xml|_rels\/workbook\.xml\.rels|theme\/theme1\.xml|worksheets\/(?:_rels\/)?[^/]+\.(?:xml|rels)|drawings\/(?:_rels\/)?[^/]+\.(?:xml|rels)|charts\/chart\d+\.xml)$/.test(n));
  const wb = z['xl/workbook.xml']?.toString('utf8');
  if (!wb) return null;
  const rels = {}; for (const r of items(z['xl/_rels/workbook.xml.rels']?.toString('utf8') ?? '', 'Relationship')) rels[attr(r.attrs, 'Id')] = attr(r.attrs, 'Target');
  const theme = themeColours(z['xl/theme/theme1.xml']?.toString('utf8'));
  const { styles, xfs } = readStyles(z['xl/styles.xml']?.toString('utf8') ?? '', theme);
  if (!xfs.length) { xfs.push({ style: 0, code: 'General', look: {} }); if (!styles.length) styles.push({}); }
  const shared = items(z['xl/sharedStrings.xml']?.toString('utf8') ?? '', 'si').map((s) => decode([...s.body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => m[1]).join('')));
  const d1904 = /<workbookPr\b[^>]*date1904="(1|true)"/.test(wb);
  const budget = { left: MAX_CELLS }, sheets = [];
  for (const s of items(section(wb, 'sheets'), 'sheet').slice(0, MAX_SHEETS)) {
    if (/hidden/i.test(attr(s.attrs, 'state') ?? '')) continue;
    const target = rels[attr(s.attrs, 'r:id') ?? ''];
    const path = target ? (target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`) : '';
    const xml = z[path]?.toString('utf8');
    if (xml) sheets.push({ ...readSheet(xml, decode(attr(s.attrs, 'name') ?? `Sheet${sheets.length + 1}`), shared, xfs, d1904, budget), file: path });
  }
  if (sheets.length) calculate(sheets, (n, code) => formatNumber(n, code, d1904)); // fill in the formulas Excel never calculated (just typed ones)
  if (sheets.length) { try { const found = chartsOf(z, sheets); for (const sh of sheets) if (found[sh.file]) sh.charts = found[sh.file]; } catch { /* a chart that cannot be read is simply not drawn */ } }
  return sheets.length ? { styles, sheets } : null;
}

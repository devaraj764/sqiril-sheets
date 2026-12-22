// Changing a workbook's structure the way Excel does: insert and delete rows and columns, sort a range, copy or move cells, find and replace, and add, rename,
// move or delete sheets. Every formula that points at cells that move is rewritten (see refs.js), merged cells, column widths, drawings, conditional formatting,
// validation and named ranges follow, and a formula whose text changed has its saved result dropped so it is worked out again. Nothing here touches the disk.
import { unzip } from './extract.js';
import { zip } from './office.js';
import { parseRange } from './analyze.js';
import { parts, restructure, translate, moved, renamed, deletedSheet, colName } from './refs.js';
import { parseGrid, serializeGrid, formulaOf, withFormula, withoutResult, cellAt, putCell, clearCell } from './grid.js';

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
export const MAX_COUNT = 10000;

/** An open workbook: its parts, its sheets in order, and each sheet's cells once they have been read. Changes are collected and written by finish(). */
function open(buf) {
  const all = unzip(buf, () => true), names = Object.keys(all);
  const wbXml = all['xl/workbook.xml']?.toString('utf8');
  if (!wbXml) throw new Error('This is not an Excel file.');
  const rels = {};
  for (const m of (all['xl/_rels/workbook.xml.rels']?.toString('utf8') ?? '').matchAll(/<Relationship\b([^>]*?)\/?>/g)) { const id = /\bId="([^"]*)"/.exec(m[1])?.[1], t = /\bTarget="([^"]*)"/.exec(m[1])?.[1]; if (id && t) rels[id] = t.startsWith('/') ? t.slice(1) : `xl/${t.replace(/^\.\//, '')}`; }
  const sheets = [...wbXml.matchAll(/<sheet\b([^>]*?)\/>/g)].map((m) => ({ name: unesc(/\bname="([^"]*)"/.exec(m[1])?.[1] ?? ''), id: /\bsheetId="(\d+)"/.exec(m[1])?.[1], rid: /\br:id="([^"]*)"/.exec(m[1])?.[1], state: /\bstate="([^"]*)"/.exec(m[1])?.[1] ?? 'visible' }))
    .map((s) => ({ ...s, file: rels[s.rid] })).filter((s) => s.file && all[s.file]);
  let shared = null;
  const ctx = {
    all, names, sheets, wbXml: { v: wbXml }, grids: new Map(), dirty: new Set(),
    sheet(name) { const s = sheets.find((x) => x.name.toLowerCase() === String(name ?? sheets[0]?.name).toLowerCase()); if (!s) throw new Error(`No sheet called ${JSON.stringify(name)}. The sheets are: ${sheets.map((x) => x.name).join(', ')}.`); return s; },
    grid(s) { if (!ctx.grids.has(s.file)) ctx.grids.set(s.file, parseGrid(all[s.file].toString('utf8'))); return ctx.grids.get(s.file); },
    touch(s) { ctx.dirty.add(s.file); },
    strings() { if (!shared) shared = [...(all['xl/sharedStrings.xml']?.toString('utf8') ?? '').matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => unesc([...m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join(''))); return shared; },
  };
  return ctx;
}

/** Write the workbook back: the sheets that changed, a recalculation when it is opened, and no stale calculation chain. */
function finish(ctx) {
  const { all } = ctx; let names = ctx.names;
  for (const [file, g] of ctx.grids) if (ctx.dirty.has(file)) all[file] = Buffer.from(serializeGrid(g), 'utf8');
  let wb = ctx.wbXml.v;
  wb = /<calcPr\b/.test(wb) ? wb.replace(/<calcPr\b([^>]*?)(\/?)>/, (m, a, c) => `<calcPr${a.replace(/\sfullCalcOnLoad="[^"]*"/, '')} fullCalcOnLoad="1"${c}>`) : wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
  all['xl/workbook.xml'] = Buffer.from(wb, 'utf8');
  names = names.filter((n) => n !== 'xl/calcChain.xml');
  if (all['[Content_Types].xml']) all['[Content_Types].xml'] = Buffer.from(all['[Content_Types].xml'].toString('utf8').replace(/<Override\b[^>]*calcChain[^>]*\/>/g, ''), 'utf8');
  const rel = 'xl/_rels/workbook.xml.rels';
  if (all[rel]) all[rel] = Buffer.from(all[rel].toString('utf8').replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, ''), 'utf8');
  return zip(names.filter((n) => all[n]).map((n) => ({ name: n, data: all[n] })));
}

/** Run fn(text, homeSheetName) over every formula in the workbook: cells, conditional formatting and validation, named ranges and charts. */
function rewriteFormulas(ctx, fn) {
  for (const s of ctx.sheets) {
    if (!/^xl\/worksheets\//.test(s.file)) continue; // a chart sheet has no cells
    const g = ctx.grid(s); let changed = false;
    for (const row of g.rows.values()) for (const cell of row.cells.values()) {
      const f = formulaOf(cell.inner); if (!f) continue;
      const t = fn(f.text, s.name);
      if (t !== f.text) { const r = withoutResult(cell.attrs, withFormula(cell.inner, t)); cell.attrs = r.attrs; cell.inner = r.inner; changed = true; }
    }
    const each = (xml) => xml.replace(/<(formula1?|formula2)\b([^>]*)>([\s\S]*?)<\/\1>/g, (m, tag, a, body) => { const t = fn(unesc(body), s.name); if (t !== unesc(body)) changed = true; return `<${tag}${a}>${esc(t).replace(/&quot;/g, '"')}</${tag}>`; });
    const nb = each(g.before), na = each(g.after); g.before = nb; g.after = na;
    if (changed) ctx.touch(s);
  }
  ctx.wbXml.v = ctx.wbXml.v.replace(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g, (m, a, body) => `<definedName${a}>${esc(fn(unesc(body), '')).replace(/&quot;/g, '"')}</definedName>`);
  for (const n of ctx.names) if (/^xl\/charts\/chart\d+\.xml$/.test(n)) ctx.all[n] = Buffer.from(ctx.all[n].toString('utf8').replace(/<c:f>([\s\S]*?)<\/c:f>/g, (m, body) => `<c:f>${esc(fn(unesc(body), '')).replace(/&quot;/g, '"')}</c:f>`), 'utf8');
}

/**
 * After cells' values change (a sort, a move, a replace), the saved results of the formulas that read them are out of date, and so are those that read
 * those. Drop them all so they are worked out again. `boxes` are { sheet, c1, c2, r1, r2 } (0-based).
 */
function invalidate(ctx, boxes) {
  const hit = (ref, sheet, home) => boxes.some((b) => {
    if ((sheet ?? home).toLowerCase() !== b.sheet.toLowerCase()) return false;
    const lo = (a, c) => Math.min(a, c), hi = (a, c) => Math.max(a, c);
    if (ref.kind === 'cell') return ref.a.c >= b.c1 && ref.a.c <= b.c2 && ref.a.r >= b.r1 && ref.a.r <= b.r2;
    if (ref.kind === 'range') return !(hi(ref.a.c, ref.b.c) < b.c1 || lo(ref.a.c, ref.b.c) > b.c2 || hi(ref.a.r, ref.b.r) < b.r1 || lo(ref.a.r, ref.b.r) > b.r2);
    if (ref.kind === 'cols') return !(hi(ref.a.c, ref.b.c) < b.c1 || lo(ref.a.c, ref.b.c) > b.c2);
    return !(hi(ref.a.r, ref.b.r) < b.r1 || lo(ref.a.r, ref.b.r) > b.r2);
  });
  for (let pass = 0; pass < 50; pass++) {
    let more = false;
    for (const s of ctx.sheets) {
      if (!/^xl\/worksheets\//.test(s.file)) continue;
      const g = ctx.grid(s);
      for (const [n, row] of g.rows) for (const [c, cell] of row.cells) {
        const f = formulaOf(cell.inner); if (!f || !/<v>|<v\/>|\st="(str|b|e)"/.test(cell.inner + cell.attrs)) continue;
        if (!parts(f.text).some((p) => p.ref && hit(p.ref, p.sheet, s.name))) continue;
        const r = withoutResult(cell.attrs, cell.inner); cell.attrs = r.attrs; cell.inner = r.inner; ctx.touch(s); more = true;
        boxes.push({ sheet: s.name, c1: c, c2: c, r1: n - 1, r2: n - 1 });
      }
    }
    if (!more) break;
  }
}

const rangeOfBox = (b) => `${colName(b.c1)}${b.r1 + 1}:${colName(b.c2)}${b.r2 + 1}`;

/** Where a pair of range tokens ends up after a row or column change, or null when it is gone. */
function moveToken(tok, T, op) {
  const out = restructure(tok.replace(/\$/g, ''), T, T, op);
  if (/#REF!/.test(out)) return null;
  const [a, b] = out.split(':'); return b === a ? a : out;
}
function moveRefs(xml, T, op) {
  const list = (v) => v.split(/\s+/).filter(Boolean).map((t) => moveToken(t, T, op)).filter(Boolean).join(' ');
  xml = xml.replace(/<mergeCell\b[^>]*?\sref="([^"]+)"[^>]*\/>/g, (m, r) => { const n = moveToken(r, T, op); return n && n.includes(':') ? `<mergeCell ref="${n}"/>` : ''; });
  xml = xml.replace(/<mergeCells\b[^>]*?(?:\/>|>\s*<\/mergeCells>)/g, '').replace(/<mergeCells\b[^>]*>/, (m) => { const c = (xml.match(/<mergeCell\b/g) ?? []).length; return `<mergeCells count="${c}">`; });
  for (const tag of ['conditionalFormatting', 'dataValidation']) xml = xml.replace(new RegExp(`<${tag}\\b([^>]*?)\\ssqref="([^"]*)"([^>]*?)(?:/>|>[\\s\\S]*?</${tag}>)`, 'g'), (m, a, sq, b) => { const n = list(sq); return n ? m.replace(`sqref="${sq}"`, `sqref="${n}"`) : ''; });
  xml = xml.replace(/<dataValidations\b([^>]*?)>([\s\S]*?)<\/dataValidations>/g, (m, a, body) => { const c = (body.match(/<dataValidation\b/g) ?? []).length; return c ? `<dataValidations${a.replace(/\scount="\d+"/, '')} count="${c}">${body}</dataValidations>` : ''; });
  xml = xml.replace(/<hyperlink\b([^>]*?)\sref="([^"]*)"([^>]*?)\/>/g, (m, a, r, b) => { const n = moveToken(r, T, op); return n ? `<hyperlink${a} ref="${n}"${b}/>` : ''; });
  xml = xml.replace(/<autoFilter\b([^>]*?)\sref="([^"]*)"/g, (m, a, r) => { const n = moveToken(r, T, op); return `<autoFilter${a} ref="${n ?? r}"`; });
  return xml;
}
function moveCols(xml, op) { // <cols> widths follow their columns
  return xml.replace(/<cols\b[^>]*>([\s\S]*?)<\/cols>/, (m, body) => {
    const items = [...body.matchAll(/<col\b([^>]*?)\/>/g)].map((c) => ({ min: Number(/\smin="(\d+)"/.exec(c[1])[1]) - 1, max: Number(/\smax="(\d+)"/.exec(c[1])[1]) - 1, raw: c[1] })).map((c) => {
      const end = op.at + op.count - 1;
      if (op.kind === 'insert') return c.min >= op.at ? { ...c, min: c.min + op.count, max: c.max + op.count } : c;
      if (c.max < op.at) return c; if (c.min > end) return { ...c, min: c.min - op.count, max: c.max - op.count };
      if (c.min >= op.at && c.max <= end) return null;
      return { ...c, min: Math.min(c.min, op.at), max: c.max > end ? c.max - op.count : op.at - 1 };
    }).filter(Boolean);
    return items.length ? `<cols>${items.map((c) => `<col${c.raw.replace(/\smin="\d+"/, ` min="${c.min + 1}"`).replace(/\smax="\d+"/, ` max="${c.max + 1}"`)}/>`).join('')}</cols>` : '';
  });
}
function moveAnchors(ctx, s, op) { // pictures and charts sit at cell positions
  const rp = `${s.file.replace(/[^/]+$/, '_rels/')}${s.file.split('/').pop()}.rels`, rx = ctx.all[rp]?.toString('utf8') ?? '';
  const d = /<Relationship\b[^>]*Type="[^"]*\/drawing"[^>]*Target="([^"]*)"/.exec(rx)?.[1] ?? /<Relationship\b[^>]*Target="([^"]*)"[^>]*Type="[^"]*\/drawing"/.exec(rx)?.[1];
  if (!d) return;
  const dp = `xl/${d.replace(/^\.\.\//, '')}`; if (!ctx.all[dp]) return;
  const tag = op.axis === 'row' ? 'row' : 'col', end = op.at + op.count - 1;
  const one = (v) => (op.kind === 'insert' ? (v >= op.at ? v + op.count : v) : v < op.at ? v : v <= end ? op.at : v - op.count);
  ctx.all[dp] = Buffer.from(ctx.all[dp].toString('utf8').replace(new RegExp(`<xdr:${tag}>(\\d+)</xdr:${tag}>`, 'g'), (m, v) => `<xdr:${tag}>${Math.max(0, one(Number(v)))}</xdr:${tag}>`), 'utf8');
}

/** Insert or delete `count` rows or columns of a sheet at `at` (1-based row number, or a column letter's number via the tool). */
export function changeStructure(buf, sheetName, op) {
  if (!(op.count >= 1 && op.count <= MAX_COUNT)) throw new Error(`count is a number from 1 to ${MAX_COUNT}.`);
  const ctx = open(buf), s = ctx.sheet(sheetName), g = ctx.grid(s);
  const end = op.at + op.count - 1;
  if (op.axis === 'row') {
    const rows = new Map();
    for (const [n, row] of g.rows) { const r0 = n - 1; if (op.kind === 'delete' && r0 >= op.at && r0 <= end) continue; rows.set(op.kind === 'insert' ? (r0 >= op.at ? n + op.count : n) : (r0 > end ? n - op.count : n), row); }
    g.rows = rows;
  } else {
    for (const row of g.rows.values()) {
      const cells = new Map();
      for (const [c, cell] of row.cells) { if (op.kind === 'delete' && c >= op.at && c <= end) continue; cells.set(op.kind === 'insert' ? (c >= op.at ? c + op.count : c) : (c > end ? c - op.count : c), cell); }
      row.cells = cells;
    }
    g.before = moveCols(g.before, op);
  }
  g.before = g.before.replace(/<dimension\b[^>]*\/>/, ''); g.after = moveRefs(g.after, s.name, op); ctx.touch(s);
  moveAnchors(ctx, s, op);
  rewriteFormulas(ctx, (f, home) => restructure(f, home, s.name, op));
  return finish(ctx);
}

/* ---------- values (for sorting and finding) ---------- */

/** What a cell holds, as { n: number | null, s: text | null }: blank when both are null. */
export function valueOf(cell, strings) {
  if (!cell) return { n: null, s: null };
  const t = /\st="(\w+)"/.exec(cell.attrs)?.[1], v = /<v>([\s\S]*?)<\/v>/.exec(cell.inner)?.[1];
  if (t === 's') return v === undefined ? { n: null, s: null } : { n: null, s: strings[Number(v)] ?? '' };
  if (t === 'inlineStr') return { n: null, s: unesc([...cell.inner.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => m[1]).join('')) };
  if (t === 'str') return { n: null, s: unesc(v ?? '') };
  if (t === 'b') return { n: null, s: v === '1' ? 'TRUE' : 'FALSE' };
  if (t === 'e') return { n: null, s: unesc(v ?? '') };
  if (v === undefined || v === '') return { n: null, s: null };
  const n = Number(v); return Number.isFinite(n) ? { n, s: null } : { n: null, s: unesc(v) };
}

const collator = new Intl.Collator('en', { sensitivity: 'base', numeric: false });
const compare = (a, b, dir) => { // numbers, then text, then blanks last (whatever the direction)
  const rank = (x) => (x.n !== null ? 0 : x.s !== null && x.s !== '' ? 1 : 2);
  const ra = rank(a), rb = rank(b);
  if (ra === 2 || rb === 2) return ra - rb;
  if (ra !== rb) return dir * (ra - rb);
  return dir * (ra === 0 ? a.n - b.n : collator.compare(a.s, b.s));
};

/** Sort the rows of a range by one or more columns, moving the cells of the range together. keys: [{ col (0-based), desc }]. */
export function sortRange(buf, sheetName, range, keys, header = true) {
  const box = parseRange(range); if (!box) throw new Error('Give a range like A1:D20.');
  if (!keys?.length) throw new Error('Say which column to sort by.');
  const ctx = open(buf), s = ctx.sheet(sheetName), g = ctx.grid(s), strings = ctx.strings();
  const first = box.r1 + (header ? 1 : 0), last = box.r2;
  if (last <= first) throw new Error('There is nothing to sort: the range needs at least two rows of data.');
  for (const k of keys) if (k.col < box.c1 || k.col > box.c2) throw new Error(`${colName(k.col)} is outside ${range}.`);
  const rows = [];
  for (let r = first; r <= last; r++) { const cells = new Map(); for (let c = box.c1; c <= box.c2; c++) { const cell = cellAt(g, r + 1, c); if (cell) cells.set(c, cell); } rows.push({ r, cells, keys: keys.map((k) => valueOf(cells.get(k.col), strings)) }); }
  const order = rows.map((x, i) => ({ ...x, i })).sort((a, b) => { for (let k = 0; k < keys.length; k++) { const d = compare(a.keys[k], b.keys[k], keys[k].desc ? -1 : 1); if (d) return d; } return a.i - b.i; });
  let any = false;
  order.forEach((row, i) => {
    const target = first + i; if (row.r !== target) any = true;
    for (let c = box.c1; c <= box.c2; c++) clearCell(g, target + 1, c);
    for (const [c, cell] of row.cells) {
      const f = formulaOf(cell.inner);
      if (f && target !== row.r) { const t = translate(f.text, target - row.r, 0), r = t === f.text ? cell : withoutResult(cell.attrs, withFormula(cell.inner, t)); putCell(g, target + 1, c, { attrs: r.attrs, inner: r.inner }); } else putCell(g, target + 1, c, cell);
    }
  });
  if (!any) return { buf, changed: false };
  ctx.touch(s); invalidate(ctx, [{ sheet: s.name, c1: box.c1, c2: box.c2, r1: first, r2: last }]);
  return { buf: finish(ctx), changed: true };
}

/** Copy or move a block of cells to another place (maybe another sheet). `to` is the destination's top-left cell, like "F2". */
export function copyRange(buf, fromSheet, range, toSheet, to, move = false) {
  const box = parseRange(range), dest = parseRange(to); if (!box || !dest) throw new Error('Give a range like A1:C5 and a destination cell like F2.');
  const ctx = open(buf), a = ctx.sheet(fromSheet), b = ctx.sheet(toSheet ?? fromSheet), ga = ctx.grid(a), gb = ctx.grid(b);
  if (move && a !== b) throw new Error('Moving cells to another sheet is not supported yet: copy them there, then clear the originals.');
  const dr = dest.r1 - box.r1, dc = dest.c1 - box.c1;
  if (box.c2 + dc > 16383 || box.r2 + dr > 1048575 || dest.r1 < 0 || dest.c1 < 0) throw new Error('That would go off the edge of the sheet.');
  const snap = [];
  for (let r = box.r1; r <= box.r2; r++) for (let c = box.c1; c <= box.c2; c++) snap.push({ r, c, cell: cellAt(ga, r + 1, c) });
  if (move) for (const x of snap) clearCell(ga, x.r + 1, x.c);
  for (const x of snap) {
    const r = x.r + dr, c = x.c + dc; clearCell(gb, r + 1, c);
    if (!x.cell) continue;
    const f = formulaOf(x.cell.inner);
    if (f && !move) { const t = translate(f.text, dr, dc), res = withoutResult(x.cell.attrs, withFormula(x.cell.inner, t)); putCell(gb, r + 1, c, { attrs: res.attrs, inner: res.inner }); } else putCell(gb, r + 1, c, { ...x.cell });
  }
  ctx.touch(a); ctx.touch(b);
  if (move) rewriteFormulas(ctx, (f, home) => moved(f, home, a.name, box, dr, dc));
  invalidate(ctx, [{ sheet: b.name, c1: dest.c1, c2: dest.c1 + (box.c2 - box.c1), r1: dest.r1, r2: dest.r1 + (box.r2 - box.r1) }, ...(move ? [{ sheet: a.name, ...box }] : [])]);
  return finish(ctx);
}

/** Find (and with `replace`, replace) text in the cells of a sheet. Returns { buf, cells: [{ ref, was, now }] }; buf is the same file when nothing is replaced. */
export function findReplace(buf, sheetName, range, find, replace, { matchCase = false, whole = false, formulas = false } = {}) {
  if (typeof find !== 'string' || find === '') throw new Error('Say what to find.');
  const ctx = open(buf), s = ctx.sheet(sheetName), g = ctx.grid(s), strings = ctx.strings(), box = range ? parseRange(range) : null;
  const esc2 = find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), re = new RegExp(whole ? `^${esc2}$` : esc2, matchCase ? 'g' : 'gi');
  const hits = []; let changed = false;
  for (const [n, row] of g.rows) for (const [c, cell] of row.cells) {
    if (box && (n - 1 < box.r1 || n - 1 > box.r2 || c < box.c1 || c > box.c2)) continue;
    const ref = `${colName(c)}${n}`, f = formulaOf(cell.inner);
    if (f) {
      if (!formulas) continue;
      re.lastIndex = 0; if (!re.test(f.text)) continue; re.lastIndex = 0;
      const now = replace === undefined ? f.text : f.text.replace(re, () => replace);
      hits.push({ ref, was: `=${f.text}`, now: `=${now}` });
      if (replace !== undefined) { const r = withoutResult(cell.attrs, withFormula(cell.inner, now)); cell.attrs = r.attrs; cell.inner = r.inner; changed = true; }
      continue;
    }
    const v = valueOf(cell, strings), shown = v.s ?? (v.n !== null ? String(v.n) : null);
    if (shown === null) continue;
    re.lastIndex = 0; if (!re.test(shown)) continue; re.lastIndex = 0;
    const now = replace === undefined ? shown : shown.replace(re, () => replace);
    hits.push({ ref, was: shown, now });
    if (replace !== undefined && v.s !== null) { cell.attrs = cell.attrs.replace(/\st="\w+"/, '') + ' t="inlineStr"'; cell.inner = `<is><t xml:space="preserve">${esc(now)}</t></is>`; changed = true; }
    else if (replace !== undefined && /^-?\d+(\.\d+)?$/.test(now.trim())) { cell.inner = `<v>${now.trim()}</v>`; changed = true; }
    else if (replace !== undefined) { cell.attrs = cell.attrs.replace(/\st="\w+"/, '') + ' t="inlineStr"'; cell.inner = `<is><t xml:space="preserve">${esc(now)}</t></is>`; changed = true; }
  }
  if (!changed) return { buf, cells: hits };
  ctx.touch(s); invalidate(ctx, [{ sheet: s.name, c1: 0, c2: 16383, r1: 0, r2: 1048575 }]);
  return { buf: finish(ctx), cells: hits };
}

/* ---------- sheets ---------- */

const BAD_NAME = /[\\/?*[\]:]/;
function checkName(ctx, name, except) {
  const n = String(name ?? '').trim();
  if (!n) throw new Error('Give the sheet a name.');
  if (n.length > 31) throw new Error('A sheet name has at most 31 characters.');
  if (BAD_NAME.test(n)) throw new Error('A sheet name cannot contain \\ / ? * [ ] :');
  if (/^'|'$/.test(n)) throw new Error('A sheet name cannot start or end with an apostrophe.');
  if (ctx.sheets.some((s) => s !== except && s.name.toLowerCase() === n.toLowerCase())) throw new Error(`There is already a sheet called ${JSON.stringify(n)}.`);
  return n;
}
const sheetTags = (ctx) => [...ctx.wbXml.v.matchAll(/<sheet\b[^>]*?\/>/g)];

export function addSheet(buf, name, index) {
  const ctx = open(buf), n = checkName(ctx, name);
  if (ctx.sheets.length >= 100) throw new Error('This workbook already has 100 sheets.');
  let k = 1; while (ctx.names.includes(`xl/worksheets/sheet${k}.xml`)) k++;
  const file = `xl/worksheets/sheet${k}.xml`, rels = ctx.all['xl/_rels/workbook.xml.rels'].toString('utf8');
  const rid = `rId${Math.max(0, ...[...rels.matchAll(/\bId="rId(\d+)"/g)].map((m) => Number(m[1]))) + 1}`, sid = Math.max(0, ...ctx.sheets.map((s) => Number(s.id))) + 1;
  ctx.all[file] = Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>', 'utf8'); ctx.names.push(file);
  ctx.all['xl/_rels/workbook.xml.rels'] = Buffer.from(rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${k}.xml"/></Relationships>`), 'utf8');
  ctx.all['[Content_Types].xml'] = Buffer.from(ctx.all['[Content_Types].xml'].toString('utf8').replace('</Types>', `<Override PartName="/${file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`), 'utf8');
  const tag = `<sheet name="${esc(n)}" sheetId="${sid}" r:id="${rid}"/>`, tags = sheetTags(ctx), at = Number.isInteger(index) ? Math.max(0, Math.min(index, tags.length)) : tags.length;
  const pos = at >= tags.length ? tags.at(-1).index + tags.at(-1)[0].length : tags[at].index;
  ctx.wbXml.v = ctx.wbXml.v.slice(0, pos) + tag + ctx.wbXml.v.slice(pos);
  if (at < tags.length) shiftLocalIds(ctx, (i) => (i >= at ? i + 1 : i));
  return { buf: finish(ctx), name: n, index: at };
}

/** Named ranges that belong to one sheet say which by its position; keep that right when sheets move. */
function shiftLocalIds(ctx, map) {
  ctx.wbXml.v = ctx.wbXml.v.replace(/<definedName\b([^>]*?)\slocalSheetId="(\d+)"([^>]*)>([\s\S]*?)<\/definedName>/g, (m, a, id, b, body) => { const n = map(Number(id)); return n === null ? '' : `<definedName${a} localSheetId="${n}"${b}>${body}</definedName>`; });
  ctx.wbXml.v = ctx.wbXml.v.replace(/<workbookView\b([^>]*?)\sactiveTab="(\d+)"/, (m, a, i) => `<workbookView${a} activeTab="${Math.max(0, map(Number(i)) ?? 0)}"`);
}

export function renameSheet(buf, name, to) {
  const ctx = open(buf), s = ctx.sheet(name), n = checkName(ctx, to, s);
  rewriteFormulas(ctx, (f) => renamed(f, s.name, n));
  ctx.wbXml.v = ctx.wbXml.v.replace(new RegExp(`(<sheet\\b[^>]*?\\bname=")${esc(s.name).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(")`), (m, a, b) => `${a}${esc(n)}${b}`);
  return { buf: finish(ctx), name: n };
}

export function moveSheet(buf, name, index) {
  const ctx = open(buf), s = ctx.sheet(name), from = ctx.sheets.indexOf(s), tags = sheetTags(ctx);
  if (!Number.isInteger(index) || index < 0 || index >= tags.length) throw new Error(`index is a position from 0 to ${tags.length - 1}.`);
  if (index === from) return { buf, changed: false };
  const order = tags.map((t) => t[0]), [moving] = order.splice(from, 1); order.splice(index, 0, moving);
  const first = tags[0].index, lastEnd = tags.at(-1).index + tags.at(-1)[0].length;
  ctx.wbXml.v = ctx.wbXml.v.slice(0, first) + order.join('') + ctx.wbXml.v.slice(lastEnd);
  shiftLocalIds(ctx, (i) => (i === from ? index : from < index ? (i > from && i <= index ? i - 1 : i) : (i >= index && i < from ? i + 1 : i)));
  return { buf: finish(ctx), changed: true };
}

export function deleteSheet(buf, name) {
  const ctx = open(buf), s = ctx.sheet(name), idx = ctx.sheets.indexOf(s);
  if (ctx.sheets.filter((x) => x.state === 'visible').length <= 1 && s.state === 'visible') throw new Error('A workbook needs at least one sheet.');
  rewriteFormulas(ctx, (f) => deletedSheet(f, s.name));
  const tag = sheetTags(ctx).find((t) => new RegExp(`\\sr:id="${s.rid}"`).test(t[0]));
  ctx.wbXml.v = ctx.wbXml.v.replace(tag[0], '');
  shiftLocalIds(ctx, (i) => (i === idx ? null : i > idx ? i - 1 : i));
  const rp = `${s.file.replace(/[^/]+$/, '_rels/')}${s.file.split('/').pop()}.rels`, drop = new Set([s.file, rp]);
  const rx = ctx.all[rp]?.toString('utf8') ?? '';
  for (const m of rx.matchAll(/<Relationship\b[^>]*Target="([^"]*)"[^>]*Type="[^"]*\/(drawing|vmlDrawing|comments)"|<Relationship\b[^>]*Type="[^"]*\/(drawing|vmlDrawing|comments)"[^>]*Target="([^"]*)"/g)) {
    const t = m[1] ?? m[4], p = `xl/${t.replace(/^\.\.\//, '')}`; drop.add(p);
    if ((m[2] ?? m[3]) === 'drawing') { const dr = `${p.replace(/[^/]+$/, '_rels/')}${p.split('/').pop()}.rels`; drop.add(dr); for (const c of (ctx.all[dr]?.toString('utf8') ?? '').matchAll(/Target="\.\.\/(charts\/[^"]+)"/g)) drop.add(`xl/${c[1]}`); }
  }
  const rels = ctx.all['xl/_rels/workbook.xml.rels'].toString('utf8');
  ctx.all['xl/_rels/workbook.xml.rels'] = Buffer.from(rels.replace(new RegExp(`<Relationship\\b[^>]*\\bId="${s.rid}"[^>]*/>`), ''), 'utf8');
  let ct = ctx.all['[Content_Types].xml'].toString('utf8');
  for (const p of drop) ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), '');
  ctx.all['[Content_Types].xml'] = Buffer.from(ct, 'utf8');
  ctx.names = ctx.names.filter((n) => !drop.has(n)); for (const p of drop) delete ctx.all[p];
  ctx.grids.delete(s.file); ctx.dirty.delete(s.file);
  return { buf: finish(ctx) };
}


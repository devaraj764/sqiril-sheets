// A worksheet's cells as a table you can move around: { before, after, rows: Map(rowNumber -> { attrs, cells: Map(column -> { attrs, inner }) }) }, and back to XML.
// Row and cell numbers are 1-based rows and 0-based columns. Shared formulas (one formula written once and reused down a column) are written out in full on
// the way in, because a cell that is moved or sorted cannot lean on another cell's formula. Everything the grid does not understand stays where it was.
import { colName, colNum, translate } from './refs.js';

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const unesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const F = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/;

export const formulaOf = (inner) => { const m = F.exec(inner); return m ? { attrs: m[1], text: unesc(m[2] ?? '') } : null; };
export const withFormula = (inner, text) => inner.replace(F, (m, a) => `<f${/\bt="array"/.test(a) ? a : a.replace(/\s(?:t|si|ref)="[^"]*"/g, '')}>${esc(text)}</f>`);
/** The cell with its saved result dropped, so Excel (and this app's calculator) work it out again. */
export const withoutResult = (attrs, inner) => ({ attrs: attrs.replace(/\st="(str|b|e|n)"/, ''), inner: inner.replace(/<v>[\s\S]*?<\/v>|<v\/>/, '') });

export function parseGrid(xml) {
  const sd = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(xml);
  if (!sd) throw new Error('This sheet could not be read.');
  const rows = new Map(), shared = new Map(), pending = [];
  for (const rm of (sd[1] ?? '').matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const n = Number(/\sr="(\d+)"/.exec(rm[1])?.[1] ?? rows.size + 1), cells = new Map();
    const body = rm[2] ?? '';
    let left = body;
    for (const cm of body.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      left = left.replace(cm[0], '');
      const ref = /\sr="([A-Z]+)(\d+)"/.exec(cm[1]); if (!ref) continue;
      const cell = { attrs: cm[1].replace(/\sr="[^"]*"/, ''), inner: cm[2] ?? '' }, c = colNum(ref[1]), f = formulaOf(cell.inner);
      if (f && /\bt="shared"/.test(f.attrs)) {
        const si = /\bsi="(\d+)"/.exec(f.attrs)?.[1];
        if (f.text) shared.set(si, { text: f.text, c, r: n }); else pending.push({ cell, si, c, r: n });
        if (f.text) cell.inner = withFormula(cell.inner, f.text);
      }
      cells.set(c, cell);
    }
    if (left.trim()) throw new Error(`Row ${n} has something I cannot safely move.`);
    rows.set(n, { attrs: rm[1].replace(/\s(r|spans)="[^"]*"/g, ''), cells });
  }
  for (const { cell, si, c, r } of pending) {
    const m = shared.get(si);
    if (m) cell.inner = withFormula(cell.inner, translate(m.text, r - m.r, c - m.c));
  }
  return { before: xml.slice(0, sd.index), after: xml.slice(sd.index + sd[0].length), rows };
}

export function serializeGrid(g) {
  const out = [...g.rows.entries()].sort((a, b) => a[0] - b[0]).map(([n, row]) => {
    const cells = [...row.cells.entries()].sort((a, b) => a[0] - b[0]).map(([c, cell]) => (cell.inner ? `<c r="${colName(c)}${n}"${cell.attrs}>${cell.inner}</c>` : `<c r="${colName(c)}${n}"${cell.attrs}/>`)).join('');
    return cells || row.attrs.trim() ? `<row r="${n}"${row.attrs}>${cells}</row>` : '';
  }).join('');
  return `${g.before}<sheetData>${out}</sheetData>${g.after}`;
}

export const cellAt = (g, r, c) => g.rows.get(r)?.cells.get(c);
export function putCell(g, r, c, cell) {
  if (!g.rows.has(r)) g.rows.set(r, { attrs: '', cells: new Map() });
  g.rows.get(r).cells.set(c, cell);
}
export const clearCell = (g, r, c) => { g.rows.get(r)?.cells.delete(c); };

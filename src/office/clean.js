// Finding the usual mess in a table: stray spaces, numbers stored as text, the same word spelled three ways. It only PROPOSES: it returns the
// edits ({ sheet, ref, value, kind, was }) and notes about what it will not touch; nothing is written here. The Copilot shows the list, and
// sheet_apply writes what the person agrees to (one change, undoable). Formula cells are never touched.
import { table } from './analyze.js';

export const KINDS = ['trim', 'numbers', 'spelling'];
const colOf = (letters) => letters;
const squash = (s) => s.replace(/\s+/g, ' ').trim();
/** How tidy a spelling looks, to break a tie: "North" (3) over "north" or "NORTH" (1 and 0 for the odd ones out). */
const look = (w) => (w === w.toLowerCase() ? 1 : w === w.toUpperCase() ? 0 : w.split(' ').every((x) => x[0] === x[0].toUpperCase() && x.slice(1) === x.slice(1).toLowerCase()) ? 3 : 2);
const MONEY = /^\(?-?[$€£]?\s?-?\d{1,3}(?:,\d{3})*(?:\.\d+)?\)?$|^\(?-?[$€£]?\s?-?\d+(?:\.\d+)?\)?$/;

/** "$1,200.50" -> "1200.5", "(300)" -> "-300"; null when it is not a plain number (a percentage keeps its look, so it is left alone). */
export function numberFrom(text) {
  const t = squash(String(text));
  if (!t || /%/.test(t) || !MONEY.test(t)) return null;
  const neg = /^\(.*\)$/.test(t) || /^-|^[$€£]\s?-/.test(t), n = Number(t.replace(/[()$€£,\s-]/g, ''));
  return Number.isFinite(n) ? String(neg ? -n : n) : null;
}

/**
 * Fixes for the table in `sheet` (see analyze.table). Returns { fixes, notes, rows, columns }.
 * `kinds` picks which fixes to look for (default all). Spelling is only proposed for columns that repeat a small set of words.
 */
export function findFixes(sheet, { range, header = true, kinds = KINDS } = {}) {
  const t = table(sheet, range, header), want = new Set(kinds), fixes = [], notes = [];
  const at = (c, r) => `${colOf(t.cols[c])}${t.first + r}`;
  const text = (cell) => (typeof cell.v === 'string' && !cell.f && cell.t !== '' ? cell.v : null);
  t.headers.forEach((h, c) => {
    const col = t.rows.map((r) => r[c]);
    const filled = col.filter((x) => x.t !== '' || x.f), texts = col.map(text);
    // 1. stray spaces: leading, trailing or doubled
    const taken = new Set(); // cells turned into numbers: not words any more
    if (want.has('trim')) texts.forEach((v, r) => { if (v !== null && v !== squash(v) && squash(v) !== '') { fixes.push({ sheet: sheet.name, ref: at(c, r), value: squash(v), kind: 'trim', was: v }); } });
    // 2. numbers stored as text, in a column that is mostly numbers
    const numeric = col.filter((x) => x.n !== null && typeof x.v === 'number').length, asText = texts.map((v, r) => (v !== null ? [r, numberFrom(v)] : null)).filter((x) => x && x[1] !== null);
    if (want.has('numbers') && asText.length && numeric + asText.length >= filled.length * 0.6) for (const [r, n] of asText) { taken.add(r); const i = fixes.findIndex((f) => f.ref === at(c, r)); if (i >= 0) fixes.splice(i, 1); fixes.push({ sheet: sheet.name, ref: at(c, r), value: n, kind: 'numbers', was: texts[r] }); }
    else if (asText.length && numeric + asText.length >= filled.length * 0.6) notes.push(`${asText.length} numbers stored as text in ${t.cols[c]} "${h}"`);
    // 3. the same word in different spellings (case and spaces), in a column that repeats a small set of words
    if (want.has('spelling')) {
      const words = texts.map((v, r) => (v !== null && !taken.has(r) && numberFrom(v) === null ? [r, v] : null)).filter(Boolean);
      const groups = new Map();
      for (const [r, v] of words) { const k = squash(v).toLowerCase(); if (!groups.has(k)) groups.set(k, new Map()); const m = groups.get(k), s = squash(v); m.set(s, { n: (m.get(s)?.n ?? 0) + 1, rows: [...(m.get(s)?.rows ?? []), r] }); }
      if (groups.size && groups.size <= Math.max(20, words.length * 0.3)) {
        for (const variants of groups.values()) {
          if (variants.size < 2) continue;
          const best = [...variants.entries()].sort((a, b) => b[1].n - a[1].n || look(b[0]) - look(a[0]))[0][0];
          for (const [s, { rows }] of variants) if (s !== best) for (const r of rows) { const i = fixes.findIndex((f) => f.ref === at(c, r)); if (i >= 0) fixes.splice(i, 1); fixes.push({ sheet: sheet.name, ref: at(c, r), value: best, kind: 'spelling', was: texts[r] }); }
        }
      }
    }
    // things only worth a look: dates stored as text, gaps in a number column
    const dates = texts.filter((v) => v !== null && /^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(v.trim())).length;
    if (dates >= 3) notes.push(`${dates} dates stored as text in ${t.cols[c]} "${h}" (left as they are: a date needs a date format)`);
    const gaps = col.length - filled.length;
    if (numeric + asText.length >= 3 && numeric + asText.length >= filled.length * 0.6 && gaps > 0 && gaps <= col.length * 0.3) notes.push(`${gaps} empty ${gaps === 1 ? 'cell' : 'cells'} in the number column ${t.cols[c]} "${h}"`);
  });
  // identical rows
  const seen = new Map();
  t.rows.forEach((row, r) => { if (row.every((x) => x.t === '' && !x.f)) return; const k = row.map((x) => (x.f ? `=${x.f}` : x.t)).join('\u0001'); seen.set(k, [...(seen.get(k) ?? []), t.first + r]); });
  const dup = [...seen.values()].filter((rows) => rows.length > 1);
  if (dup.length) notes.push(`${dup.reduce((n, rows) => n + rows.length - 1, 0)} ${dup.reduce((n, rows) => n + rows.length - 1, 0) === 1 ? 'row repeats' : 'rows repeat'} an earlier row exactly (rows ${dup.slice(0, 4).map((rows) => rows.join(' and ')).join('; ')}${dup.length > 4 ? '; …' : ''}). They are left in: deleting rows is not something I can do yet.`);
  const pos = (f) => { const m = /^([A-Z]+)(\d+)$/.exec(f.ref); return [Number(m[2]), m[1].length, m[1]]; };
  fixes.sort((a, b) => { const x = pos(a), y = pos(b); return x[0] - y[0] || x[1] - y[1] || (x[2] < y[2] ? -1 : x[2] > y[2] ? 1 : 0); });
  return { fixes, notes, rows: t.rows.length, columns: t.headers.length, first: t.first };
}

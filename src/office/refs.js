// Cell references inside formulas: finding them and rewriting them. Every structural change to a sheet (insert or delete rows and columns, sort, move,
// copy, rename a sheet) has to change the formulas that point at the cells it moves, the way Excel does; this is where that is done, once, as pure
// functions over formula text (without the leading "="). Strings in quotes are never touched. A reference that stops existing becomes #REF!.

export const colName = (c) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
export const colNum = (letters) => { let n = 0; for (const ch of letters.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const MAXC = 16383, MAXR = 1048575;

// sheet prefix, then a cell, a cell range, a whole-column range or a whole-row range
const SHEET = String.raw`(?:(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!)?`;
const CELL = String.raw`(\$?)([A-Z]{1,3})(\$?)(\d{1,7})`;
const RE = new RegExp(`${SHEET}(?:${CELL}(?::${CELL})?|(\\$?)([A-Z]{1,3}):(\\$?)([A-Z]{1,3})|(\\$?)(\\d{1,7}):(\\$?)(\\d{1,7}))(?![\\w(!])`, 'y');

/** Split a formula into pieces: { text } for what is left alone and { ref } for a reference, with its parts. */
export function parts(f) {
  const out = []; let i = 0, last = 0;
  const flush = (to) => { if (to > last) out.push({ text: f.slice(last, to) }); };
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') { let j = i + 1; while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1; i = j + 1; continue; }
    const prev = i ? f[i - 1] : '';
    if (/[A-Za-z$'_\d]/.test(ch) && !/[\w.$]/.test(prev)) {
      RE.lastIndex = i; const m = RE.exec(f);
      if (m) {
        const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] ?? null);
        let ref;
        if (m[4] !== undefined) {
          ref = { kind: m[8] !== undefined ? 'range' : 'cell', a: { ac: m[3] === '$', c: colNum(m[4]), ar: m[5] === '$', r: Number(m[6]) - 1 } };
          if (m[8] !== undefined) ref.b = { ac: m[7] === '$', c: colNum(m[8]), ar: m[9] === '$', r: Number(m[10]) - 1 };
        } else if (m[12] !== undefined) ref = { kind: 'cols', a: { ac: m[11] === '$', c: colNum(m[12]) }, b: { ac: m[13] === '$', c: colNum(m[14]) } };
        else ref = { kind: 'rows', a: { ar: m[15] === '$', r: Number(m[16]) - 1 }, b: { ar: m[17] === '$', r: Number(m[18]) - 1 } };
        const ok = ref.a.c === undefined || (ref.a.c <= MAXC && (ref.b?.c ?? 0) <= MAXC);
        if (ok && (ref.kind === 'rows' || ref.kind === 'cols' || (ref.a.r <= MAXR && (ref.b?.r ?? 0) <= MAXR))) {
          flush(i); out.push({ ref, sheet, quoted: m[1] !== undefined, raw: m[0] }); i += m[0].length; last = i; continue;
        }
      }
    }
    i++;
  }
  flush(f.length);
  return out;
}

const quoteSheet = (name) => (/^[A-Za-z_][\w.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
const cellText = (p) => `${p.ac ? '$' : ''}${colName(p.c)}${p.ar ? '$' : ''}${p.r + 1}`;
export function refText(ref, sheet) {
  const pre = sheet ? `${quoteSheet(sheet)}!` : '';
  if (ref.kind === 'cell') return pre + cellText(ref.a);
  if (ref.kind === 'range') return `${pre}${cellText(ref.a)}:${cellText(ref.b)}`;
  if (ref.kind === 'cols') return `${pre}${ref.a.ac ? '$' : ''}${colName(ref.a.c)}:${ref.b.ac ? '$' : ''}${colName(ref.b.c)}`;
  return `${pre}${ref.a.ar ? '$' : ''}${ref.a.r + 1}:${ref.b.ar ? '$' : ''}${ref.b.r + 1}`;
}

/** Rewrite each reference with fn(ref, sheetName|null) -> a new ref, the string "#REF!", or null (leave it). */
export function rewrite(f, fn) {
  return parts(f).map((p) => {
    if (p.text !== undefined) return p.text;
    const got = fn(p.ref, p.sheet);
    if (got === null || got === undefined) return p.raw;
    return got === '#REF!' ? '#REF!' : refText(got, p.sheet);
  }).join('');
}

const clone = (r) => ({ kind: r.kind, a: { ...r.a }, ...(r.b ? { b: { ...r.b } } : {}) });

/** Copying a formula `dr` rows and `dc` columns: relative references move with it, $absolute ones stay. */
export function translate(f, dr, dc) {
  return rewrite(f, (ref) => {
    const n = clone(ref);
    for (const p of [n.a, n.b]) {
      if (!p) continue;
      if (p.c !== undefined && !p.ac) p.c += dc;
      if (p.r !== undefined && !p.ar) p.r += dr;
      if ((p.c !== undefined && (p.c < 0 || p.c > MAXC)) || (p.r !== undefined && (p.r < 0 || p.r > MAXR))) return '#REF!';
    }
    return n;
  });
}

/**
 * A change to the rows or columns of the sheet `target`: { axis: 'row' | 'col', at (0-based), count, kind: 'insert' | 'delete' }.
 * Formulas on `home` (the sheet the formula is on) that point at `target` follow the cells, as in Excel: a reference after the change shifts, a range
 * that spans an insert grows, a range that loses cells shrinks, and a reference to a deleted cell becomes #REF!.
 */
export function restructure(f, home, target, op) {
  const same = (s) => (s ?? home).toLowerCase() === target.toLowerCase();
  const k = op.axis === 'row' ? 'r' : 'c', end = op.at + op.count - 1;
  const one = (v) => { // a single row or column number
    if (op.kind === 'insert') return v >= op.at ? v + op.count : v;
    if (v < op.at) return v;
    if (v <= end) return null; // deleted
    return v - op.count;
  };
  const span = (lo, hi) => { // a range's two ends
    if (op.kind === 'insert') return [lo >= op.at ? lo + op.count : lo, hi >= op.at ? hi + op.count : hi];
    if (hi < op.at) return [lo, hi];
    if (lo > end) return [lo - op.count, hi - op.count];
    if (lo >= op.at && hi <= end) return null; // all of it deleted
    return [lo < op.at ? lo : op.at, hi > end ? hi - op.count : op.at - 1];
  };
  return rewrite(f, (ref, sheet) => {
    if (!same(sheet)) return null;
    if (ref.kind === 'cols' && op.axis === 'row') return null;
    if (ref.kind === 'rows' && op.axis === 'col') return null;
    const n = clone(ref);
    if (ref.kind === 'cell') { const v = one(n.a[k]); if (v === null) return '#REF!'; n.a[k] = v; return n; }
    const lo = Math.min(n.a[k], n.b[k]), hi = Math.max(n.a[k], n.b[k]), got = span(lo, hi);
    if (!got) return '#REF!';
    const flip = n.a[k] > n.b[k];
    n.a[k] = flip ? got[1] : got[0]; n.b[k] = flip ? got[0] : got[1];
    return n;
  });
}

/** A formula moved from one cell to another with the cells it points at staying where they are (a cut and paste): nothing in the text changes. */
export const sameText = (f) => f;

/** Cells of a range moved by (dr, dc) (a cut and paste of `box` on `target`): references into the box follow it. */
export function moved(f, home, target, box, dr, dc) {
  const same = (s) => (s ?? home).toLowerCase() === target.toLowerCase();
  const inside = (c, r) => c >= box.c1 && c <= box.c2 && r >= box.r1 && r <= box.r2;
  return rewrite(f, (ref, sheet) => {
    if (!same(sheet) || ref.kind === 'cols' || ref.kind === 'rows') return null;
    const n = clone(ref);
    if (ref.kind === 'cell') { if (!inside(n.a.c, n.a.r)) return null; n.a.c += dc; n.a.r += dr; return n; }
    const lo = { c: Math.min(n.a.c, n.b.c), r: Math.min(n.a.r, n.b.r) }, hi = { c: Math.max(n.a.c, n.b.c), r: Math.max(n.a.r, n.b.r) };
    if (inside(lo.c, lo.r) && inside(hi.c, hi.r)) { n.a.c += dc; n.a.r += dr; n.b.c += dc; n.b.r += dr; return n; } // the whole range moves
    return null;
  });
}

/** A sheet was renamed: references that name it get the new name. */
export function renamed(f, from, to) {
  return parts(f).map((p) => (p.text !== undefined ? p.text : (p.sheet !== null && p.sheet.toLowerCase() === from.toLowerCase() ? refText(p.ref, to) : p.raw))).join('');
}

/** A sheet was deleted: references to it become #REF!. */
export function deletedSheet(f, name) {
  return parts(f).map((p) => (p.text !== undefined ? p.text : (p.sheet !== null && p.sheet.toLowerCase() === name.toLowerCase() ? '#REF!' : p.raw))).join('');
}

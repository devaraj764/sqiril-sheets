// Data analysis over a workbook as xlsx-view reads it. Nothing here touches the disk or changes a file: the functions take a sheet
// ({ rows: [[rowIndex, height, [[col, shown, style, kind, formula, raw, format], ...]], ...] }) and return plain text a person
// (or the Copilot) can read. Numbers come from the values Excel saved; a formula Excel never calculated counts as "not calculated".

const colName = (c) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const colIdx = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const num = (raw, kind) => {
  if (kind === 1 && typeof raw === 'number') return raw;
  if (typeof raw === 'number') return raw;
  if (typeof raw !== 'string') return null;
  const t = raw.trim().replace(/^[$€£]/, '').replace(/,/g, '').replace(/%$/, '');
  return t !== '' && /^-?\d*\.?\d+(e[+-]?\d+)?$/i.test(t) ? Number(t) : null;
};
const round = (n) => (Number.isInteger(n) ? n : Math.abs(n) >= 1000 ? Math.round(n * 100) / 100 : Math.round(n * 10000) / 10000);
const fmt = (n) => (n === null || n === undefined || Number.isNaN(n) ? '-' : String(round(n)));

/** "A1:D20" -> { c1, c2, r1, r2 } (0-based), or null for no range. */
export function parseRange(range) {
  if (!range) return null;
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})(?::([A-Z]{1,3})([1-9]\d{0,6}))?$/.exec(String(range).trim().toUpperCase());
  if (!m) throw new Error(`${JSON.stringify(range)} is not a range like A1:D20.`);
  const c1 = colIdx(m[1]), r1 = Number(m[2]) - 1, c2 = m[3] ? colIdx(m[3]) : c1, r2 = m[4] ? Number(m[4]) - 1 : r1;
  return { c1: Math.min(c1, c2), c2: Math.max(c1, c2), r1: Math.min(r1, r2), r2: Math.max(r1, r2) };
}

/**
 * The table in a sheet: { headers: [name], cols: [letter], rows: [[cell...]], first } where a cell is { v (raw), n (number or null), t (shown text), f (formula) }.
 * With no range the table is the filled area; the first row is the header unless header is false.
 */
export function table(sheet, range, header = true) {
  const box = parseRange(range);
  const grid = new Map(); let c1 = Infinity, c2 = -1, r1 = Infinity, r2 = -1;
  for (const [ri, , row] of sheet.rows) for (const c of row) {
    if (box && (ri < box.r1 || ri > box.r2 || c[0] < box.c1 || c[0] > box.c2)) continue;
    if (c[1] === '' && !c[4]) continue;
    if (!grid.has(ri)) grid.set(ri, new Map());
    grid.get(ri).set(c[0], { v: c[5], n: num(c[5], c[3]), t: c[1], f: c[4] });
    c1 = Math.min(c1, c[0]); c2 = Math.max(c2, c[0]); r1 = Math.min(r1, ri); r2 = Math.max(r2, ri);
  }
  if (r2 < 0) throw new Error(`There is nothing in ${range ? range : 'this sheet'} to analyse.`);
  if (box) { c1 = box.c1; c2 = box.c2; r1 = box.r1; r2 = Math.min(box.r2, r2); } // a range given is the table, exactly
  const cols = []; for (let c = c1; c <= c2; c++) cols.push(c);
  const rowsOut = [];
  for (let r = r1; r <= r2; r++) rowsOut.push(cols.map((c) => grid.get(r)?.get(c) ?? { v: '', n: null, t: '', f: '' }));
  const head = header ? rowsOut.shift() : null;
  const seen = new Map();
  const headers = cols.map((c, i) => {
    let h = head ? String(head[i].t).trim() : '';
    if (!h) h = `Column ${colName(c)}`;
    const k = h.toLowerCase(), n = (seen.get(k) ?? 0) + 1; seen.set(k, n);
    return n > 1 ? `${h} (${n})` : h;
  });
  return { headers, cols: cols.map(colName), rows: rowsOut, first: r1 + 1 + (header ? 1 : 0) };
}

/** The index of a column named by header (any case) or by letter ("C"). */
export function pick(t, name, what = 'column') {
  const s = String(name ?? '').trim();
  if (!s) throw new Error(`Say which ${what} (its heading or letter). The columns are: ${t.headers.join(', ')}.`);
  let i = t.headers.findIndex((h) => h.toLowerCase() === s.toLowerCase());
  if (i < 0) i = t.cols.findIndex((c) => c === s.toUpperCase());
  if (i < 0) i = t.headers.findIndex((h) => h.toLowerCase().includes(s.toLowerCase()));
  if (i < 0) throw new Error(`No ${what} called ${JSON.stringify(s)}. The columns are: ${t.headers.map((h, j) => `${h} (${t.cols[j]})`).join(', ')}.`);
  return i;
}

const sorted = (a) => [...a].sort((x, y) => x - y);
const quantile = (s, q) => { if (!s.length) return null; const p = (s.length - 1) * q, lo = Math.floor(p), hi = Math.ceil(p); return s[lo] + (s[hi] - s[lo]) * (p - lo); };
const mean = (a) => a.reduce((x, y) => x + y, 0) / a.length;
const sd = (a) => { if (a.length < 2) return null; const m = mean(a); return Math.sqrt(a.reduce((x, y) => x + (y - m) ** 2, 0) / (a.length - 1)); };

/** One line per column: how full it is, then numbers (min, quartiles, mean, max, sum, outliers) or the commonest values. */
export function profile(t) {
  const out = [`${t.rows.length} rows, ${t.headers.length} columns (from row ${t.first}).`];
  t.headers.forEach((h, i) => {
    const col = t.rows.map((r) => r[i]);
    const filled = col.filter((c) => c.t !== '' || c.f);
    const nums = col.filter((c) => c.n !== null).map((c) => c.n);
    const uncalc = col.filter((c) => c.f && c.t === '').length;
    const head = `${t.cols[i]} "${h}": ${filled.length} filled, ${col.length - filled.length} blank`;
    const extra = uncalc ? `, ${uncalc} formulas not calculated yet` : '';
    if (nums.length && nums.length >= filled.length * 0.6) {
      const s = sorted(nums), q1 = quantile(s, 0.25), q3 = quantile(s, 0.75), iqr = q3 - q1;
      const out_ = nums.filter((x) => x < q1 - 1.5 * iqr || x > q3 + 1.5 * iqr);
      out.push(`${head}${extra}. Numbers: min ${fmt(s[0])}, quartiles ${fmt(q1)} / ${fmt(quantile(s, 0.5))} / ${fmt(q3)}, max ${fmt(s[s.length - 1])}, mean ${fmt(mean(nums))}${nums.length > 1 ? `, spread ${fmt(sd(nums))}` : ''}, sum ${fmt(nums.reduce((x, y) => x + y, 0))}${nums.length < filled.length ? `; ${filled.length - nums.length} filled cells are not numbers` : ''}${out_.length ? `; ${out_.length} unusual value${out_.length > 1 ? 's' : ''} (${sorted(out_).slice(0, 5).map(fmt).join(', ')}${out_.length > 5 ? ', ...' : ''})` : ''}.`);
    } else {
      const count = new Map(); for (const c of filled) count.set(c.t, (count.get(c.t) ?? 0) + 1);
      const top = [...count.entries()].sort((a, b) => b[1] - a[1]).slice(0, 5);
      out.push(`${head}${extra}. Text: ${count.size} different values${top.length ? `; commonest ${top.map(([v, n]) => `${JSON.stringify(v.length > 30 ? `${v.slice(0, 29)}…` : v)} (${n})`).join(', ')}` : ''}.`);
    }
  });
  return out.join('\n');
}

const AGG = {
  sum: (a) => a.reduce((x, y) => x + y, 0), avg: mean, average: mean, mean, count: (a) => a.length, min: (a) => Math.min(...a), max: (a) => Math.max(...a),
  median: (a) => quantile(sorted(a), 0.5),
};

/** Rows grouped by one column, with an aggregate (sum, avg, count, min, max, median) of another, biggest first. */
export function group(t, by, value, agg = 'sum', top = 25) {
  const a = String(agg ?? 'sum').toLowerCase();
  if (!AGG[a]) throw new Error(`agg is one of: sum, avg, count, min, max, median (not ${JSON.stringify(agg)}).`);
  const bi = pick(t, by, 'group-by column'), vi = a === 'count' && !value ? -1 : pick(t, value, 'value column');
  const g = new Map();
  for (const r of t.rows) {
    const key = r[bi].t === '' ? '(blank)' : r[bi].t;
    if (!g.has(key)) g.set(key, []);
    if (vi < 0) g.get(key).push(1); else if (r[vi].n !== null) g.get(key).push(r[vi].n); else if (a === 'count' && r[vi].t !== '') g.get(key).push(1);
  }
  const rows = [...g.entries()].filter(([, v]) => v.length).map(([k, v]) => [k, AGG[a](v), v.length]).sort((x, y) => y[1] - x[1]);
  if (!rows.length) return `No numbers in ${JSON.stringify(t.headers[vi])} to ${a}.`;
  const total = a === 'sum' || a === 'count' ? rows.reduce((s, r) => s + r[1], 0) : null;
  const lines = rows.slice(0, top).map(([k, v, n]) => `${k}: ${fmt(v)}${total ? ` (${Math.round((v / total) * 1000) / 10}%)` : ''}${a === 'count' ? '' : `   from ${n} rows`}`);
  return `${a} of ${vi < 0 ? 'rows' : JSON.stringify(t.headers[vi])} by ${JSON.stringify(t.headers[bi])} (${rows.length} groups${rows.length > top ? `, top ${top} shown` : ''}${total !== null ? `, total ${fmt(total)}` : ''}):\n${lines.join('\n')}`;
}

/** Pearson correlation between two numeric columns, over the rows where both have a number. */
export function correlate(t, x, y) {
  const xi = pick(t, x, 'first column'), yi = pick(t, y, 'second column');
  const pairs = t.rows.filter((r) => r[xi].n !== null && r[yi].n !== null).map((r) => [r[xi].n, r[yi].n]);
  if (pairs.length < 3) return `Only ${pairs.length} rows have numbers in both ${JSON.stringify(t.headers[xi])} and ${JSON.stringify(t.headers[yi])}: too few to compare.`;
  const mx = mean(pairs.map((p) => p[0])), my = mean(pairs.map((p) => p[1]));
  let sxy = 0, sxx = 0, syy = 0;
  for (const [a, b] of pairs) { sxy += (a - mx) * (b - my); sxx += (a - mx) ** 2; syy += (b - my) ** 2; }
  if (!sxx || !syy) return `One of the columns never changes, so there is no relationship to measure.`;
  const r = sxy / Math.sqrt(sxx * syy), slope = sxy / sxx, icpt = my - slope * mx;
  const word = Math.abs(r) >= 0.8 ? 'strong' : Math.abs(r) >= 0.5 ? 'moderate' : Math.abs(r) >= 0.2 ? 'weak' : 'no real';
  return `${JSON.stringify(t.headers[xi])} and ${JSON.stringify(t.headers[yi])} over ${pairs.length} rows: correlation ${fmt(r)} (a ${word}${Math.abs(r) >= 0.2 ? (r > 0 ? ' positive' : ' negative') : ''} relationship). Best straight line: ${t.headers[yi]} = ${fmt(slope)} x ${t.headers[xi]} ${icpt < 0 ? '-' : '+'} ${fmt(Math.abs(icpt))}.`;
}

/** The biggest or smallest rows by one column, each shown with the other columns. */
export function top(t, by, n = 10, smallest = false) {
  const bi = pick(t, by, 'column');
  const rows = t.rows.filter((r) => r[bi].n !== null).sort((a, b) => (smallest ? a[bi].n - b[bi].n : b[bi].n - a[bi].n)).slice(0, n);
  if (!rows.length) return `No numbers in ${JSON.stringify(t.headers[bi])}.`;
  return `${smallest ? 'Smallest' : 'Biggest'} ${rows.length} by ${JSON.stringify(t.headers[bi])}:\n${rows.map((r) => r.map((c, i) => `${t.headers[i]}=${c.t}`).join(', ')).join('\n')}`;
}

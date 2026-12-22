// A small calculator for formulas Excel has not calculated yet (the ones the Copilot or the person just typed: saved with no value).
// It handles numbers, text, TRUE/FALSE, + - * / ^ & = <> < > <= >=, %, cell references (also to other sheets, and $), ranges, and the functions
// people use most: SUM AVERAGE COUNT COUNTA MIN MAX MEDIAN ROUND ROUNDUP ROUNDDOWN ABS SQRT INT MOD POWER IF IFERROR AND OR NOT SUMIF COUNTIF AVERAGEIF
// CONCATENATE CONCAT LEN UPPER LOWER TRIM LEFT RIGHT. Anything else gives #NAME?, so the screen says so instead of showing a wrong number.
// A value Excel saved is never recalculated: only cells with a formula and no saved value are filled in.

const ERR = (code) => ({ err: code });
const isErr = (v) => v !== null && typeof v === 'object' && 'err' in v;
const colIdx = (s) => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

const TOKEN = /\s*(?:(\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+)|("(?:[^"]|"")*")|((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)(?![\w(])|([A-Za-z_][\w.]*)\(|(TRUE|FALSE)(?![\w(])|(<=|>=|<>|[-+*/^&=<>(),%]))/y;

function tokens(src) {
  const out = []; TOKEN.lastIndex = 0;
  while (TOKEN.lastIndex < src.length) {
    if (/^\s*$/.test(src.slice(TOKEN.lastIndex))) break;
    const at = TOKEN.lastIndex, m = TOKEN.exec(src);
    if (!m || m.index !== at) throw ERR('#NAME?');
    if (m[1] !== undefined) out.push({ k: 'num', v: Number(m[1]) });
    else if (m[2] !== undefined) out.push({ k: 'str', v: m[2].slice(1, -1).replace(/""/g, '"') });
    else if (m[4] !== undefined) out.push({ k: 'ref', sheet: m[3] ? m[3].slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : null, ref: m[4].replace(/\$/g, '') });
    else if (m[5] !== undefined) out.push({ k: 'fn', v: m[5].toUpperCase() });
    else if (m[6] !== undefined) out.push({ k: 'bool', v: m[6] === 'TRUE' });
    else out.push({ k: 'op', v: m[7] });
  }
  return out;
}

const parse = (src) => {
  const t = tokens(src); let i = 0;
  const peek = () => t[i], next = () => t[i++];
  const isOp = (v) => peek()?.k === 'op' && peek().v === v;
  const bin = (sub, ops) => () => { let l = sub(); while (peek()?.k === 'op' && ops.includes(peek().v)) { const op = next().v; l = { t: 'bin', op, l, r: sub() }; } return l; };
  const primary = () => {
    const x = next();
    if (!x) throw ERR('#NAME?');
    if (x.k === 'num' || x.k === 'str' || x.k === 'bool') return { t: 'lit', v: x.v };
    if (x.k === 'ref') return { t: 'ref', sheet: x.sheet, ref: x.ref };
    if (x.k === 'fn') {
      const args = [];
      if (!isOp(')')) { do { args.push(isOp(',') || isOp(')') ? { t: 'lit', v: null } : expr()); } while (isOp(',') && next()); }
      if (!isOp(')')) throw ERR('#NAME?'); next();
      return { t: 'fn', name: x.v, args };
    }
    if (x.v === '(') { const e = expr(); if (!isOp(')')) throw ERR('#NAME?'); next(); return e; }
    if (x.v === '-' || x.v === '+') return { t: 'neg', v: x.v === '-', e: unary() };
    throw ERR('#NAME?');
  };
  const unary = () => { let e = primary(); while (isOp('%')) { next(); e = { t: 'bin', op: '/', l: e, r: { t: 'lit', v: 100 } }; } return e; };
  const power = bin(unary, ['^']);
  // unary minus binds tighter than ^ in Excel (-2^2 is 4): primary() handles it before the power level
  const mul = bin(power, ['*', '/']), add = bin(mul, ['+', '-']), cat = bin(add, ['&']), expr = bin(cat, ['=', '<>', '<', '>', '<=', '>=']);
  const tree = expr();
  if (i < t.length) throw ERR('#NAME?');
  return tree;
};

const toNum = (v) => {
  if (isErr(v)) return v;
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'number') return v;
  const n = Number(String(v).trim());
  return String(v).trim() !== '' && Number.isFinite(n) ? n : ERR('#VALUE!');
};
const toStr = (v) => (v === null || v === undefined ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
const truthy = (v) => (typeof v === 'string' ? v.toUpperCase() === 'TRUE' : !!v);

/** Does a cell value meet a SUMIF/COUNTIF criterion like ">5", "<>x", "north" or 3? */
function meets(v, crit) {
  const c = typeof crit === 'string' ? crit : toStr(crit);
  const m = /^(<=|>=|<>|=|<|>)?(.*)$/s.exec(c), op = m[1] ?? '=', want = m[2];
  const wn = want.trim() !== '' && Number.isFinite(Number(want)) ? Number(want) : null;
  if (wn !== null && typeof v === 'number') return op === '=' ? v === wn : op === '<>' ? v !== wn : op === '<' ? v < wn : op === '>' ? v > wn : op === '<=' ? v <= wn : v >= wn;
  if (wn !== null && op !== '=' && op !== '<>') return false;
  const a = toStr(v).toLowerCase(), b = want.toLowerCase();
  return op === '<>' ? a !== b : op === '=' ? a === b : op === '<' ? a < b : op === '>' ? a > b : op === '<=' ? a <= b : a >= b;
}

const rounded = (n, d, how) => { const f = 10 ** d, x = n * f; return how(x) / f; };

/**
 * Fill in the formulas that have no saved value. `sheets` are the workbook's sheets (as xlsx-view builds them); a cell is
 * [col, shown, style, kind, formula, raw, format, notCalculated]. `show(number, format)` gives the text Excel would show.
 * Changes the cells in place and returns how many it filled.
 */
export function calculate(sheets, show) {
  const by = new Map(sheets.map((s) => [s.name.toLowerCase(), s]));
  const index = new Map();
  for (const s of sheets) { const m = new Map(); for (const [ri, , row] of s.rows) for (const c of row) m.set(`${c[0]},${ri}`, c); index.set(s, m); }
  const done = new Map(), busy = new Set(); let filled = 0;

  const valueOf = (s, c, r) => {
    const cell = index.get(s)?.get(`${c},${r}`);
    if (!cell) return null;
    if (cell[7]) return calc(s, cell, c, r);
    if (cell[3] === 2 && typeof cell[5] === 'boolean') return cell[5];
    if (cell[3] === 2) return ERR(String(cell[5]).startsWith('#') ? String(cell[5]) : '#VALUE!');
    return cell[5] === '' ? null : cell[5];
  };
  const calc = (s, cell, c, r) => {
    const key = `${s.name}!${c},${r}`;
    if (done.has(key)) return done.get(key);
    if (busy.has(key)) return ERR('#REF!');
    busy.add(key);
    let v;
    try { v = ev(parse(cell[4]), s); } catch (e) { v = isErr(e) ? e : ERR('#VALUE!'); }
    busy.delete(key); done.set(key, v);
    if (isErr(v)) { cell[1] = v.err; cell[3] = 2; cell[5] = v.err; }
    else if (typeof v === 'number') { cell[1] = show(Number.isFinite(v) ? v : 0, cell[6]); cell[3] = 1; cell[5] = Number.isFinite(v) ? v : 0; if (!Number.isFinite(v)) { cell[1] = '#NUM!'; cell[3] = 2; cell[5] = '#NUM!'; } }
    else if (typeof v === 'boolean') { cell[1] = v ? 'TRUE' : 'FALSE'; cell[3] = 2; cell[5] = v; }
    else { cell[1] = toStr(v); cell[3] = 0; cell[5] = toStr(v); }
    cell[7] = false; filled++;
    return v;
  };
  const range = (s, ref) => {
    const [a, b = a] = ref.split(':'), pa = /^([A-Z]+)(\d+)$/.exec(a), pb = /^([A-Z]+)(\d+)$/.exec(b);
    const c1 = colIdx(pa[1]), c2 = colIdx(pb[1]), r1 = Number(pa[2]) - 1, r2 = Number(pb[2]) - 1;
    const rows = [];
    if ((Math.abs(c2 - c1) + 1) * (Math.abs(r2 - r1) + 1) > 200000) throw ERR('#VALUE!');
    for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) { const row = []; for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) row.push(valueOf(s, c, r)); rows.push(row); }
    return { grid: rows };
  };
  const flat = (x) => (x && x.grid ? x.grid.flat() : [x]);
  const nums = (args, s) => {
    const out = [];
    for (const a of args) {
      const v = ev(a, s);
      if (v && v.grid) { for (const x of v.grid.flat()) { if (isErr(x)) throw x; if (typeof x === 'number') out.push(x); } }
      else { if (isErr(v)) throw v; const n = v === null ? null : toNum(v); if (isErr(n)) throw n; if (n !== null) out.push(n); }
    }
    return out;
  };

  const FN = {
    SUM: (a, s) => nums(a, s).reduce((x, y) => x + y, 0),
    AVERAGE: (a, s) => { const n = nums(a, s); if (!n.length) throw ERR('#DIV/0!'); return n.reduce((x, y) => x + y, 0) / n.length; },
    COUNT: (a, s) => nums(a, s).length,
    COUNTA: (a, s) => a.reduce((n, x) => n + flat(ev(x, s)).filter((v) => v !== null && v !== '').length, 0),
    MIN: (a, s) => { const n = nums(a, s); return n.length ? Math.min(...n) : 0; },
    MAX: (a, s) => { const n = nums(a, s); return n.length ? Math.max(...n) : 0; },
    MEDIAN: (a, s) => { const n = nums(a, s).sort((x, y) => x - y); if (!n.length) throw ERR('#NUM!'); const h = n.length >> 1; return n.length % 2 ? n[h] : (n[h - 1] + n[h]) / 2; },
    ROUND: (a, s) => { const n = toNum(ev(a[0], s)), d = a[1] ? toNum(ev(a[1], s)) : 0; if (isErr(n)) throw n; if (isErr(d)) throw d; return rounded(n, d, (x) => Math.sign(x) * Math.round(Math.abs(x) + 1e-12)); },
    ROUNDUP: (a, s) => { const n = toNum(ev(a[0], s)), d = a[1] ? toNum(ev(a[1], s)) : 0; if (isErr(n)) throw n; if (isErr(d)) throw d; return rounded(n, d, (x) => Math.sign(x) * Math.ceil(Math.abs(x) - 1e-12)); },
    ROUNDDOWN: (a, s) => { const n = toNum(ev(a[0], s)), d = a[1] ? toNum(ev(a[1], s)) : 0; if (isErr(n)) throw n; if (isErr(d)) throw d; return rounded(n, d, (x) => Math.sign(x) * Math.floor(Math.abs(x) + 1e-12)); },
    ABS: (a, s) => { const n = toNum(ev(a[0], s)); if (isErr(n)) throw n; return Math.abs(n); },
    SQRT: (a, s) => { const n = toNum(ev(a[0], s)); if (isErr(n)) throw n; if (n < 0) throw ERR('#NUM!'); return Math.sqrt(n); },
    INT: (a, s) => { const n = toNum(ev(a[0], s)); if (isErr(n)) throw n; return Math.floor(n); },
    MOD: (a, s) => { const n = toNum(ev(a[0], s)), d = toNum(ev(a[1], s)); if (isErr(n)) throw n; if (isErr(d)) throw d; if (d === 0) throw ERR('#DIV/0!'); return n - d * Math.floor(n / d); },
    POWER: (a, s) => { const n = toNum(ev(a[0], s)), d = toNum(ev(a[1], s)); if (isErr(n)) throw n; if (isErr(d)) throw d; return n ** d; },
    IF: (a, s) => { const c = ev(a[0], s); if (isErr(c)) throw c; return truthy(c) ? (a[1] ? ev(a[1], s) : true) : (a[2] ? ev(a[2], s) : false); },
    IFERROR: (a, s) => { try { const v = ev(a[0], s); return isErr(v) ? ev(a[1], s) : v; } catch (e) { if (isErr(e)) return ev(a[1], s); throw e; } },
    AND: (a, s) => a.every((x) => flat(ev(x, s)).every((v) => v === null || truthy(v))),
    OR: (a, s) => a.some((x) => flat(ev(x, s)).some((v) => v !== null && truthy(v))),
    NOT: (a, s) => !truthy(ev(a[0], s)),
    SUMIF: (a, s) => {
      const r = ev(a[0], s), crit = ev(a[1], s), sum = a[2] ? ev(a[2], s) : r;
      if (!r?.grid || !sum?.grid) throw ERR('#VALUE!');
      const rf = r.grid.flat(), sf = sum.grid.flat(); let t = 0;
      rf.forEach((v, i) => { if (!isErr(v) && meets(v, crit) && typeof sf[i] === 'number') t += sf[i]; });
      return t;
    },
    COUNTIF: (a, s) => { const r = ev(a[0], s), crit = ev(a[1], s); if (!r?.grid) throw ERR('#VALUE!'); return r.grid.flat().filter((v) => !isErr(v) && v !== null && meets(v, crit)).length; },
    AVERAGEIF: (a, s) => {
      const r = ev(a[0], s), crit = ev(a[1], s), avg = a[2] ? ev(a[2], s) : r;
      if (!r?.grid || !avg?.grid) throw ERR('#VALUE!');
      const rf = r.grid.flat(), af = avg.grid.flat(), got = [];
      rf.forEach((v, i) => { if (!isErr(v) && meets(v, crit) && typeof af[i] === 'number') got.push(af[i]); });
      if (!got.length) throw ERR('#DIV/0!'); return got.reduce((x, y) => x + y, 0) / got.length;
    },
    CONCATENATE: (a, s) => a.map((x) => flat(ev(x, s)).map(toStr).join('')).join(''),
    LEN: (a, s) => toStr(ev(a[0], s)).length,
    UPPER: (a, s) => toStr(ev(a[0], s)).toUpperCase(),
    LOWER: (a, s) => toStr(ev(a[0], s)).toLowerCase(),
    TRIM: (a, s) => toStr(ev(a[0], s)).trim().replace(/\s+/g, ' '),
    LEFT: (a, s) => { const n = a[1] ? toNum(ev(a[1], s)) : 1; if (isErr(n)) throw n; return toStr(ev(a[0], s)).slice(0, Math.max(0, n)); },
    RIGHT: (a, s) => { const n = a[1] ? toNum(ev(a[1], s)) : 1; if (isErr(n)) throw n; const t = toStr(ev(a[0], s)); return n <= 0 ? '' : t.slice(-n); },
  };
  FN.CONCAT = FN.CONCATENATE;

  const ev = (n, s) => {
    switch (n.t) {
      case 'lit': return n.v;
      case 'neg': { const v = toNum(ev(n.e, s)); if (isErr(v)) throw v; return n.v ? -v : v; }
      case 'ref': {
        const sh = n.sheet ? by.get(n.sheet.toLowerCase()) : s;
        if (!sh) throw ERR('#REF!');
        if (n.ref.includes(':')) return range(sh, n.ref);
        const m = /^([A-Z]+)(\d+)$/.exec(n.ref); const v = valueOf(sh, colIdx(m[1]), Number(m[2]) - 1);
        if (isErr(v)) throw v; return v;
      }
      case 'fn': { const f = FN[n.name]; if (!f) throw ERR('#NAME?'); return f(n.args, s); }
      case 'bin': {
        const l = ev(n.l, s), r = ev(n.r, s);
        if (isErr(l)) throw l; if (isErr(r)) throw r;
        if (n.op === '&') return toStr(l) + toStr(r);
        if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) {
          const a = l === null ? (typeof r === 'string' ? '' : 0) : l, b = r === null ? (typeof l === 'string' ? '' : 0) : r;
          const x = typeof a === 'string' && typeof b === 'string' ? [a.toLowerCase(), b.toLowerCase()] : [a, b];
          if (typeof a !== typeof b && n.op !== '=' && n.op !== '<>') return typeof a === 'string' ? n.op === '>' || n.op === '>=' : n.op === '<' || n.op === '<=';
          if (typeof a !== typeof b) return n.op === '<>';
          return n.op === '=' ? x[0] === x[1] : n.op === '<>' ? x[0] !== x[1] : n.op === '<' ? x[0] < x[1] : n.op === '>' ? x[0] > x[1] : n.op === '<=' ? x[0] <= x[1] : x[0] >= x[1];
        }
        const a = toNum(l), b = toNum(r);
        if (isErr(a)) throw a; if (isErr(b)) throw b;
        if (n.op === '+') return a + b; if (n.op === '-') return a - b; if (n.op === '*') return a * b;
        if (n.op === '/') { if (b === 0) throw ERR('#DIV/0!'); return a / b; }
        return a ** b;
      }
      default: throw ERR('#NAME?');
    }
  };

  for (const s of sheets) for (const [ri, , row] of s.rows) for (const c of row) if (c[7]) calc(s, c, c[0], ri);
  return filled;
}


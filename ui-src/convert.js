// A workbook as sheet_load gives it (the viewer's shape) -> the data Univer opens. Pure, so it is tested without a browser.
// Cell: [column, shown text, style, kind (1 number, 2 boolean or error), formula or '', raw value, number format].
const HIGHLIGHT = '#FFF1A8';
const rgb = (c) => ({ rgb: c });
const H = { left: 1, center: 2, right: 3 }, V = { top: 1, center: 2, bottom: 3 };

const edge = (s) => (s ? { s: 1, cl: rgb(/#[0-9a-fA-F]{3,8}\s*$/.exec(s)?.[0]?.trim() ?? '#000000') } : undefined);
/** The viewer's style ({ b, i, u, st, c, sz, bg, h, v, w, bt, bb, bl, br }) as a Univer style. */
export function styleOf(st = {}) {
  const o = {};
  if (st.b) o.bl = 1; if (st.i) o.it = 1; if (st.u) o.ul = { s: 1 }; if (st.st) o.st = { s: 1 };
  if (st.c) o.cl = rgb(st.c); if (st.sz) o.fs = st.sz; if (st.bg) o.bg = rgb(st.bg);
  if (H[st.h]) o.ht = H[st.h]; if (V[st.v]) o.vt = V[st.v]; if (st.w) o.tb = 3;
  const bd = { t: edge(st.bt), b: edge(st.bb), l: edge(st.bl), r: edge(st.br) };
  if (Object.values(bd).some(Boolean)) o.bd = Object.fromEntries(Object.entries(bd).filter(([, v]) => v));
  return o;
}

/** { data, names }: Univer's workbook data, and a Map from each sheet's id to its name. `highlights`: a Set of "Sheet!A1" to colour. */
export function toWorkbook(load, highlights = new Set(), activeName) {
  const styles = load.styles.map(styleOf), sheets = {}, order = [], names = new Map();
  load.sheets.forEach((s, i) => {
    const id = `sheet-${i}`; order.push(id); names.set(id, s.name);
    const cellData = {}, rowData = {}, columnData = {};
    for (const [ri, ht, row] of s.rows) {
      if (ht) rowData[ri] = { h: ht };
      for (const c of row) {
        const [ci, text, style, kind, f, raw, code] = c;
        const cell = {};
        if (f) { cell.f = `=${f}`; if (raw !== '' && raw !== undefined) cell.v = raw; }
        else if (typeof raw === 'number') { cell.v = raw; cell.t = 2; }
        else if (typeof raw === 'boolean') { cell.v = raw; cell.t = 3; }
        else if (raw !== '' && raw !== undefined) { cell.v = String(raw); cell.t = 1; }
        const st = { ...(styles[style] || {}) };
        if (code && code !== 'General' && typeof raw === 'number') st.n = { pattern: code };
        if (highlights.has(`${s.name}!${colName(ci)}${ri + 1}`)) st.bg = rgb(HIGHLIGHT);
        if (Object.keys(st).length) cell.s = st;
        if (!Object.keys(cell).length) continue;
        (cellData[ri] ||= {})[ci] = cell;
      }
    }
    s.widths.forEach((w, ci) => { if (w) columnData[ci] = { w }; else columnData[ci] = { hd: 1 }; });
    sheets[id] = {
      id, name: s.name, cellData, rowData, columnData, showGridlines: s.grid ? 1 : 0,
      rowCount: Math.max(s.nrows + 50, 100), columnCount: Math.max(s.ncols + 10, 26), defaultRowHeight: s.defH || 20,
      mergeData: s.merges.map(([r1, c1, r2, c2]) => ({ startRow: r1, startColumn: c1, endRow: r2, endColumn: c2 })),
    };
  });
  const active = order.find((id) => names.get(id) === activeName) ?? order[0];
  return { names, data: { id: `book-${load.path.length}-${load.mtimeMs}`, name: load.name, appVersion: '3.0.0-alpha', locale: 'enUS', sheetOrder: order, sheets, activeSheetId: active, styles: {} } };
}
function colName(i) { let s = ''; for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; }

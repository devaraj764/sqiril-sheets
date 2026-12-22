// Formatting cells in an .xlsx: bold, colours, fills, number formats, borders, alignment, merged cells and frozen panes. It patches the file's own
// styles part (adding the fonts, fills, borders and formats it needs and reusing any that are already there) and touches only the cells asked for;
// everything else in the workbook stays byte for byte. Nothing here touches the disk.
import { unzip } from './extract.js';
import { zip } from './office.js';
import { parseRange } from './analyze.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
const colName = (c) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const colNum = (letters) => { let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
export const MAX_CELLS = 5000;

export const COLOURS = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '00B050', blue: '0070C0', yellow: 'FFFF00', orange: 'FFC000', purple: '7030A0', grey: '808080', gray: '808080', lightgrey: 'D9D9D9', lightgray: 'D9D9D9', lightblue: 'DDEBF7', lightgreen: 'E2EFDA', lightyellow: 'FFF2CC', lightred: 'FCE4D6' };
const rgbOf = (c) => {
  const t = String(c).trim().toLowerCase().replace(/\s+/g, '');
  if (COLOURS[t]) return `FF${COLOURS[t]}`;
  const m = /^#?([0-9a-f]{6})$/.exec(t); if (m) return `FF${m[1].toUpperCase()}`;
  throw new Error(`${JSON.stringify(c)} is not a colour: use a name like red or light blue (${Object.keys(COLOURS).filter((k) => !/gray/.test(k)).join(', ')}) or a hex code like #1F77B4.`);
};
export const NUMBER_FORMATS = { general: 'General', number: '#,##0.00', integer: '#,##0', currency: '$#,##0.00', percent: '0.00%', percent0: '0%', date: 'yyyy-mm-dd', datetime: 'yyyy-mm-dd hh:mm', time: 'hh:mm', text: '@', scientific: '0.00E+00' };
const BUILTIN_ID = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '@': 49 };
const BORDER_STYLES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair'];

const sectionOf = (xml, tag) => { const m = new RegExp(`<${tag}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${tag}>)`).exec(xml); return m ? { at: m.index, len: m[0].length, attrs: m[1], body: m[2] ?? '' } : null; };
const childrenOf = (body, tag) => [...body.matchAll(new RegExp(`<${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</${tag}>)`, 'g'))].map((m) => m[0]);
const attrOf = (tag, name) => new RegExp(`\\s${name}="([^"]*)"`).exec(/^<[^>]*>/.exec(tag)?.[0] ?? '')?.[1];

const MINIMAL_STYLES = `${XML}<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

/** The workbook's styles, loaded once, grown as styles are asked for, and written back as XML. */
class StyleBook {
  constructor(xml) {
    this.xml = xml;
    this.fonts = childrenOf(sectionOf(xml, 'fonts')?.body ?? '', 'font');
    this.fills = childrenOf(sectionOf(xml, 'fills')?.body ?? '', 'fill');
    this.borders = childrenOf(sectionOf(xml, 'borders')?.body ?? '', 'border');
    this.xfs = childrenOf(sectionOf(xml, 'cellXfs')?.body ?? '', 'xf');
    this.fmts = new Map(childrenOf(sectionOf(xml, 'numFmts')?.body ?? '', 'numFmt').map((n) => [Number(attrOf(n, 'numFmtId')), unesc(attrOf(n, 'formatCode') ?? '')]));
    this.memo = new Map(); this.changed = false;
    if (!this.fonts.length || !this.fills.length || !this.borders.length || !this.xfs.length) throw new Error('This workbook\'s styles could not be read.');
  }
  add(list, item) { let i = list.indexOf(item); if (i < 0) { list.push(item); i = list.length - 1; this.changed = true; } return i; }
  fmtId(code) {
    if (code in BUILTIN_ID) return BUILTIN_ID[code];
    for (const [id, c] of this.fmts) if (c === code) return id;
    const id = Math.max(163, ...this.fmts.keys()) + 1; this.fmts.set(id, code); this.changed = true; return id;
  }
  font(baseId, s) {
    const f = this.fonts[baseId] ?? this.fonts[0], has = (t) => new RegExp(`<${t}\\b`).test(f);
    const keep = (t) => new RegExp(`<${t}\\b[^>]*?(?:/>|>[\\s\\S]*?</${t}>)`).exec(f)?.[0] ?? '';
    const flag = (t, want) => (want === undefined ? (has(t) && !/val="(0|false)"/.test(keep(t)) ? `<${t}/>` : '') : want ? `<${t}/>` : '');
    const size = s.size !== undefined ? `<sz val="${s.size}"/>` : keep('sz'), color = s.color !== undefined ? `<color rgb="${rgbOf(s.color)}"/>` : keep('color');
    const name = s.font !== undefined ? `<name val="${esc(s.font)}"/>` : keep('name'), scheme = s.font !== undefined ? '' : keep('scheme');
    const u = s.underline === undefined ? keep('u') : s.underline ? '<u/>' : '';
    return this.add(this.fonts, `<font>${flag('b', s.bold)}${flag('i', s.italic)}${flag('strike', s.strike)}${u}${size}${color}${name}${keep('family')}${keep('charset')}${scheme}</font>`);
  }
  fill(baseId, s) {
    if (s.fill === undefined) return baseId;
    if (s.fill === null || /^(none|clear|no)$/i.test(String(s.fill))) return 0;
    return this.add(this.fills, `<fill><patternFill patternType="solid"><fgColor rgb="${rgbOf(s.fill)}"/><bgColor indexed="64"/></patternFill></fill>`);
  }
  border(baseId, sides) {
    if (!sides) return baseId;
    const b = this.borders[baseId] ?? this.borders[0], open = /^<border\b[^>]*>/.exec(b)?.[0] ?? '<border>';
    const side = (name) => {
      const mine = sides[name], old = new RegExp(`<${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`).exec(b)?.[0] ?? `<${name}/>`;
      if (!mine) return old;
      return mine.style === 'none' ? `<${name}/>` : `<${name} style="${mine.style}"><color rgb="${mine.color}"/></${name}>`;
    };
    return this.add(this.borders, `${open.replace(/\/>$/, '>')}${side('left')}${side('right')}${side('top')}${side('bottom')}${side('diagonal')}</border>`);
  }
  /** The index of the cell format that is `baseId` with `s` applied ({ bold, italic, underline, strike, color, size, font, fill, numberFormat, align, valign, wrap, sides }). */
  xf(baseId, s) {
    const key = `${baseId}|${JSON.stringify(s)}`;
    if (this.memo.has(key)) return this.memo.get(key);
    const base = this.xfs[baseId] ?? this.xfs[0], get = (n) => Number(attrOf(base, n) ?? 0);
    const alignOld = /<alignment\b([^>]*?)\/?>/.exec(base)?.[1] ?? '', al = {};
    for (const m of alignOld.matchAll(/(\w+)="([^"]*)"/g)) al[m[1]] = m[2];
    if (s.align !== undefined) al.horizontal = s.align; if (s.valign !== undefined) al.vertical = s.valign; if (s.wrap !== undefined) { if (s.wrap) al.wrapText = '1'; else delete al.wrapText; } if (s.indent !== undefined) al.indent = String(s.indent);
    const alignXml = Object.keys(al).length ? `<alignment ${Object.entries(al).map(([k, v]) => `${k}="${v}"`).join(' ')}/>` : '';
    const prot = /<protection\b[^>]*?\/>/.exec(base)?.[0] ?? '';
    const fontId = ['bold', 'italic', 'underline', 'strike', 'color', 'size', 'font'].some((k) => s[k] !== undefined) ? this.font(get('fontId'), s) : get('fontId');
    const fillId = this.fill(get('fillId'), s), borderId = this.border(get('borderId'), s.sides), numFmtId = s.numberFormat !== undefined ? this.fmtId(s.numberFormat) : get('numFmtId');
    const inner = `${alignXml}${prot}`;
    const xf = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="${attrOf(base, 'xfId') ?? 0}"${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${alignXml ? ' applyAlignment="1"' : ''}${inner ? `>${inner}</xf>` : '/>'}`;
    const id = this.add(this.xfs, xf); this.memo.set(key, id); return id;
  }
  toXml() {
    let xml = this.xml;
    const put = (tag, items, extra = '') => {
      const sec = sectionOf(xml, tag), attrs = (sec?.attrs ?? '').replace(/\scount="[^"]*"/, '');
      const text = `<${tag} count="${items.length}"${attrs}>${items.join('')}</${tag}>`;
      if (sec) xml = xml.slice(0, sec.at) + text + xml.slice(sec.at + sec.len);
      else xml = xml.replace(new RegExp(extra), (m) => `${text}${m}`);
    };
    if (this.fmts.size) { const nf = [...this.fmts].map(([id, c]) => `<numFmt numFmtId="${id}" formatCode="${esc(c)}"/>`); put('numFmts', nf, '<fonts\\b'); }
    put('fonts', this.fonts); put('fills', this.fills); put('borders', this.borders); put('cellXfs', this.xfs);
    return xml;
  }
}

/** Put `s` on the cell tags of a row's body, in column order, creating the cells that are not there. Returns the new row XML. */
function restyleRow(rowXml, rowNum, c1, c2, xfOf) {
  const self = /\/>$/.test(/^<row\b[^>]*>/.exec(rowXml)[0]);
  const open = /^<row\b[^>]*>/.exec(rowXml)[0].replace(/\/>$/, '>').replace(/\sspans="[^"]*"/, ''), body = self ? '' : rowXml.slice(/^<row\b[^>]*>/.exec(rowXml)[0].length, -'</row>'.length);
  const cells = [...body.matchAll(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)];
  if (cells.map((m) => m[0]).join('') !== body) throw new Error(`Row ${rowNum} has something I cannot safely change.`);
  const byCol = new Map(cells.map((m) => [colNum(/\sr="([A-Z]+)\d+"/.exec(m[0])[1]), m[0]]));
  for (let c = c1; c <= c2; c++) {
    const ref = `${colName(c)}${rowNum}`, old = byCol.get(c);
    if (!old) { byCol.set(c, `<c r="${ref}" s="${xfOf(0, c, rowNum)}"/>`); continue; }
    const tag = /^<c\b[^>]*>/.exec(old)[0], was = Number(/\ss="(\d+)"/.exec(tag)?.[1] ?? 0), now = xfOf(was, c, rowNum);
    const fresh = /\ss="\d+"/.test(tag) ? tag.replace(/\ss="\d+"/, ` s="${now}"`) : tag.replace(/^<c\b/, `<c s="${now}"`);
    byCol.set(c, fresh + old.slice(tag.length));
  }
  return `${open}${[...byCol.entries()].sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('')}</row>`;
}

/** The sheet XML with `xfOf(oldIndex, col, row)` put on every cell of the box. */
function restyleSheet(xml, box, xfOf) {
  const sd = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(xml);
  if (!sd) throw new Error('This sheet could not be read.');
  const rows = [...(sd[1] ?? '').matchAll(/<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g)].map((m) => ({ n: Number(/\sr="(\d+)"/.exec(m[0])?.[1]), xml: m[0] }));
  if (rows.map((r) => r.xml).join('') !== (sd[1] ?? '')) throw new Error('This sheet has rows I cannot safely change.');
  const have = new Set(rows.map((r) => r.n));
  for (let r = box.r1 + 1; r <= box.r2 + 1; r++) if (!have.has(r)) rows.push({ n: r, xml: `<row r="${r}"/>` });
  rows.sort((a, b) => a.n - b.n);
  const out = rows.map((r) => (r.n >= box.r1 + 1 && r.n <= box.r2 + 1 ? restyleRow(r.xml, r.n, box.c1, box.c2, xfOf) : r.xml)).join('');
  return xml.slice(0, sd.index) + `<sheetData>${out}</sheetData>` + xml.slice(sd.index + sd[0].length);
}

/** Turn what the Copilot asked for (words) into what a style needs (values), or throw a sentence. */
export function normalise(a) {
  const s = {}, bad = [];
  for (const k of ['bold', 'italic', 'underline', 'strike', 'wrap']) if (a[k] !== undefined) s[k] = a[k] === true || a[k] === 'true';
  if (a.color !== undefined) s.color = a.color;
  if (a.fill !== undefined) s.fill = a.fill === false ? null : a.fill;
  if (a.size !== undefined) { const n = Number(a.size); if (!(n >= 1 && n <= 400)) bad.push('size is a font size like 11'); else s.size = n; }
  if (a.font !== undefined) s.font = String(a.font);
  if (a.numberFormat !== undefined) { const f = String(a.numberFormat); s.numberFormat = NUMBER_FORMATS[f.toLowerCase()] ?? f; }
  if (a.align !== undefined) { if (!['left', 'center', 'right', 'justify'].includes(a.align)) bad.push('align is left, center, right or justify'); else s.align = a.align; }
  if (a.valign !== undefined) { if (!['top', 'center', 'bottom'].includes(a.valign)) bad.push('valign is top, center or bottom'); else s.valign = a.valign; }
  if (a.border !== undefined) {
    if (!['all', 'outer', 'none', 'top', 'bottom', 'left', 'right', 'inner'].includes(a.border)) bad.push('border is all, outer, inner, none, top, bottom, left or right');
    s.border = a.border; s.borderStyle = a.borderStyle ?? 'thin';
    if (!BORDER_STYLES.includes(s.borderStyle)) bad.push(`borderStyle is one of ${BORDER_STYLES.join(', ')}`);
    s.borderColor = rgbOf(a.borderColor ?? 'black');
  }
  if (bad.length) throw new Error(bad.join('; ') + '.');
  if (s.color !== undefined) rgbOf(s.color); if (s.fill) rgbOf(s.fill);
  if (!Object.keys(s).length) throw new Error('Say what to change: bold, italic, underline, strike, color, fill, size, font, numberFormat, align, valign, wrap or border.');
  return s;
}

/** The sides a cell at (c, r) of a box gets for a border setting, or undefined for none asked. */
function sidesFor(s, box, c, r) {
  if (!s.border) return undefined;
  const on = { style: s.borderStyle, color: s.borderColor }, off = { style: 'none', color: 'FF000000' }, all = s.border === 'all', none = s.border === 'none';
  const edge = (cond) => (none ? off : cond ? on : undefined);
  const inner = s.border === 'inner';
  const top = edge(all || (s.border === 'outer' && r === box.r1) || s.border === 'top' && r === box.r1 || (inner && r > box.r1));
  const bottom = edge(all || (s.border === 'outer' && r === box.r2) || s.border === 'bottom' && r === box.r2 || (inner && r < box.r2));
  const left = edge(all || (s.border === 'outer' && c === box.c1) || s.border === 'left' && c === box.c1 || (inner && c > box.c1));
  const right = edge(all || (s.border === 'outer' && c === box.c2) || s.border === 'right' && c === box.c2 || (inner && c < box.c2));
  return { ...(top && { top }), ...(bottom && { bottom }), ...(left && { left }), ...(right && { right }) };
}

function load(buf) {
  const all = unzip(buf, () => true), names = Object.keys(all);
  if (!all['xl/workbook.xml']) throw new Error('This is not an Excel file.');
  return { all, names };
}
function stylesOf(all) {
  const had = !!all['xl/styles.xml'];
  const book = new StyleBook(had ? all['xl/styles.xml'].toString('utf8') : MINIMAL_STYLES);
  return { book, had };
}
function saveStyles(all, names, book, had) {
  all['xl/styles.xml'] = Buffer.from(book.toXml(), 'utf8');
  if (had) return;
  names.push('xl/styles.xml');
  const rels = all['xl/_rels/workbook.xml.rels'].toString('utf8'), id = `rId${Math.max(0, ...[...rels.matchAll(/\bId="rId(\d+)"/g)].map((m) => Number(m[1]))) + 1}`;
  all['xl/_rels/workbook.xml.rels'] = Buffer.from(rels.replace('</Relationships>', `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`), 'utf8');
  all['[Content_Types].xml'] = Buffer.from(all['[Content_Types].xml'].toString('utf8').replace('</Types>', '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'), 'utf8');
}

/**
 * Format a range of one sheet. `sheet` is { file }, `range` like "A1:D10", `a` what to change (see normalise). Returns { buf, cells }.
 * The cells keep their values; only their look changes. At most MAX_CELLS cells in one go.
 */
export function formatRange(buf, sheet, range, a) {
  const box = parseRange(range); if (!box) throw new Error('Give a range like A1:D10.');
  const cells = (box.c2 - box.c1 + 1) * (box.r2 - box.r1 + 1);
  if (cells > MAX_CELLS) throw new Error(`${range} is ${cells} cells: format at most ${MAX_CELLS} at a time (a column or a block at a time).`);
  const s = normalise(a), { all, names } = load(buf);
  if (!all[sheet.file]) throw new Error('This sheet is not in the file.');
  const { book, had } = stylesOf(all);
  const xml = restyleSheet(all[sheet.file].toString('utf8'), box, (old, c, rowNum) => book.xf(old, { ...s, sides: sidesFor(s, box, c, rowNum - 1), border: undefined, borderStyle: undefined, borderColor: undefined }));
  all[sheet.file] = Buffer.from(xml, 'utf8'); saveStyles(all, names, book, had);
  return { buf: zip(names.map((n) => ({ name: n, data: all[n] }))), cells };
}

const MERGE_BEFORE = /<phoneticPr\b|<conditionalFormatting\b|<dataValidations\b|<hyperlinks\b|<printOptions\b|<pageMargins\b|<pageSetup\b|<headerFooter\b|<rowBreaks\b|<colBreaks\b|<drawing\b|<legacyDrawing\b|<tableParts\b|<extLst\b/;
const cross = (a, b) => !(a.c2 < b.c1 || b.c2 < a.c1 || a.r2 < b.r1 || b.r2 < a.r1);
const rangeOf = (box) => `${colName(box.c1)}${box.r1 + 1}:${colName(box.c2)}${box.r2 + 1}`;

/** Merge (or, with merge false, unmerge) a range of one sheet. Merging keeps the top-left value, as Excel does. */
export function mergeRange(buf, sheet, range, merge = true) {
  const box = parseRange(range); if (!box || (box.c1 === box.c2 && box.r1 === box.r2)) throw new Error('Give a range of more than one cell, like A1:C1.');
  const { all, names } = load(buf); if (!all[sheet.file]) throw new Error('This sheet is not in the file.');
  let xml = all[sheet.file].toString('utf8');
  const sec = /<mergeCells\b[^>]*?(?:\/>|>([\s\S]*?)<\/mergeCells>)/.exec(xml);
  let list = [...(sec?.[1] ?? '').matchAll(/<mergeCell\b[^>]*\sref="([^"]+)"/g)].map((m) => m[1]);
  const mine = list.filter((r) => { try { return cross(parseRange(r), box); } catch { return false; } });
  if (merge) {
    if (mine.length) throw new Error(`${range} overlaps merged cells (${mine.join(', ')}). Unmerge them first.`);
    list.push(rangeOf(box));
  } else {
    if (!mine.length) return { buf, changed: false };
    list = list.filter((r) => !mine.includes(r));
  }
  const text = list.length ? `<mergeCells count="${list.length}">${list.map((r) => `<mergeCell ref="${r}"/>`).join('')}</mergeCells>` : '';
  if (sec) xml = xml.slice(0, sec.index) + text + xml.slice(sec.index + sec[0].length);
  else { const at = MERGE_BEFORE.exec(xml); xml = at ? xml.slice(0, at.index) + text + xml.slice(at.index) : xml.replace('</worksheet>', `${text}</worksheet>`); }
  all[sheet.file] = Buffer.from(xml, 'utf8');
  return { buf: zip(names.map((n) => ({ name: n, data: all[n] }))), changed: true };
}

/** Freeze the top `rows` rows and left `cols` columns of a sheet (0 and 0 unfreezes). */
export function freezePanes(buf, sheet, rows = 0, cols = 0) {
  if (!(Number.isInteger(rows) && rows >= 0 && rows <= 1000 && Number.isInteger(cols) && cols >= 0 && cols <= 100)) throw new Error('rows and cols are whole numbers (0 or more).');
  const { all, names } = load(buf); if (!all[sheet.file]) throw new Error('This sheet is not in the file.');
  let xml = all[sheet.file].toString('utf8');
  if (!/<sheetViews\b/.test(xml)) { const at = /<sheetFormatPr\b|<cols\b|<sheetData\b/.exec(xml); if (!at) throw new Error('This sheet could not be read.'); xml = xml.slice(0, at.index) + '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' + xml.slice(at.index); }
  const m = /<sheetView\b([^>]*?)(?:\/>|>([\s\S]*?)<\/sheetView>)/.exec(xml);
  const attrs = m[1].replace(/\s*\/$/, ''), kids = (m[2] ?? '').replace(/<pane\b[^>]*\/>/g, '').replace(/<selection\b[^>]*\/>/g, '');
  const pane = rows || cols ? `<pane${cols ? ` xSplit="${cols}"` : ''}${rows ? ` ySplit="${rows}"` : ''} topLeftCell="${colName(cols)}${rows + 1}" activePane="${rows && cols ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight'}" state="frozen"/>` : '';
  const sel = rows && cols ? '<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight"/>' : rows ? '<selection pane="bottomLeft"/>' : cols ? '<selection pane="topRight"/>' : '<selection/>';
  xml = xml.slice(0, m.index) + `<sheetView${attrs}>${pane}${sel}${kids}</sheetView>` + xml.slice(m.index + m[0].length);
  all[sheet.file] = Buffer.from(xml, 'utf8');
  return { buf: zip(names.map((n) => ({ name: n, data: all[n] }))) };
}

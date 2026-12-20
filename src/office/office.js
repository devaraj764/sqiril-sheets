// Copied from Sqiril Copilot (packages/core/lib/brain/office.js, MIT) so this app runs on its own. Keep in step with it.
// Making and changing Word (.docx), Excel (.xlsx) and PowerPoint (.pptx) files without any library. They are zip archives of XML, so Node's
// own zlib is enough: `zip` writes one, `edit` changes the text inside an existing one and keeps everything else (pictures, styles,
// formulas) as it was, `makeDocx` and `makeXlsx` build a plain new file from text. Nothing here touches the disk: callers pass and get Buffers.
import zlib from 'node:zlib';
import { unzip } from './extract.js';

const TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = (buf) => { let c = 0xffffffff; for (let i = 0; i < buf.length; i++) c = TABLE[(c ^ buf[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };

/** A zip archive of [{ name, data: Buffer }], in that order. */
export function zip(entries) {
  const local = [], central = [];
  let at = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name, 'utf8'), raw = Buffer.isBuffer(e.data) ? e.data : Buffer.from(e.data);
    const packed = zlib.deflateRawSync(raw), crc = crc32(raw);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6); lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(0, 10); lh.writeUInt16LE(0x21, 12); lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(packed.length, 18); lh.writeUInt32LE(raw.length, 22); lh.writeUInt16LE(name.length, 26);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(0x0800, 8); ch.writeUInt16LE(8, 10);
    ch.writeUInt16LE(0, 12); ch.writeUInt16LE(0x21, 14); ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(packed.length, 20); ch.writeUInt32LE(raw.length, 24); ch.writeUInt16LE(name.length, 28); ch.writeUInt32LE(at, 42);
    local.push(lh, name, packed); central.push(ch, name);
    at += 30 + name.length + packed.length;
  }
  const dir = Buffer.concat(central), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10); end.writeUInt32LE(dir.length, 12); end.writeUInt32LE(at, 16);
  return Buffer.concat([...local, dir, end]);
}

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unesc = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => {
  if (e[0] === '#') { const c = e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return c > 0 && c < 0x110000 ? String.fromCodePoint(c) : ''; }
  return ENT[e] ?? m;
});
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/* ---------- changing the text of an existing file ---------- */

// For each kind: which parts hold text, what a paragraph is, and what a run of text is.
const KINDS = {
  docx: { parts: /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/, para: /<w:p[ >][\s\S]*?<\/w:p>/g, run: /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g, open: (t) => `<w:t xml:space="preserve">${t}</w:t>` },
  pptx: { parts: /^ppt\/(slides\/slide|notesSlides\/notesSlide)\d+\.xml$/, para: /<a:p[ >][\s\S]*?<\/a:p>/g, run: /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g, open: (t) => `<a:t>${t}</a:t>` },
  xlsx: { parts: /^xl\/(sharedStrings|worksheets\/sheet\d+)\.xml$/, para: /<si>[\s\S]*?<\/si>|<is>[\s\S]*?<\/is>/g, run: /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, open: (t) => `<t xml:space="preserve">${t}</t>` },
};
export const editable = (name) => /\.(docx|pptx|xlsx)$/i.test(name);

/**
 * Replace text inside a Word, PowerPoint or Excel file. `changes` is [{ find, replace }]; a change applies to every paragraph (or cell, or
 * text box) that contains `find`, even when Word split it into several runs. The first run keeps the paragraph's look and the other runs
 * of that paragraph are emptied, so a paragraph with several fonts takes the look of its first one. Returns { buf, done, missing }.
 */
export function edit(name, buf, changes) {
  const kind = KINDS[/\.(docx|pptx|xlsx)$/i.exec(name)?.[1]?.toLowerCase()];
  if (!kind) throw new Error('Only Word (.docx), PowerPoint (.pptx) and Excel (.xlsx) files can be changed this way.');
  const list = (Array.isArray(changes) ? changes : []).filter((c) => c && typeof c.find === 'string' && c.find !== '').map((c) => ({ find: c.find, replace: String(c.replace ?? '') }));
  if (!list.length) throw new Error('Give changes as a list of { find, replace }.');
  const all = unzip(buf, () => true);
  const names = Object.keys(all);
  if (!names.length) throw new Error('This file is damaged or not a real Office file.');
  const done = list.map(() => 0);
  for (const n of names) {
    if (!kind.parts.test(n) || !all[n]) continue;
    const xml = all[n].toString('utf8');
    const out = xml.replace(kind.para, (p) => {
      const runs = [...p.matchAll(kind.run)];
      if (!runs.length) return p;
      let text = runs.map((r) => unesc(r[1])).join(''), changed = false;
      list.forEach((c, i) => { if (text.includes(c.find)) { done[i] += text.split(c.find).length - 1; text = text.split(c.find).join(c.replace); changed = true; } });
      if (!changed) return p;
      let first = true;
      return p.replace(kind.run, () => { if (first) { first = false; return kind.open(esc(text)); } return kind.open(''); });
    });
    if (out !== xml) all[n] = Buffer.from(out, 'utf8');
  }
  if (!done.some(Boolean)) return { buf: null, done: [], missing: list.map((c) => c.find) };
  return { buf: zip(names.filter((n) => all[n]).map((n) => ({ name: n, data: all[n] }))), done: list.filter((_, i) => done[i]).map((c) => c.find), missing: list.filter((_, i) => !done[i]).map((c) => c.find) };
}

/* ---------- cells of an Excel file ---------- */

const colNum = (ref) => { let n = 0; for (const ch of /^[A-Z]+/.exec(ref)?.[0] ?? '') n = n * 26 + ch.charCodeAt(0) - 64; return n; };
const NUMBER = /^-?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/;

/** What a typed value becomes in a cell: a number, a percentage as a fraction, a formula (starts with =) or text. */
function cellValue(raw) {
  const t = String(raw ?? '');
  const bare = t.trim().replace(/,(?=\d{3}\b)/g, '');
  if (t.startsWith('=') && t.length > 1) return { f: t.slice(1) };
  if (NUMBER.test(bare)) return { n: bare };
  if (/^-?(\d+\.?\d*|\.\d+)%$/.test(bare)) return { n: String(Number(bare.slice(0, -1)) / 100) };
  return t === '' ? {} : { s: t };
}

function cellXml(ref, style, v) {
  const s = style ? ` s="${style}"` : '';
  if (v.f !== undefined) return `<c r="${ref}"${s}><f>${esc(v.f)}</f></c>`;
  if (v.n !== undefined) return `<c r="${ref}"${s}><v>${v.n}</v></c>`;
  if (v.s !== undefined) return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(v.s)}</t></is></c>`;
  return `<c r="${ref}"${s}/>`;
}

/** Put a value into one cell of a worksheet's XML, keeping the cell's look (style) and everything else in the sheet. */
function setCell(xml, ref, raw) {
  if (!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(ref)) throw new Error(`${ref} is not a cell.`);
  const v = cellValue(raw), at = new RegExp(`<c r="${ref}"(?:[^>]*?/>|[^>]*>[\\s\\S]*?</c>)`);
  const old = at.exec(xml)?.[0];
  if (old) return xml.replace(at, () => cellXml(ref, /\ss="(\d+)"/.exec(/^<c\b[^>]*/.exec(old)[0])?.[1], v));
  const rowN = /\d+/.exec(ref)[0], cell = cellXml(ref, '', v), want = colNum(ref);
  const rowRe = new RegExp(`<row r="${rowN}"(?:[^>]*?/>|[^>]*>[\\s\\S]*?</row>)`), row = rowRe.exec(xml)?.[0];
  if (row) {
    const open = /^<row\b[^>]*?(\/?)>/.exec(row), attrs = open[0].replace(/\/?>$/, '');
    const body = open[1] ? '' : row.slice(open[0].length, -'</row>'.length);
    const cells = [...body.matchAll(/<c r="([A-Z]+)\d+"(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/c>)/g)];
    const next = cells.find((m) => colNum(m[1]) > want);
    const joined = next ? body.slice(0, next.index) + cell + body.slice(next.index) : body + cell;
    return xml.replace(rowRe, () => `${attrs}>${joined}</row>`);
  }
  const rows = [...xml.matchAll(/<row r="(\d+)"/g)], after = rows.find((m) => Number(m[1]) > Number(rowN)), made = `<row r="${rowN}">${cell}</row>`;
  if (after) return xml.slice(0, after.index) + made + xml.slice(after.index);
  if (/<sheetData\s*\/>/.test(xml)) return xml.replace(/<sheetData\s*\/>/, () => `<sheetData>${made}</sheetData>`);
  if (!xml.includes('</sheetData>')) throw new Error('This sheet could not be read.');
  return xml.replace('</sheetData>', () => `${made}</sheetData>`);
}

/**
 * Change cells in an Excel file. `edits` is [{ file, ref, value }]: `file` is the sheet's part inside the workbook (the viewer gives it),
 * `ref` like "B2", `value` what was typed (numbers become numbers, a leading = a formula, anything else text). The cell keeps its look.
 * The workbook is set to recalculate when opened, and the stale calculation chain is dropped, so Excel never asks to repair the file.
 */
export function setCells(buf, edits) {
  const list = (Array.isArray(edits) ? edits : []).filter((e) => e && /^xl\/worksheets\/[\w.-]+\.xml$/.test(String(e.file)) && typeof e.ref === 'string');
  if (!list.length) throw new Error('Nothing to change.');
  const all = unzip(buf, () => true), names = Object.keys(all);
  if (!all['xl/workbook.xml']) throw new Error('This is not an Excel file.');
  const done = [], missing = [];
  for (const e of list) {
    const part = all[e.file];
    if (!part) { missing.push(`${e.ref}`); continue; }
    try { all[e.file] = Buffer.from(setCell(part.toString('utf8'), e.ref.toUpperCase(), e.value), 'utf8'); done.push(e.ref); } catch { missing.push(e.ref); }
  }
  if (!done.length) return { buf: null, done, missing };
  let wb = all['xl/workbook.xml'].toString('utf8');
  wb = /<calcPr\b/.test(wb) ? wb.replace(/<calcPr\b([^>]*?)(\/?)>/, (m, a, c) => `<calcPr${a.replace(/\sfullCalcOnLoad="[^"]*"/, '')} fullCalcOnLoad="1"${c}>`) : wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
  all['xl/workbook.xml'] = Buffer.from(wb, 'utf8');
  const keep = names.filter((n) => n !== 'xl/calcChain.xml');
  if (all['[Content_Types].xml']) all['[Content_Types].xml'] = Buffer.from(all['[Content_Types].xml'].toString('utf8').replace(/<Override\b[^>]*calcChain[^>]*\/>/g, ''), 'utf8');
  const rel = 'xl/_rels/workbook.xml.rels';
  if (all[rel]) all[rel] = Buffer.from(all[rel].toString('utf8').replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, ''), 'utf8');
  return { buf: zip(keep.filter((n) => all[n]).map((n) => ({ name: n, data: all[n] }))), done, missing };
}

/* ---------- column widths and row heights ---------- */

const attrOf = (tag, name) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];
/** A tag with one attribute set (added when it is not there). */
const withAttr = (tag, name, value) => (attrOf(tag, name) === undefined ? tag.replace(/\s*\/?>$/, (end) => ` ${name}="${value}"${end.trim() === '/>' ? '/>' : '>'}`) : tag.replace(new RegExp(`(\\s${name}=")[^"]*(")`), `$1${value}$2`));
const withoutAttr = (tag, name) => tag.replace(new RegExp(`\\s${name}="[^"]*"`), '');
/** Pixels (what the editor works in) as the file stores them: a column width in characters (as the viewer reads it back: px = chars * 7 + 5), a row height in points. */
const toChars = (px) => Math.round(((px - 5) / 7) * 100) / 100;
const toPoints = (px) => Math.round(px * 75) / 100;

/** Set one column's width (0-based `col`, in pixels) in a worksheet's XML: a range of columns that shares a <col> is split so only this one changes, and its other attributes (style) stay. */
export function setColWidth(xml, col, px) {
  const n = col + 1, w = toChars(px);
  const made = (tag, min, max) => withAttr(withAttr(tag, 'min', min), 'max', max);
  const m = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(xml);
  const tags = m ? [...m[1].matchAll(/<col\b[^>]*?\/>/g)].map((x) => x[0]) : [];
  const out = []; let placed = false;
  for (const t of tags) {
    const lo = Number(attrOf(t, 'min')), hi = Number(attrOf(t, 'max'));
    if (!(lo <= n && n <= hi)) { out.push(t); continue; }
    if (lo < n) out.push(made(t, lo, n - 1));
    out.push(withAttr(withAttr(withoutAttr(made(t, n, n), 'hidden'), 'width', w), 'customWidth', '1'));
    if (n < hi) out.push(made(t, n + 1, hi));
    placed = true;
  }
  if (!placed) out.push(`<col min="${n}" max="${n}" width="${w}" customWidth="1"/>`);
  out.sort((a, b) => Number(attrOf(a, 'min')) - Number(attrOf(b, 'min')));
  const block = `<cols>${out.join('')}</cols>`;
  if (m) return xml.replace(m[0], () => block);
  if (/<sheetData\b/.test(xml)) return xml.replace(/<sheetData\b/, () => `${block}<sheetData`);
  throw new Error('This sheet could not be read.');
}

/** Set one row's height (0-based `row`, in pixels) in a worksheet's XML, keeping the row's cells and other attributes; a row that is not there yet is added. */
export function setRowHeight(xml, row, px) {
  const rowN = row + 1, ht = toPoints(px);
  const rowRe = new RegExp(`<row r="${rowN}"(?:[^>]*?/>|[^>]*>[\\s\\S]*?</row>)`), old = rowRe.exec(xml)?.[0];
  if (old) {
    const open = /^<row\b[^>]*?\/?>/.exec(old)[0];
    return xml.replace(rowRe, () => old.replace(open, withAttr(withAttr(withoutAttr(withoutAttr(open, 'ht'), 'customHeight'), 'ht', ht), 'customHeight', '1')));
  }
  const made = `<row r="${rowN}" ht="${ht}" customHeight="1"/>`, after = [...xml.matchAll(/<row r="(\d+)"/g)].find((x) => Number(x[1]) > rowN);
  if (after) return xml.slice(0, after.index) + made + xml.slice(after.index);
  if (/<sheetData\s*\/>/.test(xml)) return xml.replace(/<sheetData\s*\/>/, () => `<sheetData>${made}</sheetData>`);
  if (!xml.includes('</sheetData>')) throw new Error('This sheet could not be read.');
  return xml.replace('</sheetData>', () => `${made}</sheetData>`);
}

/**
 * Change column widths and row heights in an Excel file. `edits` is [{ file, col | row, size }]: `file` is the sheet's part (the viewer gives it), `col` or `row` a
 * 0-based index, `size` in pixels. Nothing else in the file changes (no recalculation is needed).
 */
export function setLayout(buf, edits) {
  const list = (Array.isArray(edits) ? edits : []).filter((e) => e && /^xl\/worksheets\/[\w.-]+\.xml$/.test(String(e.file)));
  if (!list.length) throw new Error('Nothing to change.');
  const all = unzip(buf, () => true), names = Object.keys(all);
  if (!all['xl/workbook.xml']) throw new Error('This is not an Excel file.');
  const done = [], missing = [];
  for (const e of list) {
    const part = all[e.file], isCol = Number.isInteger(e.col), isRow = Number.isInteger(e.row), size = Number(e.size);
    const label = isCol ? `column ${e.col + 1}` : `row ${e.row + 1}`;
    if (!part || isCol === isRow || !(size >= 1) || (isCol && (e.col < 0 || e.col > 16383)) || (isRow && (e.row < 0 || e.row > 1048575))) { missing.push(label); continue; }
    try { all[e.file] = Buffer.from(isCol ? setColWidth(part.toString('utf8'), e.col, Math.min(Math.max(size, 8), 1500)) : setRowHeight(part.toString('utf8'), e.row, Math.min(Math.max(size, 4), 800)), 'utf8'); done.push(label); } catch { missing.push(label); }
  }
  if (!done.length) return { buf: null, done, missing };
  return { buf: zip(names.filter((n) => all[n]).map((n) => ({ name: n, data: all[n] }))), done, missing };
}

/** What the viewer sends when someone saves an edited Office file: { changes: [{find, replace}] } for text, { cells: [{file, ref, value}] } for Excel. */
export function apply(name, buf, payload) {
  const ext = /\.(docx|pptx|xlsx)$/i.exec(name)?.[1]?.toLowerCase();
  if (!ext) throw new Error('Only Word, Excel and PowerPoint files can be edited here.');
  if (ext === 'xlsx' && payload?.cells?.length) return setCells(buf, payload.cells);
  if (payload?.changes?.length) return edit(name, buf, payload.changes);
  throw new Error('Nothing to change.');
}

/* ---------- new files from text ---------- */

/** A new Word file from simple markdown: # headings, - bullets, 1. numbers, **bold** and *italic*, blank line between paragraphs. */
export function makeDocx(text) {
  const runs = (s) => s.split(/(\*\*[^*]+\*\*|\*[^*]+\*)/).filter(Boolean).map((part) => {
    const bold = /^\*\*[^*]+\*\*$/.test(part), it = !bold && /^\*[^*]+\*$/.test(part);
    const t = bold ? part.slice(2, -2) : it ? part.slice(1, -1) : part;
    return `<w:r>${bold || it ? `<w:rPr>${bold ? '<w:b/>' : ''}${it ? '<w:i/>' : ''}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
  }).join('');
  const para = (s, style, bullet) => `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ''}${bullet ? '<w:ind w:left="540" w:hanging="270"/>' : ''}</w:pPr>${runs(bullet ? `${bullet} ${s}` : s)}</w:p>`;
  const body = String(text).replace(/\r\n?/g, '\n').split('\n').map((line) => {
    const h = /^(#{1,3})\s+(.*)$/.exec(line), b = /^\s*[-*•]\s+(.*)$/.exec(line), n = /^\s*(\d+)[.)]\s+(.*)$/.exec(line);
    if (h) return para(h[2], `Heading${h[1].length}`);
    if (b) return para(b[1], '', '•');
    if (n) return para(n[2], '', `${n[1]}.`);
    return line.trim() ? para(line) : '<w:p/>';
  }).join('');
  const sz = (id, name, size, bold) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="240" w:after="80"/></w:pPr><w:rPr>${bold ? '<w:b/>' : ''}<w:sz w:val="${size}"/></w:rPr></w:style>`;
  return zip([
    { name: '[Content_Types].xml', data: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>` },
    { name: '_rels/.rels', data: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>` },
    { name: 'word/_rels/document.xml.rels', data: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: 'word/styles.xml', data: `${XML}<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>${sz('Heading1', 'heading 1', 36, true)}${sz('Heading2', 'heading 2', 28, true)}${sz('Heading3', 'heading 3', 24, true)}</w:styles>` },
    { name: 'word/document.xml', data: `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>` },
  ]);
}

const colName = (i) => { let s = ''; for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
function csvRows(text) {
  const rows = []; let row = [], cell = '', q = false;
  const src = String(text).replace(/\r\n?/g, '\n');
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (q) { if (c === '"') { if (src[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
    else if (c === '"' && cell === '') q = true;
    else if (c === ',' || c === '\t') { row.push(cell); cell = ''; }
    else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += c;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows;
}

/** A new Excel file from CSV text. Several sheets: put "--- Sheet: Name ---" on a line before each sheet's rows (what reading a workbook gives). */
export function makeXlsx(text) {
  const parts = String(text).replace(/\r\n?/g, '\n').split(/^--- Sheet: (.*?) ---\s*$/m);
  const sheets = [];
  if (parts.length === 1) sheets.push({ name: 'Sheet1', csv: parts[0] });
  else { if (parts[0].trim()) sheets.push({ name: 'Sheet1', csv: parts[0] }); for (let i = 1; i < parts.length; i += 2) sheets.push({ name: parts[i], csv: (parts[i + 1] ?? '').replace(/^\n/, '') }); }
  const used = new Set();
  const named = sheets.slice(0, 20).map((s, i) => { let n = (s.name.replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 31)) || `Sheet${i + 1}`; while (used.has(n.toLowerCase())) n = `${n.slice(0, 28)}_${i}`; used.add(n.toLowerCase()); return { ...s, name: n }; });
  const sheetXml = (csv) => `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${csvRows(csv).map((r, y) => `<row r="${y + 1}">${r.map((v, x) => {
    if (v === '') return '';
    const ref = `${colName(x)}${y + 1}`;
    return /^-?\d+(\.\d+)?$/.test(v.trim()) && v.trim().length < 16 ? `<c r="${ref}"><v>${v.trim()}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  }).join('')}</row>`).join('')}</sheetData></worksheet>`;
  return zip([
    { name: '[Content_Types].xml', data: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${named.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>` },
    { name: '_rels/.rels', data: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${named.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${named.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}</Relationships>` },
    ...named.map((s, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: sheetXml(s.csv) })),
  ]);
}

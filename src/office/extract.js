// Copied from Sqiril Copilot (packages/core/lib/brain/extract.js, MIT) so this app runs on its own. Keep in step with it.
// Plain text out of the document types people attach: PDF, Word (.docx), Excel (.xlsx), PowerPoint (.pptx) and OpenDocument files.
// No dependencies: Office files are zip archives of XML, which Node's own zlib can open; a PDF goes through `pdftotext` when it is
// installed. Everything here is synchronous, best effort and never throws: it returns { text, note } or null when nothing readable came out.
import zlib from 'node:zlib';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';

const LIMIT = 400 * 1024; // never keep more than this much extracted text

/** The files of a zip archive that match `want(name)`, as { name -> Buffer }. Reads the central directory, so it is safe on any zip. */
export function unzip(buf, want) {
  const out = {};
  let end = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) if (buf.readUInt32LE(i) === 0x06054b50) { end = i; break; }
  if (end < 0) return out;
  let n = buf.readUInt16LE(end + 10), p = buf.readUInt32LE(end + 16);
  while (n-- > 0 && p + 46 <= buf.length && buf.readUInt32LE(p) === 0x02014b50) {
    const method = buf.readUInt16LE(p + 10), csize = buf.readUInt32LE(p + 20), nlen = buf.readUInt16LE(p + 28);
    const xlen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32), local = buf.readUInt32LE(p + 42);
    const name = buf.toString('utf8', p + 46, p + 46 + nlen);
    p += 46 + nlen + xlen + clen;
    if (!want(name) || buf.readUInt32LE(local) !== 0x04034b50) continue;
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const raw = buf.subarray(start, start + csize);
    try { out[name] = method === 0 ? raw : method === 8 ? zlib.inflateRawSync(raw, { maxOutputLength: 64 * 1024 * 1024 }) : null; } catch { out[name] = null; }
  }
  return out;
}

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const decode = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => {
  if (e[0] === '#') { const c = e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return c > 0 && c < 0x110000 ? String.fromCodePoint(c) : ''; }
  return ENT[e] ?? m;
});
const strip = (xml) => decode(xml.replace(/<[^>]+>/g, ''));
const num = (name) => Number(/(\d+)\.xml$/.exec(name)?.[1] ?? 0);

function docx(buf) {
  const z = unzip(buf, (n) => n === 'word/document.xml');
  const xml = z['word/document.xml']?.toString('utf8');
  if (!xml) return null;
  const paras = xml.split(/<\/w:p>/).map((p) => strip(p.replace(/<w:tab\/>/g, '\t').replace(/<w:br\/>/g, '\n').replace(/<w:t[^>]*>/g, '<w:t>')).trim()).filter(Boolean);
  return paras.join('\n');
}

function pptx(buf) {
  const z = unzip(buf, (n) => /^ppt\/(slides\/slide|notesSlides\/notesSlide)\d+\.xml$/.test(n));
  const slides = Object.keys(z).filter((n) => n.includes('/slides/')).sort((a, b) => num(a) - num(b));
  if (!slides.length) return null;
  return slides.map((n, i) => {
    const text = (z[n]?.toString('utf8') ?? '').split(/<\/a:p>/).map((p) => strip(p).trim()).filter(Boolean).join('\n');
    const notes = z[`ppt/notesSlides/notesSlide${num(n)}.xml`]?.toString('utf8');
    const nt = notes ? notes.split(/<\/a:p>/).map((p) => strip(p).trim()).filter((l) => l && !/^\d+$/.test(l)).join('\n') : '';
    return `--- Slide ${i + 1} ---\n${text}${nt ? `\nNotes: ${nt}` : ''}`;
  }).join('\n\n');
}

const colIndex = (ref) => [...ref.replace(/\d+/g, '')].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
const csvCell = (v) => (/[",\n\t]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);

function xlsx(buf) {
  const z = unzip(buf, (n) => n === 'xl/workbook.xml' || n === 'xl/sharedStrings.xml' || n === 'xl/_rels/workbook.xml.rels' || /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
  const sheets = Object.keys(z).filter((n) => n.startsWith('xl/worksheets/')).sort((a, b) => num(a) - num(b));
  if (!sheets.length) return null;
  const shared = [...(z['xl/sharedStrings.xml']?.toString('utf8') ?? '').matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => strip(m[1].replace(/<rPh[\s\S]*?<\/rPh>/g, '')));
  const names = [...(z['xl/workbook.xml']?.toString('utf8') ?? '').matchAll(/<sheet [^>]*name="([^"]*)"/g)].map((m) => decode(m[1]));
  return sheets.map((n, si) => {
    const rows = [];
    for (const r of (z[n]?.toString('utf8') ?? '').matchAll(/<row[^>]*>([\s\S]*?)<\/row>/g)) {
      const cells = [];
      for (const c of r[1].matchAll(/<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = /r="([A-Z]+\d+)"/.exec(c[1])?.[1], type = /t="(\w+)"/.exec(c[1])?.[1], body = c[2] ?? '';
        const v = /<v>([\s\S]*?)<\/v>/.exec(body)?.[1];
        let val = '';
        if (type === 's' && v !== undefined) val = shared[Number(v)] ?? '';
        else if (type === 'inlineStr') val = strip(body);
        else if (v !== undefined) val = decode(v);
        cells[ref ? colIndex(ref) : cells.length] = val;
      }
      if (cells.some((x) => x)) rows.push(Array.from(cells, (x) => csvCell(x ?? '')).join(','));
    }
    return `--- Sheet: ${names[si] || `Sheet${si + 1}`} ---\n${rows.join('\n')}`;
  }).join('\n\n');
}

function odf(buf) {
  const xml = unzip(buf, (n) => n === 'content.xml')['content.xml']?.toString('utf8');
  if (!xml) return null;
  return xml.split(/<\/text:p>|<\/text:h>|<\/table:table-row>/).map((p) => strip(p.replace(/<text:tab\/>/g, '\t').replace(/<\/table:table-cell>/g, ' | ')).trim()).filter(Boolean).join('\n');
}

let hasPdftotext;
function pdf(file, buf) {
  if (hasPdftotext === false) return null;
  const r = spawnSync('pdftotext', ['-layout', '-q', file, '-'], { encoding: 'utf8', maxBuffer: 32 * 1024 * 1024, timeout: 30000 });
  if (r.error?.code === 'ENOENT') { hasPdftotext = false; return null; }
  hasPdftotext = true;
  return r.status === 0 ? r.stdout : null;
}

const BY_EXT = { docx, pptx, xlsx, xlsm: xlsx, odt: odf, ods: odf, odp: odf };

/** Whether this file name is a kind we can read. */
export const readable = (name) => /\.(pdf|docx|pptx|xlsx|xlsm|odt|ods|odp)$/i.test(name);

/** { text, truncated } for a document, or { note } saying why nothing could be read (scanned PDF, no pdftotext, damaged file). */
export function extract(name, file) {
  const ext = /\.(\w+)$/.exec(name)?.[1]?.toLowerCase();
  try {
    let text;
    if (ext === 'pdf') {
      text = pdf(file);
      if (text === null) return { note: hasPdftotext === false ? 'PDF text could not be read here (the pdftotext tool is not installed).' : 'PDF text could not be read (the file may be damaged or protected).' };
    } else if (BY_EXT[ext]) text = BY_EXT[ext](fs.readFileSync(file));
    else return null;
    text = String(text ?? '').replace(/\r\n?/g, '\n').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
    if (!text) return { note: ext === 'pdf' ? 'This PDF has no selectable text. It may be a scan or pictures, so it would need OCR.' : 'No text was found in this file.' };
    return text.length > LIMIT ? { text: text.slice(0, LIMIT), truncated: true } : { text };
  } catch { return { note: 'This file could not be read as a document.' }; }
}

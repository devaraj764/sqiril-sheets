// Picking the files a tool reads and writes. Every path goes through resolveInside, so a tool can only touch the folders the user allowed.
// A tool never replaces a file unless it was asked to (overwrite: true): by default it saves next to the original as "<name> (edited).<ext>".
import fs from 'node:fs';
import path from 'node:path';
import { allowed, assertWritable, resolveInside } from './folders.js';

export const MAX_BYTES = 200 * 1024 * 1024; // the largest file a tool loads into memory

/** An existing file inside the allowed folders, optionally of the given kind (a regex on the name). */
export function input(p, kind, what = 'file') {
  const f = resolveInside(p);
  const st = fs.statSync(f);
  if (!st.isFile()) throw new Error(`${f} is a folder, not a ${what}.`);
  if (kind && !kind.test(f)) throw new Error(`${path.basename(f)} is not a ${what}.`);
  if (st.size > MAX_BYTES) throw new Error(`${path.basename(f)} is larger than ${MAX_BYTES / 1024 / 1024} MB, which is too big for this tool.`);
  return f;
}

/** An existing folder inside the allowed folders. */
export function folder(p) {
  const f = resolveInside(p);
  if (!fs.statSync(f).isDirectory()) throw new Error(`${f} is a file, not a folder.`);
  return f;
}

/** Where to save: `to` if given, else "<name> (<suffix>).<ext>" next to `from`. Refuses to replace a file unless overwrite is true. */
export function output({ from, to, suffix = 'edited', ext, overwrite = false, kind, what = 'file' }) {
  let target = to;
  if (!target) {
    if (!from) throw new Error('Give the full path to save to.');
    const e = ext ?? path.extname(from);
    target = path.join(path.dirname(from), `${path.basename(from, path.extname(from))} (${suffix})${e}`);
  }
  const f = resolveInside(target, { mustExist: false });
  assertWritable(f);
  if (kind && !kind.test(f)) throw new Error(`${path.basename(f)} does not have the right ending for a ${what}.`);
  if (fs.existsSync(f)) {
    if (overwrite !== true) throw new Error(`${f} already exists. Pick another name, or set overwrite to true to replace it.`);
    if (fs.statSync(f).isDirectory()) throw new Error(`${f} is a folder.`);
  }
  fs.mkdirSync(path.dirname(f), { recursive: true });
  return f;
}

/** The allowed folder that holds this path. */
export const rootOf = (f) => allowed().filter((r) => f === r || f.startsWith(r + path.sep)).sort((a, b) => b.length - a.length)[0];

export const kb = (n) => (n < 1024 ? `${n} B` : n < 1024 * 1024 ? `${(n / 1024).toFixed(1)} KB` : `${(n / 1024 / 1024).toFixed(1)} MB`);

/** "1-3, 5, 8-" → [1,2,3,5,8,9,…] for a document with `count` pages (1-based, in the order given, duplicates kept). */
export function pageList(spec, count) {
  const out = [];
  for (const part of String(spec ?? '').split(',').map((s) => s.trim()).filter(Boolean)) {
    const m = /^(\d+)?\s*(-)?\s*(\d+)?$/.exec(part);
    if (!m || (!m[1] && !m[3])) throw new Error(`"${part}" is not a page or a range like 2-5.`);
    const a = m[1] ? Number(m[1]) : 1, b = m[2] ? (m[3] ? Number(m[3]) : count) : a;
    if (a < 1 || b < 1 || a > count || b > count) throw new Error(`Page ${a > count || a < 1 ? a : b} does not exist: the document has ${count} pages.`);
    for (let i = a; a <= b ? i <= b : i >= b; i += a <= b ? 1 : -1) out.push(i);
  }
  if (!out.length) throw new Error('Give the pages, like "1-3, 5".');
  return out;
}

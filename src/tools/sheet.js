// The Sheets tools. The Copilot uses sheet_read, sheet_apply, sheet_changes, sheet_undo and sheet_keep; the editor screen uses sheets_list, sheet_load,
// sheet_version, sheet_save_edits and the same changes/undo/keep. Every change to a file goes through the SDK's saveFile, so it can be undone or kept.
// A file is changed in place (patched, so what the app does not touch stays byte for byte); the old version is kept in "Sqiril undo".
import fs from 'node:fs';
import path from 'node:path';
import { allowed, changes, input, kb, resolveInside } from '../sdk/index.js';
import { setCells, setLayout } from '../office/office.js';
import { workbook } from '../office/xlsx-view.js';
import * as analyze from '../office/analyze.js';
import { findFixes, KINDS as CLEAN_KINDS } from '../office/clean.js';
import { addChart, TYPES as CHART_TYPES } from '../office/chart.js';
import { formatRange, mergeRange, freezePanes, NUMBER_FORMATS, MAX_CELLS as FORMAT_MAX } from '../office/format.js';
import * as structure from '../office/structure.js';

const XLSX = /\.(xlsx|xlsm)$/i;
const SKIP = new Set(['node_modules', '.git', 'Sqiril undo', 'Deleted by Sqiril']);
const LIST_MAX = 200, WALK_MAX = 20000, DEPTH = 5, LOAD_MAX = 1_900_000, READ_MAX = 18_000, EDITS_MAX = 500, DIFF_CELLS = 200, TURNS_SHOWN = 5;
const prop = { type: 'string', description: 'The full path of the .xlsx or .xlsm file.' };
const ref = (c, r) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return `${s}${r + 1}`; };
const colOf = (s) => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

/** The workbook of an .xlsx/.xlsm file as the viewer reads it, or a plain sentence. */
function open(p) {
  const f = input(p, XLSX, 'Excel (.xlsx or .xlsm) file');
  const wb = workbook(fs.readFileSync(f));
  if (!wb) throw new Error('This file could not be read as an Excel workbook.');
  return { f, wb };
}
/** What a cell holds, as one string: "=B1*2" for a formula, else the value. */
const held = (c) => (c[4] ? `=${c[4]}` : c[5] === undefined || c[5] === null ? '' : String(c[5]));
/** Every filled cell of a workbook: Map "Sheet!A1" -> { sheet, ref, text, held }. */
function cells(wb) {
  const m = new Map();
  for (const s of wb.sheets) for (const [ri, , row] of s.rows) for (const c of row) { const r = ref(c[0], ri); m.set(`${s.name}!${r}`, { sheet: s.name, ref: r, text: c[1], held: held(c) }); }
  return m;
}
/** What changed between two workbooks: [{ sheet, ref, before, after }], in sheet then cell order. */
function diff(before, after) {
  const a = before ? cells(before) : new Map(), b = cells(after), out = [];
  for (const [k, c] of b) { const o = a.get(k); if ((o?.held ?? '') !== c.held) out.push({ sheet: c.sheet, ref: c.ref, before: o?.held ?? '', after: c.held }); }
  for (const [k, o] of a) if (!b.has(k) && o.held !== '') out.push({ sheet: o.sheet, ref: o.ref, before: o.held, after: '' });
  return out;
}

/** Apply edits [{ sheet, ref, value }] to the file and save it as one undoable change. */
function apply(p, edits, source, label) {
  const { f, wb } = open(p);
  if (!Array.isArray(edits) || !edits.length) throw new Error('Give the edits as a list of { sheet, ref, value }.');
  if (edits.length > EDITS_MAX) throw new Error(`At most ${EDITS_MAX} cells in one go.`);
  const byName = new Map(wb.sheets.map((s) => [s.name.toLowerCase(), s.file]));
  const unknown = [...new Set(edits.map((e) => String(e?.sheet ?? '')).filter((n) => !byName.has(n.toLowerCase())))];
  if (unknown.length) throw new Error(`No sheet called ${unknown.map((n) => JSON.stringify(n)).join(', ')}. The sheets are: ${wb.sheets.map((s) => s.name).join(', ')}.`);
  const r = setCells(fs.readFileSync(f), edits.map((e) => ({ file: byName.get(String(e.sheet).toLowerCase()), ref: String(e.ref), value: e.value })));
  if (!r.buf) return `Nothing was changed: could not set ${r.missing.join(', ') || 'those cells'}.`;
  const saved = changes.saveFile(f, r.buf, { source, label });
  return `Changed ${r.done.length} ${r.done.length === 1 ? 'cell' : 'cells'} in ${path.basename(f)}${r.missing.length ? `; could not set ${r.missing.join(', ')}` : ''}. This is change ${saved.turn}: sheet_undo puts the file back as it was.`;
}

/** The xlsx/xlsm files in the allowed folders, newest first. */
function list() {
  const out = []; let seen = 0;
  const walk = (dir, depth) => {
    let entries; try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const e of entries) {
      if (++seen > WALK_MAX) return;
      if (e.name.startsWith('.') || e.name.startsWith('~$') || SKIP.has(e.name)) continue;
      const full = path.join(dir, e.name);
      if (e.isDirectory()) { if (depth < DEPTH) walk(full, depth + 1); } else if (e.isFile() && XLSX.test(e.name)) { try { const st = fs.statSync(full); out.push({ path: full, name: e.name, modified: st.mtimeMs, size: st.size }); } catch { /* gone */ } }
    }
  };
  for (const root of allowed()) walk(root, 0);
  out.sort((x, y) => y.modified - x.modified);
  return { files: out.slice(0, LIST_MAX), more: out.length > LIST_MAX };
}

export default [
  {
    name: 'sheets_list', readOnly: true,
    description: 'List the Excel files (.xlsx, .xlsm) in the folders you allowed, newest first, as JSON: path, name, modified, size. It is what the Sheets screen shows when it opens.',
    inputSchema: { type: 'object', properties: {} },
    run: async () => JSON.stringify(list()),
  },
  {
    name: 'sheet_load', readOnly: true,
    description: 'For the Sheets screen: a whole workbook as JSON (cells with values, formulas, number formats, styles, widths and merged cells). It is large: the Copilot should use sheet_read instead.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const { f, wb } = open(p), st = fs.statSync(f);
      const json = JSON.stringify({ path: f, name: path.basename(f), mtimeMs: st.mtimeMs, size: st.size, styles: wb.styles, sheets: wb.sheets });
      if (json.length > LOAD_MAX) throw new Error(`${path.basename(f)} is too large to open in the editor yet (${kb(st.size)}).`);
      return json;
    },
  },
  {
    name: 'sheet_version', readOnly: true,
    description: 'When a file last changed (and its size), as JSON. The Sheets screen asks every few seconds to notice that the Copilot changed the file.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => { const st = fs.statSync(input(p, XLSX, 'Excel (.xlsx or .xlsm) file')); return JSON.stringify({ mtimeMs: st.mtimeMs, size: st.size }); },
  },
  {
    name: 'sheet_read', readOnly: true,
    description: 'Read cells of an Excel file: each filled cell as "Sheet!A1: what Excel shows" and, for a formula, "= the formula". Give sheet and/or range (like "A1:D20") to read part of it. Formulas are not calculated: the value Excel last saved is shown.',
    inputSchema: { type: 'object', properties: { path: prop, sheet: { type: 'string', description: 'Only this sheet (its name).' }, range: { type: 'string', description: 'Only these cells, like "A1:D20".' } }, required: ['path'] },
    run: async ({ path: p, sheet, range }) => {
      const { wb } = open(p);
      const picked = sheet ? wb.sheets.filter((s) => s.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets;
      if (!picked.length) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((s) => s.name).join(', ')}.`);
      let box = null;
      if (range) {
        const m = /^([A-Z]{1,3})([1-9]\d{0,6})(?::([A-Z]{1,3})([1-9]\d{0,6}))?$/.exec(String(range).trim().toUpperCase());
        if (!m) throw new Error(`${JSON.stringify(range)} is not a range like A1:D20.`);
        const c1 = colOf(m[1]), r1 = Number(m[2]) - 1, c2 = m[3] ? colOf(m[3]) : c1, r2 = m[4] ? Number(m[4]) - 1 : r1;
        box = { c1: Math.min(c1, c2), c2: Math.max(c1, c2), r1: Math.min(r1, r2), r2: Math.max(r1, r2) };
      }
      const lines = [];
      for (const s of picked) for (const [ri, , row] of s.rows) for (const c of row) {
        if (box && (ri < box.r1 || ri > box.r2 || c[0] < box.c1 || c[0] > box.c2)) continue;
        lines.push(`${s.name}!${ref(c[0], ri)}: ${c[1]}${c[4] ? `   = ${c[4]}` : ''}`);
      }
      let out = lines.join('\n') || 'No filled cells there.';
      if (picked.some((s) => s.cut)) out += '\n[cut: a sheet is larger than this tool reads]';
      return out.length > READ_MAX ? `${out.slice(0, READ_MAX)}\n[cut: more than ${READ_MAX} characters. Ask for a smaller range.]` : out;
    },
  },
  {
    name: 'sheet_analyze', readOnly: true,
    description: 'Analyse the data in a sheet of an Excel file without changing it, and get the answer as text. op "profile": for every column, how full it is, then min, quartiles, mean, spread, sum and unusual values (numbers) or the commonest values (text). op "group": a total or other aggregate of one column for each value of another (give by, value, and agg = sum, avg, count, min, max or median). op "top": the biggest (or smallest) rows by one column (give by, and n). op "correlate": how two number columns move together (give by and value). Columns are named by their heading or letter. The first row of the range is the heading row unless header is false. Uses the values Excel saved: a formula Excel never calculated counts as not calculated. To keep a result, write it into the sheet with sheet_apply.',
    inputSchema: {
      type: 'object',
      properties: {
        path: prop, op: { type: 'string', enum: ['profile', 'group', 'top', 'correlate'] }, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' },
        range: { type: 'string', description: 'Only these cells, like "A1:F500". Default: everything filled.' }, header: { type: 'boolean', description: 'Whether the first row is the heading row. Default true.' },
        by: { type: 'string', description: 'group: the column to group by. top: the column to rank by. correlate: the first column.' }, value: { type: 'string', description: 'group: the column to add up. correlate: the second column.' },
        agg: { type: 'string', description: 'group: sum (default), avg, count, min, max or median.' }, n: { type: 'integer', description: 'top: how many rows (default 10). group: how many groups to show (default 25).' }, smallest: { type: 'boolean', description: 'top: the smallest instead of the biggest.' },
      },
      required: ['path', 'op'],
    },
    run: async ({ path: p, op, sheet, range, header, by, value, agg, n, smallest }) => {
      const { wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const t = analyze.table(s, range, header !== false);
      const k = Number.isInteger(n) && n > 0 ? Math.min(n, 200) : undefined;
      const body = op === 'profile' ? analyze.profile(t) : op === 'group' ? analyze.group(t, by, value, agg, k ?? 25) : op === 'top' ? analyze.top(t, by, k ?? 10, smallest === true) : op === 'correlate' ? analyze.correlate(t, by, value) : null;
      if (body === null) throw new Error('op is one of: profile, group, top, correlate.');
      return `${s.name}${range ? `!${range}` : ''}${s.cut ? ' [cut: the sheet is larger than this tool reads]' : ''}\n${body}`;
    },
  },
  {
    name: 'sheet_clean', readOnly: true,
    description: 'Find the usual mess in a sheet\'s data and PROPOSE fixes, without changing the file: stray spaces (trim), numbers stored as text like "1,200" or "$45" (numbers), and the same word spelled several ways like "north" / "North " (spelling). It also lists things it will not change but are worth a look (repeated rows, dates stored as text, gaps in a number column). Show the person what it found, and after they agree, write the fixes with sheet_apply using the edits it gives (the change can be undone). kinds picks which fixes to look for (default all three). The first row of the range is the heading row unless header is false.',
    inputSchema: {
      type: 'object',
      properties: {
        path: prop, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' }, range: { type: 'string', description: 'Only these cells, like "A1:F500". Default: everything filled.' },
        header: { type: 'boolean', description: 'Whether the first row is the heading row. Default true.' }, kinds: { type: 'array', items: { type: 'string', enum: CLEAN_KINDS } },
      },
      required: ['path'],
    },
    run: async ({ path: p, sheet, range, header, kinds }) => {
      const { wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const picked = Array.isArray(kinds) && kinds.length ? kinds.filter((k) => CLEAN_KINDS.includes(k)) : CLEAN_KINDS;
      if (!picked.length) throw new Error(`kinds is any of: ${CLEAN_KINDS.join(', ')}.`);
      const r = findFixes(s, { range, header: header !== false, kinds: picked });
      const head = `${s.name}${range ? `!${range}` : ''}: ${r.rows} rows, ${r.columns} columns.`;
      const notes = r.notes.length ? `\nNot changed, but worth a look:\n${r.notes.map((n) => `- ${n}`).join('\n')}` : '';
      if (!r.fixes.length) return `${head} Nothing to fix.${notes}`;
      const by = new Map(); for (const f of r.fixes) by.set(f.kind, [...(by.get(f.kind) ?? []), f]);
      const label = { trim: 'stray spaces trimmed', numbers: 'text turned into numbers', spelling: 'spellings made the same' };
      const lines = [...by.entries()].map(([k, list]) => `- ${list.length} ${label[k]}, e.g. ${list.slice(0, 3).map((f) => `${f.ref} ${JSON.stringify(f.was)} → ${JSON.stringify(f.value)}`).join(', ')}`);
      const send = r.fixes.slice(0, EDITS_MAX);
      const edits = send.map((f) => ({ sheet: f.sheet, ref: f.ref, value: f.value }));
      return `${head} ${r.fixes.length} fixes proposed:\n${lines.join('\n')}${notes}\n\nNothing has been changed. To apply ${send.length === r.fixes.length ? 'all of them' : `the first ${send.length} (run this again afterwards for the rest)`}, call sheet_apply with these edits:\n${JSON.stringify(edits)}`;
    },
  },
  {
    name: 'sheet_chart', destructive: true,
    description: 'Add a chart to a sheet of an Excel file you may edit: a real Excel chart, so it also opens in Excel, with the data left as it is. type is column, bar, line, pie or scatter. Easiest: give range, like "A1:C6", whose first row holds the series names and first column the labels (header false if there is no heading row): each other column becomes a series. Or give categories (like "A2:A6") and series (a list of { name, values: "B2:B6" }). A scatter chart needs categories for its horizontal axis. at is the cell for the chart\'s top-left corner (default: to the right of the data). The change can be undone.',
    inputSchema: {
      type: 'object',
      properties: {
        path: prop, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' }, type: { type: 'string', enum: CHART_TYPES }, title: { type: 'string' },
        range: { type: 'string', description: 'One block of cells: labels down the first column, series in the other columns.' }, header: { type: 'boolean', description: 'range: whether its first row holds the series names. Default true.' },
        categories: { type: 'string', description: 'The cells holding the labels (or, for scatter, the horizontal values).' },
        series: { type: 'array', items: { type: 'object', properties: { name: { type: 'string' }, values: { type: 'string' } }, required: ['values'] } },
        at: { type: 'string', description: 'The cell for the chart\'s top-left corner, like "F2".' },
      },
      required: ['path', 'type'],
    },
    run: async ({ path: p, sheet, type, title, range, header, categories, series, at }) => {
      const { f, wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      let cats = categories ?? null, list = Array.isArray(series) ? series.map((x) => ({ name: x.name, values: String(x.values) })) : [];
      if (range) {
        const b = analyze.parseRange(range), head = header !== false, r1 = b.r1 + (head ? 1 : 0);
        if (b.c2 <= b.c1 || r1 > b.r2) throw new Error('range needs a label column, at least one more column, and at least one row of data.');
        const cell = (c, r) => ref(c, r), span = (c) => `${cell(c, r1)}:${cell(c, b.r2)}`;
        cats = span(b.c1); list = [];
        for (let c = b.c1 + 1; c <= b.c2; c++) list.push(head ? { nameRef: cell(c, b.r1), values: span(c) } : { name: `Series ${c - b.c1}`, values: span(c) });
        if (type === 'scatter') list = list.slice(0, 12);
      }
      if (!list.length) throw new Error('Give a range, or categories and series.');
      if (!at) { let mc = -1; for (const [, , row] of s.rows) for (const c of row) mc = Math.max(mc, c[0]); at = ref(mc + 2, 0); }
      const r = addChart(fs.readFileSync(f), s, { type, title, categories: cats, series: list, at });
      const saved = changes.saveFile(f, r.buf, { source: 'copilot', label: `${title ? `chart "${title}"` : 'a chart'} on ${s.name}` });
      return `Added ${r.name} (${type}${title ? `, "${title}"` : ''}) to ${s.name} in ${path.basename(f)}, at ${at.toUpperCase()}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_format', destructive: true,
    description: 'Change how cells look, not what they hold: bold, italic, underline, strike, color (text colour), fill (background colour, false to clear), size, font, numberFormat (general, number, integer, currency, percent, percent0, date, datetime, time, text, or a format code like "0.0%"), align (left, center, right, justify), valign (top, center, bottom), wrap, and border (all, outer, inner, none, top, bottom, left, right; with borderStyle thin, medium, thick, dashed, dotted, double and borderColor). Colours are names like red or light blue, or hex like #1F77B4. Give range like "A1:D1" (at most 5000 cells at a time) and only what to change: the rest of a cell\'s look stays. merge: true merges the range into one cell (the top-left value stays), false unmerges it. The change can be undone.',
    inputSchema: {
      type: 'object',
      properties: {
        path: prop, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' }, range: { type: 'string', description: 'The cells, like "A1:D1".' },
        bold: { type: 'boolean' }, italic: { type: 'boolean' }, underline: { type: 'boolean' }, strike: { type: 'boolean' }, wrap: { type: 'boolean' },
        color: { type: 'string' }, fill: { anyOf: [{ type: 'string' }, { type: 'boolean' }] }, size: { type: 'number' }, font: { type: 'string' },
        numberFormat: { type: 'string', description: `One of ${Object.keys(NUMBER_FORMATS).join(', ')}, or a format code.` },
        align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] }, valign: { type: 'string', enum: ['top', 'center', 'bottom'] },
        border: { type: 'string', enum: ['all', 'outer', 'inner', 'none', 'top', 'bottom', 'left', 'right'] }, borderStyle: { type: 'string' }, borderColor: { type: 'string' },
        merge: { type: 'boolean', description: 'true merges the range, false unmerges it.' },
      },
      required: ['path', 'range'],
    },
    run: async ({ path: p, sheet, range, merge, ...look }) => {
      const { f, wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const keys = ['bold', 'italic', 'underline', 'strike', 'wrap', 'color', 'fill', 'size', 'font', 'numberFormat', 'align', 'valign', 'border'];
      const styled = keys.some((k) => look[k] !== undefined);
      if (!styled && merge === undefined) throw new Error('Say what to change: bold, italic, underline, strike, color, fill, size, font, numberFormat, align, valign, wrap, border, or merge.');
      let buf = fs.readFileSync(f), did = [], cells = 0;
      if (styled) { const r = formatRange(buf, s, range, look); buf = r.buf; cells = r.cells; did.push(`formatted ${cells} ${cells === 1 ? 'cell' : 'cells'}`); }
      if (merge !== undefined) { const r = mergeRange(buf, s, range, merge === true); buf = r.buf; did.push(r.changed === false ? 'nothing was merged there' : merge === true ? 'merged' : 'unmerged'); }
      const saved = changes.saveFile(f, buf, { source: 'copilot', label: `formatting ${range} on ${s.name}` });
      return `${s.name}!${range.toUpperCase()}: ${did.join(' and ')}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_freeze', destructive: true,
    description: 'Freeze the top rows and left columns of a sheet so they stay in view when scrolling (rows 1 freezes the heading row; rows 0 and cols 0 unfreezes). The change can be undone.',
    inputSchema: { type: 'object', properties: { path: prop, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' }, rows: { type: 'integer', description: 'How many top rows to freeze.' }, cols: { type: 'integer', description: 'How many left columns to freeze.' } }, required: ['path'] },
    run: async ({ path: p, sheet, rows = 0, cols = 0 }) => {
      const { f, wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const r = freezePanes(fs.readFileSync(f), s, Number(rows), Number(cols));
      const saved = changes.saveFile(f, r.buf, { source: 'copilot', label: `freezing panes on ${s.name}` });
      return `${s.name}: ${rows || cols ? `froze the top ${rows} row${rows === 1 ? '' : 's'} and left ${cols} column${cols === 1 ? '' : 's'}` : 'unfroze the panes'}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_sheets', destructive: true,
    description: 'Add, rename, move or delete a sheet (a tab) of an Excel file you may edit. op "add": name, and optionally index (0 = first position). op "rename": name and to; formulas that name the sheet follow. op "move": name and index. op "delete": name; formulas that pointed at it show #REF! (a workbook needs at least one sheet). The change can be undone.',
    inputSchema: { type: 'object', properties: { path: prop, op: { type: 'string', enum: ['add', 'rename', 'move', 'delete'] }, name: { type: 'string', description: 'The sheet\'s name (for add: the new sheet\'s name).' }, to: { type: 'string', description: 'rename: the new name.' }, index: { type: 'integer', description: 'add or move: the position, from 0.' } }, required: ['path', 'op', 'name'] },
    run: async ({ path: p, op, name, to, index }) => {
      const { f } = open(p); let r, what;
      const buf = fs.readFileSync(f);
      if (op === 'add') { r = structure.addSheet(buf, name, index); what = `added the sheet ${JSON.stringify(r.name)} at position ${r.index}`; }
      else if (op === 'rename') { r = structure.renameSheet(buf, name, to); what = `renamed ${JSON.stringify(name)} to ${JSON.stringify(r.name)} (formulas that used the old name follow)`; }
      else if (op === 'move') { r = structure.moveSheet(buf, name, index); what = r.changed === false ? `${JSON.stringify(name)} was already there` : `moved ${JSON.stringify(name)} to position ${index}`; }
      else if (op === 'delete') { r = structure.deleteSheet(buf, name); what = `deleted the sheet ${JSON.stringify(name)} (formulas that pointed at it now show #REF!)`; }
      else throw new Error('op is one of: add, rename, move, delete.');
      if (r.changed === false) return `Nothing changed: ${what}.`;
      const saved = changes.saveFile(f, r.buf, { source: 'copilot', label: `${op} sheet ${name}` });
      return `In ${path.basename(f)}: ${what}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_structure', destructive: true,
    description: 'Insert or delete whole rows or columns of a sheet, as Excel does: what is below or to the right moves, and every formula, merged cell, column width, chart, conditional format, dropdown and named range that points at the moved cells follows (a formula that pointed at a deleted cell shows #REF!). op is insert_rows, delete_rows, insert_cols or delete_cols. at is the row number (like 5) or the column letter (like "C"); inserting puts the new rows or columns BEFORE it. count defaults to 1. The change can be undone.',
    inputSchema: { type: 'object', properties: { path: prop, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' }, op: { type: 'string', enum: ['insert_rows', 'delete_rows', 'insert_cols', 'delete_cols'] }, at: { type: 'string', description: 'The row number, or the column letter.' }, count: { type: 'integer' } }, required: ['path', 'op', 'at'] },
    run: async ({ path: p, sheet, op, at, count = 1 }) => {
      const { f, wb } = open(p), m = /^(insert|delete)_(rows|cols)$/.exec(op ?? '');
      if (!m) throw new Error('op is one of: insert_rows, delete_rows, insert_cols, delete_cols.');
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const row = m[2] === 'rows', t = String(at).trim().toUpperCase();
      if (row ? !/^[1-9]\d{0,6}$/.test(t) : !/^[A-Z]{1,3}$/.test(t)) throw new Error(row ? 'at is a row number like 5.' : 'at is a column letter like "C".');
      const pos = row ? Number(t) - 1 : colOf(t), n = Number(count);
      if (!Number.isInteger(n) || n < 1) throw new Error('count is a whole number, 1 or more.');
      const buf = structure.changeStructure(fs.readFileSync(f), s.name, { axis: row ? 'row' : 'col', at: pos, count: n, kind: m[1] });
      const what = `${m[1] === 'insert' ? 'inserted' : 'deleted'} ${n} ${row ? (n === 1 ? 'row' : 'rows') : (n === 1 ? 'column' : 'columns')} ${m[1] === 'insert' ? 'before' : 'from'} ${row ? `row ${t}` : `column ${t}`}`;
      const saved = changes.saveFile(f, buf, { source: 'copilot', label: `${what} on ${s.name}` });
      return `${s.name}: ${what}; the formulas, merged cells, widths and charts that pointed at the moved cells follow. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_sort', destructive: true,
    description: 'Sort the rows of a range by one or more columns, moving each row\'s cells together (formulas that point at their own row follow). by is a column heading or letter, or a list of them for a tie-break (each { by, order }, order asc or desc). Numbers come before text, and blanks always last. The first row of the range is the heading row (left in place) unless header is false. The change can be undone.',
    inputSchema: {
      type: 'object',
      properties: { path: prop, sheet: { type: 'string', description: 'The sheet\'s name. Default: the first sheet.' }, range: { type: 'string', description: 'The block to sort, like "A1:D20" (include the heading row).' }, by: { type: 'string', description: 'The column to sort by (its heading or letter).' }, order: { type: 'string', enum: ['asc', 'desc'] }, then: { type: 'array', items: { type: 'object', properties: { by: { type: 'string' }, order: { type: 'string', enum: ['asc', 'desc'] } }, required: ['by'] }, description: 'More columns, used when the first ones tie.' }, header: { type: 'boolean', description: 'Whether the range\'s first row is a heading row. Default true.' } },
      required: ['path', 'range', 'by'],
    },
    run: async ({ path: p, sheet, range, by, order, then, header }) => {
      const { f, wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const t = analyze.table(s, range, header !== false), box = analyze.parseRange(range);
      const keys = [{ by, order }, ...(Array.isArray(then) ? then : [])].map((k) => ({ col: box.c1 + analyze.pick(t, k.by, 'column'), desc: String(k.order ?? 'asc').toLowerCase() === 'desc', name: t.headers[analyze.pick(t, k.by, 'column')] }));
      const r = structure.sortRange(fs.readFileSync(f), s.name, range, keys, header !== false);
      if (!r.changed) return `${s.name}!${range.toUpperCase()} is already in that order. Nothing changed.`;
      const what = `sorted ${range.toUpperCase()} by ${keys.map((k) => `${k.name} ${k.desc ? 'descending' : 'ascending'}`).join(', then ')}`;
      const saved = changes.saveFile(f, r.buf, { source: 'copilot', label: `${what} on ${s.name}` });
      return `${s.name}: ${what}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_copy', destructive: true,
    description: 'Copy or move a block of cells to another place, with their formatting. Copying a formula moves its relative references with it (like fill and paste: =B2*2 copied down one row becomes =B3*2); $absolute references stay. Moving keeps formulas as they are and makes every formula that pointed at the moved cells follow them. to is the top-left cell of the destination, like "F2". Anything already there is replaced. Moving to another sheet is not supported (copy, then clear). The change can be undone.',
    inputSchema: { type: 'object', properties: { path: prop, sheet: { type: 'string', description: 'The sheet the cells are on. Default: the first sheet.' }, range: { type: 'string', description: 'The cells, like "A1:C5".' }, to: { type: 'string', description: 'The destination\'s top-left cell, like "F2".' }, toSheet: { type: 'string', description: 'Copy to this sheet instead (copy only).' }, move: { type: 'boolean', description: 'true moves (cuts) the cells instead of copying.' } }, required: ['path', 'range', 'to'] },
    run: async ({ path: p, sheet, range, to, toSheet, move }) => {
      const { f, wb } = open(p);
      const s = sheet ? wb.sheets.find((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets[0];
      if (!s) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const box = analyze.parseRange(range); if (!box) throw new Error('Give a range like A1:C5.');
      if ((box.c2 - box.c1 + 1) * (box.r2 - box.r1 + 1) > 20000) throw new Error('At most 20000 cells in one go.');
      const buf = structure.copyRange(fs.readFileSync(f), s.name, range, toSheet, to, move === true);
      const what = `${move === true ? 'moved' : 'copied'} ${range.toUpperCase()} to ${toSheet ? `${toSheet}!` : ''}${String(to).toUpperCase()}`;
      const saved = changes.saveFile(f, buf, { source: 'copilot', label: `${what} on ${s.name}` });
      return `${s.name}: ${what}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_find', readOnly: true,
    description: 'Find text in the cells of an Excel file (all sheets, or one sheet or a range) and list where it is, as "Sheet!A1: what is there". Matches part of a cell unless whole is true; case is ignored unless matchCase is true; formulas are searched too when formulas is true. At most 100 matches. To change what it finds, use sheet_replace.',
    inputSchema: { type: 'object', properties: { path: prop, find: { type: 'string' }, sheet: { type: 'string', description: 'Only this sheet.' }, range: { type: 'string', description: 'Only these cells, like "A1:D20" (needs sheet).' }, matchCase: { type: 'boolean' }, whole: { type: 'boolean', description: 'The whole cell must equal the text.' }, formulas: { type: 'boolean', description: 'Also search inside formulas.' } }, required: ['path', 'find'] },
    run: async ({ path: p, find, sheet, range, matchCase, whole, formulas }) => {
      const { f, wb } = open(p), buf = fs.readFileSync(f), picked = sheet ? wb.sheets.filter((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets;
      if (!picked.length) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      const lines = []; let total = 0;
      for (const x of picked) { const r = structure.findReplace(buf, x.name, range, find, undefined, { matchCase: matchCase === true, whole: whole === true, formulas: formulas === true }); total += r.cells.length; for (const c of r.cells) if (lines.length < 100) lines.push(`${x.name}!${c.ref}: ${c.was}`); }
      return total ? `${total} ${total === 1 ? 'match' : 'matches'} for ${JSON.stringify(find)}${total > 100 ? ' (the first 100 are listed)' : ''}:\n${lines.join('\n')}` : `No cell has ${JSON.stringify(find)}.`;
    },
  },
  {
    name: 'sheet_replace', destructive: true,
    description: 'Find text in an Excel file\'s cells and replace it (a sheet, or all sheets; or a range). Part of a cell is replaced unless whole is true; case is ignored unless matchCase is true; formulas are changed too when formulas is true. Check what it will change first with sheet_find. The change can be undone.',
    inputSchema: { type: 'object', properties: { path: prop, find: { type: 'string' }, replace: { type: 'string' }, sheet: { type: 'string', description: 'Only this sheet.' }, range: { type: 'string', description: 'Only these cells (needs sheet).' }, matchCase: { type: 'boolean' }, whole: { type: 'boolean' }, formulas: { type: 'boolean' } }, required: ['path', 'find', 'replace'] },
    run: async ({ path: p, find, replace, sheet, range, matchCase, whole, formulas }) => {
      if (typeof replace !== 'string') throw new Error('Give the text to put there (it can be empty).');
      const { f, wb } = open(p); let buf = fs.readFileSync(f); const picked = sheet ? wb.sheets.filter((x) => x.name.toLowerCase() === String(sheet).toLowerCase()) : wb.sheets;
      if (!picked.length) throw new Error(`No sheet called ${JSON.stringify(sheet)}. The sheets are: ${wb.sheets.map((x) => x.name).join(', ')}.`);
      let total = 0; const shown = [];
      for (const x of picked) { const r = structure.findReplace(buf, x.name, range, find, replace, { matchCase: matchCase === true, whole: whole === true, formulas: formulas === true }); buf = r.buf; total += r.cells.length; for (const c of r.cells) if (shown.length < 3) shown.push(`${x.name}!${c.ref} ${JSON.stringify(c.was)} → ${JSON.stringify(c.now)}`); }
      if (!total) return `No cell has ${JSON.stringify(find)}. Nothing changed.`;
      const saved = changes.saveFile(f, buf, { source: 'copilot', label: `replaced ${JSON.stringify(find)} with ${JSON.stringify(replace)}` });
      return `Replaced in ${total} ${total === 1 ? 'cell' : 'cells'}, e.g. ${shown.join(', ')}. This is change ${saved.turn}: say so if you want it undone.`;
    },
  },
  {
    name: 'sheet_apply', destructive: true,
    description: 'Change cells in an Excel file you may edit. edits is a list of { sheet, ref, value }: sheet is the sheet\'s name, ref like "B2", value what to type (a number becomes a number, a leading = a formula, anything else text; "" clears the cell). The file is changed in place, cells keep their look, and the whole change can be undone with sheet_undo. Say what you changed in label.',
    inputSchema: {
      type: 'object',
      properties: { path: prop, edits: { type: 'array', items: { type: 'object', properties: { sheet: { type: 'string' }, ref: { type: 'string' }, value: { type: 'string' } }, required: ['sheet', 'ref', 'value'] } }, label: { type: 'string', description: 'A few words on what this change does, shown in the list of changes.' } },
      required: ['path', 'edits'],
    },
    run: async ({ path: p, edits, label }) => apply(p, edits, 'copilot', label),
  },
  {
    name: 'sheet_save_edits', destructive: true,
    description: 'For the Sheets screen: save cells the person typed in the editor. The Copilot should use sheet_apply.',
    inputSchema: { type: 'object', properties: { path: prop, edits: { type: 'array', items: { type: 'object', properties: { sheet: { type: 'string' }, ref: { type: 'string' }, value: { type: 'string' } }, required: ['sheet', 'ref', 'value'] } } }, required: ['path', 'edits'] },
    run: async ({ path: p, edits }) => apply(p, edits, 'you', 'your edits'),
  },
  {
    name: 'sheet_save_layout', destructive: true,
    description: 'For the Sheets screen: save column widths and row heights the person set in the editor, in pixels. The file is changed in place and the change can be undone.',
    inputSchema: { type: 'object', properties: { path: prop, edits: { type: 'array', items: { type: 'object', properties: { sheet: { type: 'string' }, col: { type: 'integer', description: 'The column, counted from 0 (A is 0).' }, row: { type: 'integer', description: 'The row, counted from 0 (row 1 is 0).' }, size: { type: 'number', description: 'The new width or height in pixels.' } }, required: ['sheet', 'size'] } } }, required: ['path', 'edits'] },
    run: async ({ path: p, edits }) => {
      const { f, wb } = open(p);
      if (!Array.isArray(edits) || !edits.length) throw new Error('Give the sizes as a list of { sheet, col or row, size }.');
      if (edits.length > EDITS_MAX) throw new Error(`At most ${EDITS_MAX} sizes in one go.`);
      const byName = new Map(wb.sheets.map((s) => [s.name.toLowerCase(), s.file]));
      const unknown = [...new Set(edits.map((e) => String(e?.sheet ?? '')).filter((n) => !byName.has(n.toLowerCase())))];
      if (unknown.length) throw new Error(`No sheet called ${unknown.map((n) => JSON.stringify(n)).join(', ')}. The sheets are: ${wb.sheets.map((s) => s.name).join(', ')}.`);
      const r = setLayout(fs.readFileSync(f), edits.map((e) => ({ file: byName.get(String(e.sheet).toLowerCase()), col: e.col, row: e.row, size: e.size })));
      if (!r.buf) return `Nothing was changed: could not set ${r.missing.join(', ') || 'those sizes'}.`;
      const saved = changes.saveFile(f, r.buf, { source: 'you', label: 'your resizing' });
      return `Saved ${r.done.length} ${r.done.length === 1 ? 'size' : 'sizes'} in ${path.basename(f)}${r.missing.length ? `; could not set ${r.missing.join(', ')}` : ''}.`;
    },
  },
  {
    name: 'sheet_changes', readOnly: true,
    description: 'The Copilot\'s changes to this file that are neither undone nor kept yet, newest first, as JSON: for each, its id, when, what it said it did, and the cells it changed with the value before and after.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const { f, wb } = open(p);
      const out = [];
      for (const t of changes.turns(f)) {
        if (t.source !== 'copilot' || t.kept || !t.files.some((x) => x.path === f)) continue;
        if (out.length >= TURNS_SHOWN) break;
        let before = null, created = false;
        try { const b = changes.beforeOf(f, t.id, f); if (b) before = workbook(b); else created = true; } catch { continue; }
        const cellsChanged = created ? [] : diff(before, wb);
        out.push({ id: t.id, at: t.at, label: t.label, files: t.files.length, created, cells: cellsChanged.slice(0, DIFF_CELLS), moreCells: Math.max(0, cellsChanged.length - DIFF_CELLS) });
      }
      return JSON.stringify({ turns: out });
    },
  },
  {
    name: 'sheet_undo', destructive: true,
    description: 'Undo one of the Copilot\'s changes (an id from sheet_changes): the file goes back as it was before. It refuses if the file was changed after that, unless force is true.',
    inputSchema: { type: 'object', properties: { path: prop, change: { type: 'string', description: 'The id of the change.' }, force: { type: 'boolean' } }, required: ['path', 'change'] },
    run: async ({ path: p, change, force }) => { const f = resolveInside(p); const r = changes.undo(f, String(change), { force: force === true }); return `Undone: ${r.restored.map((x) => path.basename(x)).join(', ')} is back as it was.`; },
  },
  {
    name: 'sheet_keep', destructive: true,
    description: 'Accept one of the Copilot\'s changes (an id from sheet_changes): it stays, and can no longer be undone.',
    inputSchema: { type: 'object', properties: { path: prop, change: { type: 'string', description: 'The id of the change.' } }, required: ['path', 'change'] },
    run: async ({ path: p, change }) => { changes.keep(resolveInside(p), String(change)); return 'Kept.'; },
  },
];

// The Sheets screen: Univer (the spreadsheet) in Sqiril's window, plus the list of the Copilot's changes. It runs in a sandboxed frame and talks to this
// app's tools only, through src/sdk/screen.js. It never writes a file itself: your edits go to sheet_save_edits, the Copilot's to sheet_apply.
import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import sheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US';
import { connect } from '../src/sdk/screen.js';
import { ago, cleanName, dirOf, folders as foldersOf, select, sizeLabel } from './explorer.js';
import { toWorkbook } from './convert.js';
import { chartSvg } from './charts.js';

const $ = (id) => document.getElementById(id);
// Every control carries a steady data-testid (and the page has named regions), so a site map or pack that drives this screen finds the same thing next time.
const slug = (s) => String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60) || 'item';
const el = (tag, { testid, label, ...props } = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); if (testid) e.setAttribute('data-testid', testid); if (label) e.setAttribute('aria-label', label); for (const k of kids) e.append(k); return e; };
const POLL_MS = 2000, SAVE_MS = 1000;

const state = { sqiril: null, file: null, mtime: 0, baseline: new Map(), dirty: new Map(), layout: new Map(), saving: false, unit: null, names: new Map(), turns: [], busy: false };
let univer, saveTimer, suppress = false;

const say = (text, bad = false) => { const s = $('status'); s.textContent = text; s.className = bad ? 'status bad' : 'status'; };
const call = (tool, args) => state.sqiril.call(tool, args);
const callJson = (tool, args) => state.sqiril.callJson(tool, args);
const refOf = (c, r) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return `${s}${r + 1}`; };

// ---- the file list: a small explorer (search, folders, sort) over what the app was given ----------------------------------------------------------
const ICON = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18M15 3v18"/></svg>';
const ex = { files: [], more: false, q: '', dir: '', sort: 'recent' };

function paintList() {
  const box = $('files'), shown = select(ex.files, ex), groups = foldersOf(ex.files);
  $('tools').hidden = !ex.files.length;
  $('count').textContent = ex.files.length ? `${shown.length === ex.files.length ? shown.length : `${shown.length} of ${ex.files.length}`} file${ex.files.length === 1 ? '' : 's'}${ex.more ? ' (the newest)' : ''}` : '';
  // one chip per folder, when there is more than one to choose from
  $('folders').replaceChildren(...(groups.length > 1 ? [{ dir: '', label: 'All', count: ex.files.length }, ...groups] : []).map((g) => {
    const chip = el('button', { type: 'button', className: 'chip', testid: `sheets-folder-${slug(g.dir || 'all')}` }, g.label, el('i', { textContent: String(g.count) }));
    chip.title = g.dir || 'Every folder'; chip.setAttribute('aria-pressed', String(ex.dir === g.dir));
    chip.onclick = () => { ex.dir = g.dir; paintList(); }; return chip;
  }));
  if (!ex.files.length) { box.replaceChildren(el('p', { className: 'muted empty', textContent: 'No Excel files (.xlsx or .xlsm) in the folders you chose for this app. Add a folder on the Apps page.' })); return; }
  if (!shown.length) { box.replaceChildren(el('p', { className: 'muted empty', textContent: ex.q.trim() ? `No spreadsheet matches "${ex.q.trim()}".` : 'No spreadsheet in this folder.' })); return; }
  box.replaceChildren(...shown.map((f) => {
    const b = el('button', { type: 'button', className: 'file', testid: `sheets-file-${slug(f.path)}` }); b.setAttribute('data-path', f.path);
    const ico = el('span', { className: 'ico' }); ico.innerHTML = ICON;
    const where = foldersOf([f])[0].label;
    b.append(ico, el('span', { className: 'txt' }, el('b', { textContent: cleanName(f) }), el('span', { className: 'muted', textContent: `${where} · ${ago(f.modified)} · ${sizeLabel(f.size)}` })));
    b.title = f.path; b.onclick = () => openFile(f.path, cleanName(f)); return b;
  }));
}

async function showList() {
  state.file = null; stopWatching(); if (state.unit) { univer.univerAPI.disposeUnit(state.unit); state.unit = null; }
  $('book').hidden = true; $('side').hidden = true; $('changesBtn').hidden = true; $('picker').hidden = false; $('title').textContent = 'Sheets'; say(''); $('back').hidden = true;
  $('files').replaceChildren(el('p', { className: 'muted empty', textContent: 'Looking for Excel files…' }));
  try {
    const { files, more } = await callJson('sheets_list', {});
    ex.files = files; ex.more = more;
    if (ex.dir && !files.some((f) => dirOf(f.path) === ex.dir)) ex.dir = ''; // the folder it was narrowed to has no file now
    paintList(); $('search').focus();
  } catch (e) { $('files').replaceChildren(el('p', { className: 'bad empty', textContent: String(e.message || e) })); }
}

// ---- the workbook ------------------------------------------------------------------------------------------------------------------------
function heldOf(cell) { return cell[4] ? `=${cell[4]}` : cell[5] === undefined || cell[5] === null ? '' : String(cell[5]); }

/** The charts of every sheet, under the grid. They come from the file, so one the Copilot just added shows up here, and one changes when its cells do. */
function paintCharts(load) {
  const all = load.sheets.flatMap((s) => (s.charts ?? []).map((c) => ({ sheet: s.name, ...c })));
  $('charts').hidden = !all.length;
  $('chartsHead').textContent = `Charts (${all.length})`;
  $('chartList').replaceChildren(...all.map((c) => { const card = el('figure', { className: 'chart', testid: `sheets-chart-${all.indexOf(c) + 1}`, label: c.title || `Chart ${all.indexOf(c) + 1}` }), cap = el('figcaption', { className: 'muted', textContent: load.sheets.length > 1 ? c.sheet : '' }); card.innerHTML = chartSvg(c); card.append(cap); return card; }));
}

async function render(load, highlights, activeName) {
  suppress = true;
  try {
    if (state.unit) univer.univerAPI.disposeUnit(state.unit);
    const { data, names } = toWorkbook(load, highlights, activeName);
    state.names = names; state.unit = data.id;
    univer.univerAPI.createWorkbook(data);
    state.baseline = new Map();
    for (const s of load.sheets) for (const [ri, , row] of s.rows) for (const c of row) state.baseline.set(`${s.name}!${refOf(c[0], ri)}`, heldOf(c));
  } finally { setTimeout(() => { suppress = false; }, 50); }
  paintCharts(load);
  const cut = load.sheets.filter((s) => s.cut).map((s) => s.name);
  $('cut').textContent = cut.length ? `Only the first rows and columns of ${cut.join(', ')} are shown. Your edits are still saved cell by cell.` : '';
  $('cut').hidden = !cut.length;
}

async function loadFile(path, { keepSheet = true } = {}) {
  const load = await callJson('sheet_load', { path });
  const { turns } = await callJson('sheet_changes', { path });
  state.turns = turns; state.mtime = load.mtimeMs; state.file = { path: load.path, name: load.name };
  const highlights = new Set(turns.flatMap((t) => t.cells.map((c) => `${c.sheet}!${c.ref}`)));
  const active = keepSheet ? univer.univerAPI.getActiveWorkbook?.()?.getActiveSheet?.()?.getSheetName?.() : undefined;
  await render(load, highlights, active);
  renderChanges();
}

async function openFile(path, shownName) {
  state.layout.clear();
  $('picker').hidden = true; $('book').hidden = false; say('Opening…'); $('back').hidden = false; state.lastTurns = -1; state.sideOpen = false;
  try { await loadFile(path, { keepSheet: false }); $('title').textContent = shownName || state.file.name; say('Saved'); startWatching(); }
  catch (e) { say(String(e.message || e), true); showList(); }
}

// ---- your edits: captured as Univer applies them, saved a moment after you stop -----------------------------------------------------------
const SIZE_MUTATIONS = { 'sheet.mutation.set-worksheet-col-width': 'col', 'sheet.mutation.set-worksheet-row-height': 'row' };
const SIZE_MAX = 200; // sizes saved from one drag (selecting every column and resizing them would be thousands; the rest keep what they had)
/** You dragged a column or row border (or used the menu): remember the new sizes, read back from the sheet so they are what you see. */
function captureSize(e, kind) {
  const sheet = state.names.get(e.params?.subUnitId);
  const ws = sheet && (univer.univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(e.params.subUnitId) ?? univer.univerAPI.getActiveWorkbook?.()?.getActiveSheet?.());
  if (!ws) return;
  let n = 0;
  for (const r of e.params.ranges || []) {
    const lo = kind === 'col' ? r.startColumn : r.startRow, hi = kind === 'col' ? r.endColumn : r.endRow;
    for (let i = lo; i <= hi && n < SIZE_MAX; i++, n++) state.layout.set(`${sheet}!${kind}${i}`, { sheet, [kind]: i, size: Math.round(kind === 'col' ? ws.getColumnWidth(i) : ws.getRowHeight(i)) });
  }
  say('Editing…'); clearTimeout(saveTimer); saveTimer = setTimeout(save, SAVE_MS);
}

function captureEdit(e) {
  if (!suppress && SIZE_MUTATIONS[e.id] && !e.options?.onlyLocal) return captureSize(e, SIZE_MUTATIONS[e.id]);
  // Not an edit of yours: a formula's calculated result that Univer writes back into the cell (it would replace the formula with its number), or a change of look.
  if (suppress || e.id !== 'sheet.mutation.set-range-values' || !e.params?.cellValue || e.options?.onlyLocal || e.options?.fromFormula) return;
  const sheet = state.names.get(e.params.subUnitId);
  if (!sheet) return;
  for (const [r, row] of Object.entries(e.params.cellValue)) for (const [c, cell] of Object.entries(row || {})) {
    if (!cell || !('v' in cell || 'f' in cell)) continue; // a change of look only (a highlight): nothing to save
    const f = typeof cell.f === 'string' && cell.f.startsWith('=') ? cell.f : null;
    const value = f ?? (cell.v === undefined || cell.v === null ? '' : String(cell.v));
    const key = `${sheet}!${refOf(Number(c), Number(r))}`;
    if ((state.baseline.get(key) ?? '') === value) state.dirty.delete(key); else state.dirty.set(key, { sheet, ref: key.split('!')[1], value });
  }
  say(state.dirty.size ? 'Editing…' : 'Saved'); clearTimeout(saveTimer); if (state.dirty.size) saveTimer = setTimeout(save, SAVE_MS);
}

async function save() {
  if (state.saving || !(state.dirty.size || state.layout.size) || !state.file) return;
  state.saving = true; const sent = [...state.dirty.entries()], sizes = [...state.layout.entries()];
  say('Saving…');
  try {
    for (let i = 0; i < sent.length; i += 500) await call('sheet_save_edits', { path: state.file.path, edits: sent.slice(i, i + 500).map(([, v]) => v) });
    for (const [k, v] of sent) { state.baseline.set(k, v.value); if (state.dirty.get(k)?.value === v.value) state.dirty.delete(k); }
    for (let i = 0; i < sizes.length; i += 500) await call('sheet_save_layout', { path: state.file.path, edits: sizes.slice(i, i + 500).map(([, v]) => v) });
    for (const [k, v] of sizes) if (state.layout.get(k)?.size === v.size) state.layout.delete(k);
    state.mtime = (await callJson('sheet_version', { path: state.file.path })).mtimeMs;
    say(state.dirty.size || state.layout.size ? 'Editing…' : 'Saved');
  } catch (e) { say(`Not saved: ${String(e.message || e)}`, true); }
  finally { state.saving = false; if (state.dirty.size || state.layout.size) { clearTimeout(saveTimer); saveTimer = setTimeout(save, 3000); } }
}

// ---- the Copilot's changes: noticed by looking at the file's time every few seconds -----------------------------------------------------------
let poll;
const stopWatching = () => { clearInterval(poll); poll = null; };
function startWatching() {
  stopWatching();
  poll = setInterval(async () => {
    if (document.hidden || !state.file || state.saving || state.dirty.size || state.layout.size || state.busy) return;
    try {
      const v = await callJson('sheet_version', { path: state.file.path });
      if (v.mtimeMs === state.mtime) return;
      state.busy = true; say('The Copilot changed this file…');
      await loadFile(state.file.path); say('Updated');
    } catch (e) { say(String(e.message || e), true); } finally { state.busy = false; }
  }, POLL_MS);
}

/** The Copilot's changes panel is out of the way until there is something to decide: it opens when changes are waiting and closes when none are, and the button in the bar opens and closes it. */
function syncSide() {
  const n = state.turns.length;
  $('side').hidden = !(state.file && state.sideOpen);
  const b = $('changesBtn'); b.hidden = !state.file; b.textContent = n ? `Copilot changes · ${n}` : 'Copilot changes'; b.setAttribute('aria-expanded', String(!$('side').hidden));
}

function renderChanges() {
  if (state.turns.length !== state.lastTurns) { state.sideOpen = state.turns.length > 0; state.lastTurns = state.turns.length; }
  syncSide();
  const box = $('changes');
  if (!state.turns.length) { box.replaceChildren(el('p', { className: 'muted', textContent: 'No changes from the Copilot waiting for you. When it changes this file they appear here, highlighted in the sheet, and you keep or undo each one.' })); return; }
  box.replaceChildren(...state.turns.map((t) => {
    const card = el('section', { className: 'turn', testid: `sheets-change-${slug(t.id)}`, label: t.label || 'A change by the Copilot' });
    card.append(el('h3', { textContent: t.label || 'A change by the Copilot' }), el('p', { className: 'muted', textContent: `${new Date(t.at).toLocaleTimeString()} · ${t.cells.length + t.moreCells ? `${t.cells.length + t.moreCells} ${t.cells.length + t.moreCells === 1 ? 'cell' : 'cells'}` : 'no cell values (a chart or layout)'}` }));
    const ul = el('ul'); for (const c of t.cells.slice(0, 8)) ul.append(el('li', { textContent: `${c.sheet}!${c.ref}: ${c.before || '(empty)'} → ${c.after || '(empty)'}` }));
    if (t.cells.length > 8 || t.moreCells) ul.append(el('li', { className: 'muted', textContent: `and ${t.cells.length - 8 + t.moreCells} more` }));
    const msg = el('p', { className: 'bad' }); msg.hidden = true;
    const act = async (tool, force) => {
      state.busy = true; msg.hidden = true;
      try { await call(tool, { path: state.file.path, change: t.id, ...(force ? { force: true } : {}) }); await loadFile(state.file.path); say(tool === 'sheet_keep' ? 'Kept' : 'Undone'); }
      catch (e) {
        const text = String(e.message || e); msg.hidden = false;
        if (/changed after/.test(text)) { msg.textContent = 'You changed the file after this, so undoing it would lose those edits.'; const b = el('button', { type: 'button', textContent: 'Undo anyway' }); b.onclick = () => act('sheet_undo', true); msg.append(' ', b); } else msg.textContent = text;
      } finally { state.busy = false; }
    };
    const keep = el('button', { type: 'button', textContent: 'Keep', testid: `sheets-keep-${slug(t.id)}`, label: `Keep: ${t.label || 'this change'}` }), undo = el('button', { type: 'button', className: 'quiet', textContent: 'Undo', testid: `sheets-undo-${slug(t.id)}`, label: `Undo: ${t.label || 'this change'}` });
    keep.onclick = () => act('sheet_keep'); undo.onclick = () => act('sheet_undo');
    card.append(ul, el('div', { className: 'row' }, keep, undo), msg); return card;
  }));
}

// ---- start ---------------------------------------------------------------------------------------------------------------------------------
async function main() {
  try { state.sqiril = await connect(); } catch (e) { document.body.textContent = String(e.message || e); return; }
  document.documentElement.classList.toggle('dark', state.sqiril.dark);
  univer = createUniver({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: mergeLocales(sheetsCoreEnUS) }, darkMode: state.sqiril.dark, presets: [UniverSheetsCorePreset({ container: 'sheet', header: true, toolbar: true, footer: true })] });
  univer.univerAPI.addEvent(univer.univerAPI.Event.CommandExecuted, captureEdit);
  $('back').onclick = async () => { clearTimeout(saveTimer); await save(); showList(); };
  $('changesBtn').onclick = () => { state.sideOpen = !state.sideOpen; syncSide(); };
  $('search').oninput = (e) => { ex.q = e.target.value; paintList(); };
  $('search').onkeydown = (e) => { if (e.key === 'Enter') { const first = select(ex.files, ex)[0]; if (first) openFile(first.path, cleanName(first)); } else if (e.key === 'Escape' && ex.q) { ex.q = ''; e.target.value = ''; paintList(); } };
  $('sort').onchange = (e) => { ex.sort = e.target.value; paintList(); };
  window.addEventListener('beforeunload', () => { if (state.dirty.size || state.layout.size) save(); });
  if (new URLSearchParams(location.search).has('test')) window.__sheets = { state, univer, save, loadFile, openFile };
  // Opened from Sqiril's Files page with a file: open that one straight away (its list is still there behind Files); otherwise show the list.
  if (state.sqiril.file) { await openFile(state.sqiril.file.path, state.sqiril.file.name); return; }
  showList();
}
main();

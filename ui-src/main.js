// The Sheets screen: Univer (the spreadsheet) in Sqiril's window, plus the list of the Copilot's changes. It runs in a sandboxed frame and talks to this
// app's tools only, through src/sdk/screen.js. It never writes a file itself: your edits go to sheet_save_edits, the Copilot's to sheet_apply.
import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import sheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US';
import { connect } from '../src/sdk/screen.js';
import { dirOf } from './explorer.js';
import { toWorkbook } from './convert.js';

import { createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { App } from './app.jsx';
import { actions, get, set, setEx } from './store.js';

const POLL_MS = 2000, SAVE_MS = 1000;

const state = { sqiril: null, file: null, mtime: 0, baseline: new Map(), dirty: new Map(), layout: new Map(), saving: false, unit: null, names: new Map(), turns: [], busy: false };
let univer, saveTimer, suppress = false;

const say = (text, bad = false) => set({ status: { text, bad } });
const call = (tool, args) => state.sqiril.call(tool, args);
const callJson = (tool, args) => state.sqiril.callJson(tool, args);
const refOf = (c, r) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return `${s}${r + 1}`; };
/** Wait for React to draw what was just set (a frame, or a moment if the frame never comes because the window is in the background). */
const drawn = () => new Promise((r) => { let done = false; const f = () => { if (!done) { done = true; r(); } }; requestAnimationFrame(f); setTimeout(f, 60); });

/** Univer is made the first time a file opens, once its box is on screen (a box that is hidden has no size to draw into). */
function ensureUniver() {
  if (univer) return;
  univer = createUniver({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: mergeLocales(sheetsCoreEnUS) }, darkMode: state.sqiril.dark, presets: [UniverSheetsCorePreset({ container: 'sheet', header: true, toolbar: true, footer: true })] });
  univer.univerAPI.addEvent(univer.univerAPI.Event.CommandExecuted, captureEdit);
}

// ---- the file list: what the app was given; the screen searches, filters and sorts it -----------------------------------------------------------
async function showList() {
  state.file = null; stopWatching(); if (state.unit && univer) { univer.univerAPI.disposeUnit(state.unit); state.unit = null; }
  state.sqiril.setFile?.(null);
  set({ view: 'picker', title: 'Sheets', status: { text: '', bad: false }, cut: '', turns: [], sideOpen: false, charts: [], tab: 'grid' });
  setEx({ loading: true, error: '' });
  try {
    const { files, more } = await callJson('sheets_list', {});
    const dir = get().ex.dir && !files.some((f) => dirOf(f.path) === get().ex.dir) ? '' : get().ex.dir; // the folder it was narrowed to has no file now
    setEx({ files, more, dir, loading: false });
  } catch (e) { setEx({ loading: false, error: String(e.message || e) }); }
}

// ---- the workbook ------------------------------------------------------------------------------------------------------------------------
function heldOf(cell) { return cell[4] ? `=${cell[4]}` : cell[5] === undefined || cell[5] === null ? '' : String(cell[5]); }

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
  // the charts of every sheet are tabs beside the grid. They come from the file, so one the Copilot just added shows up, and one changes when its cells do.
  const charts = load.sheets.flatMap((s) => (s.charts ?? []).map((c) => ({ sheet: s.name, ...c })));
  const tab = get().tab.startsWith('chart-') && Number(get().tab.slice(6)) >= charts.length ? 'grid' : get().tab;
  const cut = load.sheets.filter((s) => s.cut).map((s) => s.name);
  set({ charts, multi: load.sheets.length > 1, tab, cut: cut.length ? `Only the first rows and columns of ${cut.join(', ')} are shown. Your edits are still saved cell by cell.` : '' });
}

async function loadFile(path, { keepSheet = true } = {}) {
  const load = await callJson('sheet_load', { path });
  const { turns } = await callJson('sheet_changes', { path });
  state.turns = turns; state.mtime = load.mtimeMs; state.file = { path: load.path, name: load.name };
  const highlights = new Set(turns.flatMap((t) => t.cells.map((c) => `${c.sheet}!${c.ref}`)));
  const active = keepSheet ? univer.univerAPI.getActiveWorkbook?.()?.getActiveSheet?.()?.getSheetName?.() : undefined;
  await render(load, highlights, active);
  paintChanges();
}

async function openFile(path, shownName) {
  state.layout.clear();
  set({ view: 'book', status: { text: 'Opening…', bad: false }, sideOpen: false, tab: 'grid', title: shownName || 'Sheets', turns: [], charts: [], cut: '' });
  await drawn(); ensureUniver();
  try { await loadFile(path, { keepSheet: false }); set({ title: shownName || state.file.name }); say('Saved'); startWatching(); }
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

/** The Copilot's changes: the bar's button shows how many are waiting and opens their panel when you ask. The panel never opens by itself; it closes by itself only when none are left. */
function paintChanges() {
  set({ turns: state.turns, ...(state.turns.length ? {} : { sideOpen: false }) });
}

/** Keep or undo one of the Copilot's changes, then show the file as it is now. Throws what went wrong, for the card to say. */
async function decide(t, tool, force) {
  state.busy = true;
  try { await call(tool, { path: state.file.path, change: t.id, ...(force ? { force: true } : {}) }); await loadFile(state.file.path); say(tool === 'sheet_keep' ? 'Kept' : 'Undone'); }
  finally { state.busy = false; }
}

// ---- start ---------------------------------------------------------------------------------------------------------------------------------
async function main() {
  createRoot(document.getElementById('root')).render(createElement(App));
  try { state.sqiril = await connect(); } catch (e) { document.body.textContent = String(e.message || e); return; }
  document.documentElement.classList.toggle('dark', state.sqiril.dark);
  Object.assign(actions, {
    open: (path, name) => { state.sqiril.setFile?.(path); return openFile(path, name); }, decide,
    back: async () => { clearTimeout(saveTimer); await save(); showList(); },
    toggleSide: () => set({ sideOpen: !get().sideOpen }),
    setTab: (tab) => set({ tab }),
  });
  window.addEventListener('beforeunload', () => { if (state.dirty.size || state.layout.size) save(); });
  if (new URLSearchParams(location.search).has('test')) window.__sheets = { state, get univer() { return univer; }, save, loadFile, openFile };
  // Opened from Sqiril's Files page with a file: open that one straight away (its list is still there behind Files); otherwise show the list.
  if (state.sqiril.file) { await openFile(state.sqiril.file.path, state.sqiril.file.name); return; }
  showList();
}
main();

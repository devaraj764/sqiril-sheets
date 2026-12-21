// Safe saving with undo. An app saves a file through `saveFile`: the file is replaced in one step (written beside it, then renamed, so a crash never leaves
// half a file), and what it was before is kept, so a whole run of the Copilot's changes can be undone or kept. Nothing here talks to the screen: an app's
// tools call these, and show the list to the person (the screen's Keep and Undo buttons call the app's own tools that call `undo` and `keep`).
//
// Turns. The app cannot see the Copilot's chat turns, so changes are grouped by time: saves of the same kind (`source`, "copilot" by default; the person's
// own edits from the screen use "you") that follow each other within `gapMs` (30 seconds) are one turn. Undoing a turn puts back every file it changed.
//
// Where. In a folder called "Sqiril undo" at the top of the allowed folder that holds the file (like File tools' "Deleted by Sqiril"): the before-copies, and
// turns.json, the list. It keeps the last 20 turns per folder and at most 500 MB; older ones are dropped, oldest first, and a dropped turn cannot be undone.
//
// Safety. Undo puts a file back only if it is still exactly as that turn left it; if the person changed it after, it says so and does nothing, unless asked
// to force. A file the turn created is removed by undo (nothing was there before). Every path goes through resolveInside, so only the allowed folders.
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { assertWritable, resolveInside } from './folders.js';
import { rootOf } from './paths.js';

export const UNDO_DIR = 'Sqiril undo';
const sha = (buf) => crypto.createHash('sha256').update(buf).digest('hex');
const writeAtomic = (file, data) => {
  assertWritable(file);
  const tmp = path.join(path.dirname(file), `.${path.basename(file)}.${crypto.randomBytes(4).toString('hex')}.tmp`);
  try { fs.writeFileSync(tmp, data); fs.renameSync(tmp, file); } catch (e) { fs.rmSync(tmp, { force: true }); throw e; }
};

export function createChanges({ now = Date.now, gapMs = 30_000, keepTurns = 20, maxBytes = 500 * 1024 * 1024 } = {}) {
  const dirOf = (file) => { const root = rootOf(file); if (!root) throw new Error(`${file} is outside the folders you allowed for this app.`); return path.join(root, UNDO_DIR); };
  const listFile = (dir) => path.join(dir, 'turns.json');
  const read = (dir) => { try { const t = JSON.parse(fs.readFileSync(listFile(dir), 'utf8')); return Array.isArray(t) ? t : []; } catch { return []; } };
  const write = (dir, turns) => { fs.mkdirSync(dir, { recursive: true }); writeAtomic(listFile(dir), JSON.stringify(turns, null, 1)); };
  const drop = (dir, turn) => { for (const f of turn.files) if (f.before) fs.rmSync(path.join(dir, f.before), { force: true }); };
  const trim = (dir, turns) => { // oldest first out: beyond the count, or beyond the size
    const size = (t) => t.files.reduce((n, f) => n + (f.size || 0), 0);
    while (turns.length > keepTurns || (turns.length > 1 && turns.reduce((n, t) => n + size(t), 0) > maxBytes)) drop(dir, turns.shift());
    return turns;
  };

  /** Replace (or create) a file in one step, keeping what it was. `source`: "copilot" (default) or "you". Returns { file, turn, created }. */
  function saveFile(target, data, { source = 'copilot', label = '' } = {}) {
    const file = resolveInside(target, { mustExist: false });
    if (path.relative(rootOf(file) ?? '', file).split(path.sep)[0] === UNDO_DIR) throw new Error(`${UNDO_DIR} is where Sqiril keeps the old versions; save somewhere else.`);
    const buf = Buffer.isBuffer(data) ? data : Buffer.from(data);
    const dir = dirOf(file), turns = read(dir), t = now();
    let turn = turns.at(-1);
    if (!turn || turn.kept || turn.source !== source || t - turn.last > gapMs) {
      turn = { id: `${t.toString(36)}-${crypto.randomBytes(3).toString('hex')}`, at: t, last: t, source, label: String(label || '').slice(0, 120), kept: false, files: [] };
      turns.push(turn);
    }
    turn.last = t; if (label && !turn.label) turn.label = String(label).slice(0, 120);
    let entry = turn.files.find((f) => f.path === file);
    const exists = fs.existsSync(file);
    if (!entry) { // the first save of this file in this turn: keep what it was
      entry = { path: file, before: null, size: 0, after: '' };
      if (exists) {
        const old = fs.readFileSync(file);
        entry.before = `${turn.id}-${turn.files.length}.bak`; entry.size = old.length;
        fs.mkdirSync(dir, { recursive: true }); writeAtomic(path.join(dir, entry.before), old);
      }
      turn.files.push(entry);
    }
    fs.mkdirSync(path.dirname(file), { recursive: true });
    const mode = exists ? fs.statSync(file).mode & 0o777 : null;
    writeAtomic(file, buf);
    if (mode !== null) fs.chmodSync(file, mode); // the same permissions as before
    entry.after = sha(buf);
    write(dir, trim(dir, turns));
    return { file, turn: turn.id, created: !exists };
  }

  /** The turns in a folder (the allowed folder holding `anyPathInside`), newest first, without the internal names. */
  function turnsFor(anyPathInside) {
    const dir = dirOf(resolveInside(anyPathInside, { mustExist: false }));
    return read(dir).slice().reverse().map((t) => ({ id: t.id, at: t.at, source: t.source, label: t.label, kept: t.kept, files: t.files.map((f) => ({ path: f.path, created: f.before === null })) }));
  }

  /** Put back what a turn changed. Refuses (changing nothing) for a file that is no longer as the turn left it, unless `force`. */
  function undo(anyPathInside, turnId, { force = false } = {}) {
    const dir = dirOf(resolveInside(anyPathInside, { mustExist: false })), turns = read(dir);
    const i = turns.findIndex((t) => t.id === turnId);
    if (i < 0) throw new Error('That change is not in the list any more, so it cannot be undone.');
    const turn = turns[i];
    if (turn.kept) throw new Error('That change was kept, so it cannot be undone.');
    const nowSha = (p) => { try { return sha(fs.readFileSync(p)); } catch { return null; } };
    const moved = turn.files.filter((f) => nowSha(f.path) !== f.after); // not there, or not the bytes the turn left
    if (moved.length && !force) throw new Error(`${moved.map((f) => path.basename(f.path)).join(', ')} changed after that change, so undoing it would lose the newer edits. Undo with force to put the old version back anyway.`);
    for (const f of turn.files) {
      if (f.before === null) fs.rmSync(f.path, { force: true });
      else writeAtomic(f.path, fs.readFileSync(path.join(dir, f.before)));
    }
    drop(dir, turn); turns.splice(i, 1); write(dir, turns);
    return { restored: turn.files.map((f) => f.path) };
  }

  /** Accept a turn: it stays as it is and its before-copies are deleted (it can no longer be undone). */
  function keep(anyPathInside, turnId) {
    const dir = dirOf(resolveInside(anyPathInside, { mustExist: false })), turns = read(dir);
    const turn = turns.find((t) => t.id === turnId);
    if (!turn) throw new Error('That change is not in the list any more.');
    drop(dir, turn); turn.kept = true; turn.files = turn.files.map((f) => ({ ...f, before: f.before === null ? null : '', size: 0 }));
    write(dir, turns);
    return { kept: turn.files.map((f) => f.path) };
  }

  /** The bytes `filePath` had before turn `turnId` changed it, or null if that turn created it. For showing what a turn changed. */
  function beforeOf(anyPathInside, turnId, filePath) {
    const dir = dirOf(resolveInside(anyPathInside, { mustExist: false }));
    const turn = read(dir).find((t) => t.id === turnId);
    if (!turn) throw new Error('That change is not in the list any more.');
    const file = resolveInside(filePath, { mustExist: false }), entry = turn.files.find((f) => f.path === file);
    if (!entry) throw new Error('That change did not touch this file.');
    if (entry.before === null) return null;
    if (!entry.before) throw new Error('That change was kept, so the old version is gone.');
    return fs.readFileSync(path.join(dir, entry.before));
  }

  return { saveFile, turns: turnsFor, undo, keep, beforeOf };
}

export const changes = createChanges();

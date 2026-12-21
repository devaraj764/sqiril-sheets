// The folders an app may touch. Sqiril puts the folders the user allowed when installing in SQIRIL_APP_FOLDERS (separated like PATH is);
// an app that uses this helper can only open files inside them. Symlinks are resolved first, so a link inside an allowed folder cannot
// lead out of it. Sqiril also starts every app inside Node's permission model with only these folders allowed; this check gives a plain
// sentence instead of Node's error, and catches a link that leads out, which Node itself would follow.
// A folder can be given read-only: Sqiril lists those in SQIRIL_APP_READONLY and Node refuses a write there; a write is checked here first so the
// person reads "this folder is read-only" and not an access error.
import fs from 'node:fs';
import path from 'node:path';

const real = (p) => { try { return fs.realpathSync(p); } catch { return path.resolve(p); } };
export const allowed = () => String(process.env.SQIRIL_APP_FOLDERS || '').split(path.delimiter).map((s) => s.trim()).filter(Boolean).map(real);

export const readOnlyFolders = () => String(process.env.SQIRIL_APP_READONLY || '').split(path.delimiter).map((s) => s.trim()).filter(Boolean).map(real);

const within = (root, file) => { const r = path.relative(root, file); return r === '' || (!r.startsWith('..') && !path.isAbsolute(r)); };

/** Throws a plain sentence when `file` is inside a folder this app may only read. Call it before making or changing a file. */
export function assertWritable(file) {
  const full = path.resolve(String(file ?? ''));
  let target; try { target = path.join(fs.realpathSync(path.dirname(full)), path.basename(full)); } catch { target = full; }
  const ro = readOnlyFolders().find((r) => within(r, target));
  if (ro) throw new Error(`${ro} is a folder this app may only read. Choose "Read and change" for it on the app's page in Sqiril, or save somewhere else.`);
}

/** The full path for a file the user named, or throws a plain sentence when it is outside every allowed folder. `mustExist: false` is for a file about to be made. */
export function resolveInside(raw, { mustExist = true } = {}) {
  const p = String(raw ?? '').trim();
  if (!p || /\0/.test(p)) throw new Error('Give the full path of the file.');
  const roots = allowed();
  if (!roots.length) throw new Error('No folder was allowed for this app. Open Apps in Sqiril, press Change next to the app, and choose a folder.');
  const full = path.resolve(p);
  const outside = () => new Error(`${full} is outside the folders you allowed for this app (${roots.join(', ')}).`);
  let target;
  try { target = mustExist ? fs.realpathSync(full) : path.join(fs.realpathSync(path.dirname(full)), path.basename(full)); }
  catch (e) {
    if (e?.code === 'ERR_ACCESS_DENIED') throw outside(); // Sqiril's sandbox refused to look there: outside the folders, or a link that leads out
    if (mustExist) throw new Error(`There is no file at ${full}.`);
    target = full;
  }
  if (!roots.some((r) => within(r, target))) throw outside();
  return target;
}

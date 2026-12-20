// The file explorer's own logic, apart from the page so it can be tested: what to call a file and its folder, how long ago it changed, and what to show for a
// search, a folder and a sort. No page, no Node: it runs in the screen and in the tests.

const SEP = /[\\/]/;
// Sqiril's own folders (My files, made files) keep a file as <8 hex>-<name> or <uuid>-<name>; the person knows it by <name>.
const STORED = /^(?:[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}|[0-9a-f]{8})-(?=.)/i;
const OWN = new Set(['my-files', 'made-files']);

/** The folder a path is in. */
export function dirOf(p) { const i = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\')); return i <= 0 ? p : p.slice(0, i); }

const lastOf = (dir) => dir.split(SEP).filter(Boolean).at(-1) || dir;

/** The name a person knows a file by: without the id Sqiril put in front of it in its own folders. */
export function cleanName(file) {
  return OWN.has(lastOf(dirOf(file.path))) ? file.name.replace(STORED, '') : file.name;
}

/** A folder's name for a chip or a line: Sqiril's own two by what they hold, the rest by their last name. */
export function folderName(dir) {
  const last = lastOf(dir);
  return last === 'my-files' ? 'My files' : last === 'made-files' ? 'Made by the Copilot' : last;
}

/** The folders the files are in, biggest first, each { dir, label, count }; two folders with the same name are told apart by the one above them. */
export function folders(files) {
  const by = new Map();
  for (const f of files) { const d = dirOf(f.path); by.set(d, (by.get(d) || 0) + 1); }
  const out = [...by].map(([dir, count]) => ({ dir, label: folderName(dir), count }));
  const same = new Map(); for (const o of out) same.set(o.label, (same.get(o.label) || 0) + 1);
  for (const o of out) if (same.get(o.label) > 1 && !OWN.has(lastOf(o.dir))) o.label = `${lastOf(dirOf(o.dir))}/${o.label}`;
  return out.sort((a, b) => b.count - a.count || a.label.localeCompare(b.label));
}

/** "just now", "5 minutes ago", "3 hours ago", "yesterday", "4 days ago", then the date. */
export function ago(ms, now = Date.now()) {
  const s = Math.round((now - ms) / 1000);
  if (s < 0 || s >= 7 * 86400) return new Date(ms).toLocaleDateString();
  if (s < 60) return 'just now';
  if (s < 3600) { const m = Math.floor(s / 60); return `${m} minute${m === 1 ? '' : 's'} ago`; }
  if (s < 86400) { const h = Math.floor(s / 3600); return `${h} hour${h === 1 ? '' : 's'} ago`; }
  const d = Math.floor(s / 86400); return d === 1 ? 'yesterday' : `${d} days ago`;
}

/** 840 B, 12 KB, 3.4 MB. */
export function sizeLabel(n) { return n < 1024 ? `${n} B` : n < 1024 * 1024 ? `${Math.round(n / 1024)} KB` : `${(n / 1024 / 1024).toFixed(1)} MB`; }

/** The files to show: those in `dir` (when given) that match every word of `q` in their name or folder, in the order `sort` says (recent, name or size). */
export function select(files, { q = '', dir = '', sort = 'recent' } = {}) {
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  const out = files.filter((f) => (!dir || dirOf(f.path) === dir) && words.every((w) => `${cleanName(f)} ${f.name} ${folderName(dirOf(f.path))}`.toLowerCase().includes(w)));
  const by = { recent: (a, b) => b.modified - a.modified, name: (a, b) => cleanName(a).localeCompare(cleanName(b), undefined, { sensitivity: 'base', numeric: true }), size: (a, b) => b.size - a.size };
  return out.sort(by[sort] || by.recent);
}

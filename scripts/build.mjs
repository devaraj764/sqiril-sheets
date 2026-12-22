// Builds the app into what Sqiril installs:
//   dist/                     the app folder: app.json, icon.svg, server.mjs (+ lib-*.mjs) and ui/ (the editor's web files)
//   release/sheets-<v>.zip    that folder zipped, for the apps list
//   release/index-entry.json  the zip's entry for an apps list (apps-index.json), with its SHA-256 and size
// Usage: node scripts/build.mjs [--url <address of the zip>]
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { zipSync } from 'fflate';
import { rolldown } from 'rolldown';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const DIST = path.join(ROOT, 'dist'), REL = path.join(ROOT, 'release'), UI = path.join(DIST, 'ui');
const app = JSON.parse(fs.readFileSync(path.join(ROOT, 'app.json'), 'utf8'));
const arg = (k) => { const i = process.argv.indexOf(k); return i > 0 ? process.argv[i + 1] : undefined; };

// app.json must list exactly the tools the program offers, with the right "changes" flag: the install screen shows this list.
const offered = (await import(path.join(ROOT, 'src', 'tools', 'sheet.js'))).default;
const listed = new Map(app.tools.map((t) => [t.name, t]));
for (const t of offered) {
  if (!listed.has(t.name)) throw new Error(`app.json does not list the tool ${t.name}.`);
  if (listed.get(t.name).changes !== !t.readOnly) throw new Error(`app.json says ${t.name} ${listed.get(t.name).changes ? 'changes' : 'does not change'} files; the code says otherwise.`);
}
for (const n of listed.keys()) if (!offered.some((t) => t.name === n)) throw new Error(`app.json lists ${n}, which the program does not offer.`);

fs.rmSync(DIST, { recursive: true, force: true }); fs.rmSync(REL, { recursive: true, force: true });
fs.mkdirSync(UI, { recursive: true }); fs.mkdirSync(REL, { recursive: true });

// the program: one bundle, so it runs on the Node that comes with Sqiril with nothing else installed
const server = await rolldown({ input: path.join(ROOT, 'src', 'server.js'), platform: 'node', logLevel: 'warn' });
await server.write({ dir: DIST, entryFileNames: 'server.mjs', chunkFileNames: 'lib-[hash].mjs', format: 'esm', minify: true });
await server.close();

// the screen: one script for a sandboxed frame (no modules, no network), its stylesheets and its page
const screen = await rolldown({ input: path.join(ROOT, 'ui-src', 'main.js'), platform: 'browser', logLevel: 'silent', resolve: { alias: { '@': path.join(ROOT, 'ui-src') } }, transform: { define: { 'process.env.NODE_ENV': '"production"' } } });
await screen.write({ dir: UI, entryFileNames: 'main.js', format: 'iife', minify: true, codeSplitting: false });
await screen.close();
fs.copyFileSync(path.join(ROOT, 'node_modules/@univerjs/preset-sheets-core/lib/index.css'), path.join(UI, 'univer.css'));
fs.copyFileSync(path.join(ROOT, 'ui-src', 'index.html'), path.join(UI, 'index.html'));
// the screen's look: Tailwind builds ui-src/styles.css (the shadcn theme) into one stylesheet; the Geist font it names is copied beside it
fs.copyFileSync(path.join(ROOT, 'node_modules/@fontsource-variable/geist/files/geist-latin-wght-normal.woff2'), path.join(UI, 'geist-latin-wght-normal.woff2'));
const tw = spawnSync(process.execPath, [path.join(ROOT, 'node_modules/@tailwindcss/cli/dist/index.mjs'), '-i', path.join(ROOT, 'ui-src', 'styles.css'), '-o', path.join(UI, 'screen.css'), '--minify'], { cwd: ROOT, encoding: 'utf8' });
if (tw.status !== 0) throw new Error(`Tailwind failed: ${tw.stderr || tw.stdout}`);

fs.writeFileSync(path.join(DIST, 'app.json'), JSON.stringify({ ...app, run: { command: 'node', args: ['server.mjs'] } }, null, 2) + '\n');
fs.copyFileSync(path.join(ROOT, app.icon), path.join(DIST, app.icon));

const files = {};
const walk = (dir, rel = '') => { for (const e of fs.readdirSync(dir, { withFileTypes: true })) { const r = rel ? `${rel}/${e.name}` : e.name; if (e.isDirectory()) walk(path.join(dir, e.name), r); else files[r] = new Uint8Array(fs.readFileSync(path.join(dir, e.name))); } };
walk(DIST);
const zipName = `${app.id}-${app.version}.zip`, buf = Buffer.from(zipSync(files, { level: 9 }));
fs.writeFileSync(path.join(REL, zipName), buf);
const sha256 = crypto.createHash('sha256').update(buf).digest('hex');
const url = arg('--url') || `https://github.com/devaraj764/sqiril-sheets/releases/download/v${app.version}/${zipName}`;
const entry = { id: app.id, name: app.name, version: app.version, description: app.description, author: app.author, license: app.license, homepage: app.homepage, minSqirilVersion: app.minSqirilVersion, ...(app.screen?.opens?.length ? { opens: app.screen.opens } : {}), icon: `data:image/svg+xml;base64,${fs.readFileSync(path.join(ROOT, app.icon)).toString('base64')}`, url, sha256, size: buf.length };
fs.writeFileSync(path.join(REL, 'index-entry.json'), JSON.stringify(entry, null, 2) + '\n');
const unpacked = Object.values(files).reduce((a, b) => a + b.length, 0);
console.log(`${app.id} ${app.version}: ${offered.length} tools, ${Object.keys(files).length} files, ${(unpacked / 1048576).toFixed(1)} MB unpacked, zip ${(buf.length / 1048576).toFixed(2)} MB, sha256 ${sha256.slice(0, 12)}…`);

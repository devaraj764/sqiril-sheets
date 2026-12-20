import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sheets-')));
const outside = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sheets-out-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { makeXlsx } = await import('../src/office/office.js');
const tools = Object.fromEntries((await import('../src/tools/sheet.js')).default.map((t) => [t.name, t]));
const app = JSON.parse(fs.readFileSync(new URL('../app.json', import.meta.url), 'utf8'));
after(() => { fs.rmSync(root, { recursive: true, force: true }); fs.rmSync(outside, { recursive: true, force: true }); });

const run = (name, args) => tools[name].run(args);
const json = async (name, args) => JSON.parse(await run(name, args));
const file = (n) => path.join(root, n);
const fresh = (n, csv = '--- Sheet: Budget ---\nItem,Cost\nRent,1000\nFood,300\n--- Sheet: Notes ---\nhello,world\n') => { fs.writeFileSync(file(n), makeXlsx(csv)); return file(n); };

test('app.json lists exactly the tools the program offers, with the right changes flag, and names a screen', () => {
  const offered = new Map(Object.values(tools).map((t) => [t.name, t]));
  assert.deepEqual([...offered.keys()].sort(), app.tools.map((t) => t.name).sort());
  for (const t of app.tools) assert.equal(t.changes, !offered.get(t.name).readOnly, t.name);
  assert.deepEqual(app.screen, { dir: 'ui', entry: 'index.html', opens: ['.xlsx', '.xlsm'] }); assert.equal(app.folders, true);
});

test("sheets_list finds Excel files in the allowed folders, newest first, and skips hidden, temporary and Sqiril's own folders", async () => {
  const a = fresh('old.xlsx'), b = fresh('new.xlsm'); fs.mkdirSync(file('sub')); fs.writeFileSync(file('sub/deep.xlsx'), fs.readFileSync(a));
  const t = Date.now() / 1000; fs.utimesSync(a, t - 1000, t - 1000); fs.utimesSync(file('sub/deep.xlsx'), t - 500, t - 500); fs.utimesSync(b, t, t);
  for (const bad of ['.hidden.xlsx', '~$lock.xlsx', 'Sqiril undo/x.xlsx', 'Deleted by Sqiril/y.xlsx', 'node_modules/z.xlsx']) { fs.mkdirSync(path.dirname(file(bad)), { recursive: true }); fs.writeFileSync(file(bad), 'x'); }
  fs.writeFileSync(file('notes.txt'), 'x');
  const r = await json('sheets_list', {});
  assert.deepEqual(r.files.map((f) => f.name), ['new.xlsm', 'deep.xlsx', 'old.xlsx']); assert.equal(r.more, false);
});

test('sheet_load gives the cells with raw values and formulas for the editor; sheet_version tells when the file changed', async () => {
  const f = fresh('load.xlsx');
  const w = await json('sheet_load', { path: f });
  assert.equal(w.name, 'load.xlsx'); assert.deepEqual(w.sheets.map((s) => s.name), ['Budget', 'Notes']);
  const rent = w.sheets[0].rows.find((r) => r[0] === 1)[2];
  assert.deepEqual(rent.map((c) => [c[0], c[5]]), [[0, 'Rent'], [1, 1000]], 'the number is a number, not the text Excel shows');
  assert.ok(Array.isArray(w.styles));
  const v1 = await json('sheet_version', { path: f });
  await new Promise((r) => setTimeout(r, 20));
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Budget', ref: 'B2', value: '1200' }] });
  assert.notDeepEqual(await json('sheet_version', { path: f }), v1);
});

test('sheet_read shows cells and formulas, and only the sheet or range asked for', async () => {
  const f = fresh('read.xlsx');
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Budget', ref: 'B4', value: '=SUM(B2:B3)' }] });
  const all = await run('sheet_read', { path: f });
  assert.match(all, /Budget!A2: Rent/); assert.match(all, /Budget!B4: .*= SUM\(B2:B3\)/); assert.match(all, /Notes!A1: hello/);
  assert.ok(!(await run('sheet_read', { path: f, sheet: 'budget' })).includes('Notes!'));
  assert.equal(await run('sheet_read', { path: f, range: 'a2:b2' }), 'Budget!A2: Rent\nBudget!B2: 1000');
  assert.match(await run('sheet_read', { path: f, range: 'H9' }), /No filled cells/);
  await assert.rejects(run('sheet_read', { path: f, range: 'A1:' }), /not a range/); await assert.rejects(run('sheet_read', { path: f, sheet: 'Nope' }), /No sheet called "Nope"/);
});

test('sheet_apply changes the file in place; sheet_changes shows the cells before and after; undo puts every byte back', async () => {
  const f = fresh('apply.xlsx'), original = fs.readFileSync(f);
  const said = await run('sheet_apply', { path: f, label: 'raise rent', edits: [{ sheet: 'Budget', ref: 'B2', value: '1200' }, { sheet: 'budget', ref: 'C2', value: '=B2*12' }, { sheet: 'Notes', ref: 'A1', value: 'bye' }] });
  assert.match(said, /Changed 3 cells in apply\.xlsx.*change [\w-]+/);
  assert.match(await run('sheet_read', { path: f }), /Budget!B2: 1200/);
  const { turns } = await json('sheet_changes', { path: f });
  assert.equal(turns.length, 1); assert.equal(turns[0].label, 'raise rent'); assert.equal(turns[0].created, false);
  const byRef = Object.fromEntries(turns[0].cells.map((c) => [`${c.sheet}!${c.ref}`, [c.before, c.after]]));
  assert.deepEqual(byRef, { 'Budget!B2': ['1000', '1200'], 'Budget!C2': ['', '=B2*12'], 'Notes!A1': ['hello', 'bye'] });
  assert.match(await run('sheet_undo', { path: f, change: turns[0].id }), /apply\.xlsx is back as it was/);
  assert.deepEqual(fs.readFileSync(f), original); assert.deepEqual((await json('sheet_changes', { path: f })).turns, []);
});

test("the person's own edits are saved too, but are not listed as the Copilot's changes; undoing after them is refused until forced", async () => {
  const f = fresh('mine.xlsx');
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Budget', ref: 'B2', value: '1500' }] });
  await new Promise((r) => setTimeout(r, 5));
  await run('sheet_save_edits', { path: f, edits: [{ sheet: 'Budget', ref: 'B3', value: '350' }] });
  const { turns } = await json('sheet_changes', { path: f });
  assert.equal(turns.length, 1, "only the Copilot's, and its cells are what the file differs by now");
  assert.deepEqual(turns[0].cells.map((c) => c.ref).sort(), ['B2', 'B3']);
  await assert.rejects(run('sheet_undo', { path: f, change: turns[0].id }), /changed after that change/);
  await run('sheet_undo', { path: f, change: turns[0].id, force: true });
  assert.equal(await run('sheet_read', { path: f, range: 'B2:B3' }), 'Budget!B2: 1000\nBudget!B3: 300', 'forced: the file is as it was before the Copilot');
});

test('keeping a change makes it final: it leaves the list and cannot be undone', async () => {
  const f = fresh('keep.xlsx');
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Budget', ref: 'A2', value: 'Mortgage' }] });
  const id = (await json('sheet_changes', { path: f })).turns[0].id;
  assert.equal(await run('sheet_keep', { path: f, change: id }), 'Kept.');
  assert.deepEqual((await json('sheet_changes', { path: f })).turns, []);
  await assert.rejects(run('sheet_undo', { path: f, change: id }), /was kept/); await assert.rejects(run('sheet_keep', { path: f, change: 'nope' }), /not in the list/);
});

test('bad requests say what is wrong and change nothing: another sheet, too many cells, a path outside, a file that is not Excel', async () => {
  const f = fresh('bad.xlsx'), before = fs.readFileSync(f);
  await assert.rejects(run('sheet_apply', { path: f, edits: [{ sheet: 'Nope', ref: 'A1', value: 'x' }] }), /No sheet called "Nope"\. The sheets are: Budget, Notes/);
  await assert.rejects(run('sheet_apply', { path: f, edits: [] }), /Give the edits/);
  await assert.rejects(run('sheet_apply', { path: f, edits: Array.from({ length: 501 }, (_, i) => ({ sheet: 'Budget', ref: `A${i + 1}`, value: 'x' })) }), /At most 500/);
  assert.match(await run('sheet_apply', { path: f, edits: [{ sheet: 'Budget', ref: 'not a cell', value: 'x' }] }), /Nothing was changed/);
  assert.deepEqual(fs.readFileSync(f), before);
  const away = path.join(outside, 'x.xlsx'); fs.writeFileSync(away, before);
  for (const name of ['sheet_read', 'sheet_load', 'sheet_version', 'sheet_changes']) await assert.rejects(run(name, { path: away }), /outside the folders/, name);
  await assert.rejects(run('sheet_apply', { path: away, edits: [{ sheet: 'Budget', ref: 'A1', value: 'x' }] }), /outside the folders/);
  fs.writeFileSync(file('plain.txt'), 'x'); await assert.rejects(run('sheet_read', { path: file('plain.txt') }), /is not a Excel/);
  fs.writeFileSync(file('broken.xlsx'), 'not a zip'); await assert.rejects(run('sheet_read', { path: file('broken.xlsx') }), /could not be read as an Excel workbook/);
});

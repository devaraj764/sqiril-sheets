import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sdk-changes-')));
const outside = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sdk-outside-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { createChanges, UNDO_DIR } = await import('../src/sdk/changes.js');
after(() => { fs.rmSync(root, { recursive: true, force: true }); fs.rmSync(outside, { recursive: true, force: true }); });

let clock = 1_000_000;
const make = (o = {}) => createChanges({ now: () => clock, ...o });
const f = (n) => path.join(root, n);
const read = (n) => fs.readFileSync(f(n), 'utf8');
const left = () => fs.readdirSync(root).filter((n) => n.endsWith('.tmp'));

test('saving a new file, then undoing it, removes it; nothing is left behind but the list', () => {
  const c = make();
  const r = c.saveFile(f('new.txt'), 'hello', { label: 'add a file' });
  assert.equal(r.created, true); assert.equal(read('new.txt'), 'hello'); assert.deepEqual(left(), []);
  const [t] = c.turns(f('new.txt'));
  assert.equal(t.label, 'add a file'); assert.deepEqual(t.files, [{ path: f('new.txt'), created: true }]);
  c.undo(f('new.txt'), t.id);
  assert.equal(fs.existsSync(f('new.txt')), false); assert.deepEqual(c.turns(f('x')), []);
});

test('replacing a file keeps the old bytes exactly, and undo puts them back (binary too)', () => {
  const c = make(); clock += 60_000;
  const old = Buffer.from([0, 1, 2, 255, 254, 0, 7]);
  fs.writeFileSync(f('b.bin'), old, { mode: 0o640 });
  const r = c.saveFile(f('b.bin'), Buffer.from('new bytes'));
  assert.equal(r.created, false); assert.equal(read('b.bin'), 'new bytes'); assert.equal(fs.statSync(f('b.bin')).mode & 0o777, 0o640, 'same permissions');
  c.undo(f('b.bin'), c.turns(f('b.bin'))[0].id);
  assert.deepEqual(fs.readFileSync(f('b.bin')), old);
});

test('saves that follow each other are one turn, from the first before-copy; a pause, or a different source, starts a new one', () => {
  const c = make(); clock += 60_000;
  fs.writeFileSync(f('a.txt'), 'A0'); fs.writeFileSync(f('b.txt'), 'B0');
  c.saveFile(f('a.txt'), 'A1'); clock += 5000; c.saveFile(f('a.txt'), 'A2'); c.saveFile(f('b.txt'), 'B1');
  let ts = c.turns(f('a.txt')); assert.equal(ts.length, 1); assert.deepEqual(ts[0].files.map((x) => path.basename(x.path)), ['a.txt', 'b.txt']);
  clock += 60_000; c.saveFile(f('a.txt'), 'A3');
  clock += 1000; c.saveFile(f('a.txt'), 'A4', { source: 'you' });
  ts = c.turns(f('a.txt')); assert.deepEqual(ts.map((t) => t.source), ['you', 'copilot', 'copilot'])
  c.undo(f('a.txt'), ts[0].id); assert.equal(read('a.txt'), 'A3', 'the person\'s own edit goes first');
  c.undo(f('a.txt'), ts[1].id); assert.equal(read('a.txt'), 'A2');
  c.undo(f('a.txt'), ts[2].id); assert.equal(read('a.txt'), 'A0', 'the whole first turn: both files back as they were');
  assert.equal(read('b.txt'), 'B0');
});

test('undo refuses a file the person has changed since, until forced', () => {
  const c = make(); clock += 60_000;
  fs.writeFileSync(f('m.txt'), 'M0'); c.saveFile(f('m.txt'), 'M1');
  fs.writeFileSync(f('m.txt'), 'M1 and my own edit');
  const id = c.turns(f('m.txt'))[0].id;
  assert.throws(() => c.undo(f('m.txt'), id), /m\.txt changed after that change/);
  assert.equal(read('m.txt'), 'M1 and my own edit', 'nothing was touched');
  c.undo(f('m.txt'), id, { force: true }); assert.equal(read('m.txt'), 'M0');
  clock += 60_000; c.saveFile(f('gone.txt'), 'x'); fs.rmSync(f('gone.txt'));
  assert.throws(() => c.undo(f('gone.txt'), c.turns(f('gone.txt'))[0].id), /gone\.txt changed/, 'a deleted file counts as changed');
});

test('keeping a turn deletes its before-copies and it can no longer be undone; an unknown turn is said plainly', () => {
  const c = make(); clock += 60_000;
  fs.writeFileSync(f('k.txt'), 'K0'); c.saveFile(f('k.txt'), 'K1');
  const id = c.turns(f('k.txt'))[0].id, dir = path.join(root, UNDO_DIR);
  assert.ok(fs.readdirSync(dir).some((n) => n.endsWith('.bak')));
  c.keep(f('k.txt'), id);
  assert.equal(fs.readdirSync(dir).some((n) => n.startsWith(id) && n.endsWith('.bak')), false);
  assert.equal(c.turns(f('k.txt'))[0].kept, true);
  assert.throws(() => c.undo(f('k.txt'), id), /was kept/); assert.throws(() => c.undo(f('k.txt'), 'nope'), /not in the list/); assert.throws(() => c.keep(f('k.txt'), 'nope'), /not in the list/);
  clock += 1000; c.saveFile(f('k.txt'), 'K2');
  assert.equal(c.turns(f('k.txt')).length >= 2, true, 'a save after a kept turn is a new turn');
});

/** A test of its own in a folder of its own, so counting the saved copies is exact. */
const alone = (fn) => () => {
  const r = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sdk-alone-'))), was = process.env.SQIRIL_APP_FOLDERS;
  process.env.SQIRIL_APP_FOLDERS = r;
  try { fn(r); } finally { process.env.SQIRIL_APP_FOLDERS = was; fs.rmSync(r, { recursive: true, force: true }); }
};
const baks = (r) => fs.readdirSync(path.join(r, UNDO_DIR)).filter((n) => n.endsWith('.bak'));

test('only the last turns are kept, and the oldest drops with its before-copy', alone((r) => {
  const c = make({ keepTurns: 3 });
  for (const n of ['x1', 'x2', 'x3', 'x4', 'x5']) { fs.writeFileSync(path.join(r, 'r.txt'), n); clock += 60_000; c.saveFile(path.join(r, 'r.txt'), `${n}!`); }
  const ts = c.turns(path.join(r, 'r.txt'));
  assert.equal(ts.length, 3); assert.equal(baks(r).length, 3, 'two turns dropped, so two copies deleted');
  assert.ok(ts.every((t) => baks(r).some((n) => n.startsWith(t.id))), 'each turn left has its copy');
  c.undo(path.join(r, 'r.txt'), ts[0].id); assert.equal(fs.readFileSync(path.join(r, 'r.txt'), 'utf8'), 'x5');
}));

test('a size limit drops the oldest first, but never the newest turn', alone((r) => {
  const c = make({ maxBytes: 100 });
  for (let i = 0; i < 4; i++) { fs.writeFileSync(path.join(r, `big${i}.txt`), 'z'.repeat(60)); clock += 60_000; c.saveFile(path.join(r, `big${i}.txt`), 'new'); }
  const ts = c.turns(r);
  assert.equal(ts.length, 1, '60 bytes each, 100 allowed: only the newest fits'); assert.equal(path.basename(ts[0].files[0].path), 'big3.txt'); assert.equal(baks(r).length, 1);
  const tiny = make({ maxBytes: 1 }); fs.writeFileSync(path.join(r, 'one.txt'), 'abc'); clock += 60_000; tiny.saveFile(path.join(r, 'one.txt'), 'x');
  assert.equal(tiny.turns(r).length, 1, 'the newest turn stays even when it alone is over the limit');
}));

test('paths outside the allowed folders are refused, and so is saving into the undo folder itself', () => {
  const c = make();
  assert.throws(() => c.saveFile(path.join(outside, 'x.txt'), 'x'), /outside the folders/);
  assert.throws(() => c.turns(path.join(outside, 'x.txt')), /outside the folders/);
  assert.throws(() => c.saveFile(path.join(root, UNDO_DIR, 'turns.json'), '[]'), /where Sqiril keeps the old versions/);
  assert.throws(() => c.saveFile('', 'x'), /Give the full path/);
});

test('a failed write leaves no temporary file and keeps the old one', () => {
  const c = make(); clock += 60_000;
  fs.mkdirSync(f('adir')); // saving onto a folder cannot work
  assert.throws(() => c.saveFile(f('adir'), 'x'));
  assert.deepEqual(left(), []); assert.equal(fs.statSync(f('adir')).isDirectory(), true);
});

test('the bytes a file had before a turn can be read back, until the turn is kept', () => {
  const c = make(); clock += 60_000;
  fs.writeFileSync(f('before.txt'), 'old'); c.saveFile(f('before.txt'), 'new'); c.saveFile(f('made.txt'), 'fresh');
  const id = c.turns(f('before.txt'))[0].id;
  assert.equal(c.beforeOf(f('before.txt'), id, f('before.txt')).toString(), 'old');
  assert.equal(c.beforeOf(f('before.txt'), id, f('made.txt')), null, 'a file the turn created had no before');
  assert.throws(() => c.beforeOf(f('before.txt'), id, f('other.txt')), /did not touch/); assert.throws(() => c.beforeOf(f('before.txt'), 'nope', f('before.txt')), /not in the list/);
  c.keep(f('before.txt'), id); assert.throws(() => c.beforeOf(f('before.txt'), id, f('before.txt')), /was kept/);
});

test('a folder that is read-only refuses a save with a plain sentence, and a changeable one still saves', async () => {
  const ro = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sdk-ro-')));
  const prev = process.env.SQIRIL_APP_READONLY;
  try {
    process.env.SQIRIL_APP_FOLDERS = [root, ro].join(path.delimiter);
    process.env.SQIRIL_APP_READONLY = ro;
    const { assertWritable, readOnlyFolders } = await import('../src/sdk/folders.js');
    const c = make();
    assert.deepEqual(readOnlyFolders(), [ro]);
    assert.throws(() => assertWritable(path.join(ro, 'a.txt')), /only read/);
    assert.throws(() => c.saveFile(path.join(ro, 'a.txt'), 'x', { label: 'try' }), /may only read/);
    assert.equal(fs.existsSync(path.join(ro, 'a.txt')), false);
    assert.equal(fs.readdirSync(ro).length, 0, 'nothing was made in a read-only folder, not even an undo folder');
    assert.doesNotThrow(() => assertWritable(f('ok.txt')));
    assert.equal(c.saveFile(f('ok.txt'), 'fine', { label: 'save' }).created, true);
  } finally {
    process.env.SQIRIL_APP_FOLDERS = root;
    if (prev === undefined) delete process.env.SQIRIL_APP_READONLY; else process.env.SQIRIL_APP_READONLY = prev;
    fs.rmSync(ro, { recursive: true, force: true });
  }
});

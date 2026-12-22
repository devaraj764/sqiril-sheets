import test from 'node:test';
import assert from 'node:assert/strict';
import { connect } from '../src/sdk/screen.js';

// A frame and its window, as two objects that pass messages the way postMessage does.
function pair() {
  const listeners = [], sent = [];
  const parent = { postMessage: (m) => { sent.push(m); } };
  const win = { parent, addEventListener: (t, fn) => t === 'message' && listeners.push(fn), removeEventListener: (t, fn) => { const i = listeners.indexOf(fn); if (i >= 0) listeners.splice(i, 1); } };
  const fromWindow = (data, source = parent) => listeners.slice().forEach((fn) => fn({ data, source }));
  return { win, parent, sent, fromWindow, listeners };
}

test('it says hello, waits for init, then calls tools and gets plain text back', async () => {
  const p = pair(); const ready = connect({ win: p.win });
  assert.deepEqual(p.sent[0], { sqiril: 1, type: 'hello' });
  p.fromWindow({ sqiril: 1, type: 'init', opens: ['.xlsx'], tools: ['sheet_read'], dark: true });
  const s = await ready; assert.deepEqual(s.opens, ['.xlsx']); assert.deepEqual(s.tools, ['sheet_read']); assert.equal(s.dark, true);
  const r = s.call('sheet_read', { range: 'A1' });
  assert.deepEqual(p.sent[1], { sqiril: 1, type: 'call', id: 1, tool: 'sheet_read', args: { range: 'A1' } });
  p.fromWindow({ sqiril: 1, id: 1, ok: true, text: '{"a":1}', isError: false });
  assert.equal(await r, '{"a":1}');
  const j = s.callJson('sheet_read'); p.fromWindow({ sqiril: 1, id: 2, ok: true, text: '{"a":1}' });
  assert.deepEqual(await j, { a: 1 });
});

test('an error from the app, or from the window, rejects with its sentence; several calls at once do not mix up', async () => {
  const p = pair(); const ready = connect({ win: p.win }); p.fromWindow({ sqiril: 1, type: 'init' }); const s = await ready;
  const a = s.call('one'), b = s.call('two'), c = s.call('three');
  p.fromWindow({ sqiril: 1, id: 3, ok: true, text: 'C' }); p.fromWindow({ sqiril: 1, id: 1, ok: true, text: 'A', isError: true }); p.fromWindow({ sqiril: 1, id: 2, ok: false, error: 'switched off' });
  assert.equal(await c, 'C'); await assert.rejects(a, /^Error: A$/); await assert.rejects(b, /switched off/);
});

test('only the window that holds the frame is believed', async () => {
  const p = pair(); const ready = connect({ win: p.win, helloMs: 50 });
  p.fromWindow({ sqiril: 1, type: 'init' }, { postMessage() {} }); // another window
  p.fromWindow({ type: 'init' }); p.fromWindow('init'); p.fromWindow(null); p.fromWindow({ sqiril: 2, type: 'init' }); // not our messages
  await assert.rejects(ready, /only works inside Sqiril/);
  assert.equal(p.listeners.length, 0, 'it stops listening when it gives up');
});

test('a page opened outside Sqiril says so at once; a call that is never answered gives up; close() frees everything', async () => {
  await assert.rejects(connect({ win: { parent: null, addEventListener() {}, removeEventListener() {} } }), /only works inside Sqiril/);
  const self = { addEventListener() {}, removeEventListener() {} }; self.parent = self;
  await assert.rejects(connect({ win: self }), /only works inside Sqiril/);
  const p = pair(); const ready = connect({ win: p.win, callMs: 30 }); p.fromWindow({ sqiril: 1, type: 'init' }); const s = await ready;
  await assert.rejects(s.call('slow'), /slow took longer than/);
  const open = s.call('open'); s.close(); await assert.rejects(open, /screen was closed/); assert.equal(p.listeners.length, 0);
});

test('a file the window was asked to open is passed on, and only when it looks like one', async () => {
  const withFile = pair(); const a = connect({ win: withFile.win }); withFile.fromWindow({ sqiril: 1, type: 'init', file: { path: '/home/me/Budget.xlsx', name: 'Budget.xlsx', extra: 1 } });
  assert.deepEqual((await a).file, { path: '/home/me/Budget.xlsx', name: 'Budget.xlsx' });
  for (const bad of [undefined, null, 'x', 5, {}, { path: 1, name: 'a' }, { path: '/a' }]) {
    const p = pair(); const r = connect({ win: p.win }); p.fromWindow({ sqiril: 1, type: 'init', file: bad }); assert.equal((await r).file, null, JSON.stringify(bad));
  }
});

test('setFile tells the window which file the screen shows, or that it shows none', async () => {
  const p = pair(); const ready = connect({ win: p.win }); p.fromWindow({ sqiril: 1, type: 'init' }); const s = await ready;
  s.setFile('/home/me/Budget.xlsx'); s.setFile(null); s.setFile(''); s.setFile(42);
  assert.deepEqual(p.sent.slice(1), [
    { sqiril: 1, type: 'location', file: '/home/me/Budget.xlsx' }, { sqiril: 1, type: 'location', file: null }, { sqiril: 1, type: 'location', file: null }, { sqiril: 1, type: 'location', file: null },
  ]);
});

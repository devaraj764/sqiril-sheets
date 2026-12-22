// The link between an app's screen (web files in a sandboxed frame inside Sqiril's window) and the app's own tools. Runs in the browser, in the frame:
// it imports nothing from Node. Use it from the screen's own script:
//
//   import { connect } from './sdk/screen.js';   // (the path to this file from your screen's script)
//   const sqiril = await connect();                       // { opens, tools, dark, file, call, callJson }
//   if (sqiril.file) openIt(sqiril.file.path);              // the window was asked to open one file: { path, name }, or null
//   const rows = await sqiril.callJson('sheet_read', { path, range: 'A1:D20' });
//   sqiril.setFile(path);                                    // tell the window which file the screen shows (null for none), so its address and a reload follow it
//
// The window answers only this frame, and the core passes a call on only if it is one of this app's tools that is switched on, so a screen can do
// nothing but ask its own app. The frame has no network and no sign-in. See Sqiril's lib/sites/app-screens.js for the other half.

/** Connect to the window. Rejects if nothing answers (the page was opened outside Sqiril), instead of waiting for ever. */
export function connect({ win = globalThis, target = win.parent, helloMs = 4000, callMs = 120_000 } = {}) {
  return new Promise((resolve, reject) => {
    if (!target || target === win) return reject(new Error('This screen only works inside Sqiril Copilot.'));
    const pending = new Map();
    let next = 1, ready = false;

    const onMessage = (e) => {
      const m = e?.data;
      if (e?.source !== target || !m || typeof m !== 'object' || m.sqiril !== 1) return; // only the window that holds this frame
      if (m.type === 'init' && !ready) { ready = true; clearTimeout(hello); resolve(api(m)); return; }
      const p = pending.get(m.id);
      if (!p) return;
      pending.delete(m.id); clearTimeout(p.timer);
      if (m.ok === true) m.isError ? p.reject(new Error(String(m.text || 'The app reported an error.'))) : p.resolve(String(m.text ?? ''));
      else p.reject(new Error(String(m.error || 'The app did not answer.')));
    };
    win.addEventListener('message', onMessage);
    const hello = setTimeout(() => { win.removeEventListener('message', onMessage); reject(new Error('This screen only works inside Sqiril Copilot: nothing answered.')); }, helloMs);
    target.postMessage({ sqiril: 1, type: 'hello' }, '*');

    const api = (init) => {
      const call = (tool, args = {}) => new Promise((res, rej) => {
        const id = next++;
        const timer = setTimeout(() => { pending.delete(id); rej(new Error(`${tool} took longer than ${Math.round(callMs / 1000)} seconds.`)); }, callMs);
        pending.set(id, { resolve: res, reject: rej, timer });
        target.postMessage({ sqiril: 1, type: 'call', id, tool: String(tool), args: args && typeof args === 'object' ? args : {} }, '*');
      });
      return {
        opens: Array.isArray(init.opens) ? init.opens : [], tools: Array.isArray(init.tools) ? init.tools : [], dark: !!init.dark,
        file: init.file && typeof init.file.path === 'string' && typeof init.file.name === 'string' ? { path: init.file.path, name: init.file.name } : null,
        call, callJson: async (tool, args) => JSON.parse(await call(tool, args)),
        setFile: (path) => target.postMessage({ sqiril: 1, type: 'location', file: typeof path === 'string' && path ? path : null }, '*'),
        close: () => { win.removeEventListener('message', onMessage); for (const p of pending.values()) { clearTimeout(p.timer); p.reject(new Error('The screen was closed.')); } pending.clear(); },
      };
    };
  });
}

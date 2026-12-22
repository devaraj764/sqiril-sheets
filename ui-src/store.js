// The one place the screen's state lives. main.js (Univer, saving, watching the file) changes it with set(); the React screen reads it with useStore() and asks for things through actions.
import { useSyncExternalStore } from 'react';

let snap = {
  view: 'picker',                    // 'picker' (choose a file) or 'book' (a file is open)
  title: 'Sheets', status: { text: '', bad: false }, cut: '',
  ex: { files: [], more: false, q: '', dir: '', sort: 'recent', loading: true, error: '' },
  turns: [], sideOpen: false,        // the Copilot's changes waiting, and whether you opened their panel
  charts: [], multi: false, tab: 'grid', // the file's charts (each is a tab beside the grid), whether it has more than one sheet, and the tab showing
};
const subs = new Set();
export const get = () => snap;
export const set = (patch) => { snap = { ...snap, ...patch }; for (const f of subs) f(); };
export const setEx = (patch) => set({ ex: { ...snap.ex, ...patch } });
export const useStore = () => useSyncExternalStore((f) => { subs.add(f); return () => subs.delete(f); }, get);
/** What the screen can ask main.js to do; main.js fills it in. */
export const actions = {};

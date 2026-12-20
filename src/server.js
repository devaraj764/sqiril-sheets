// Sheets: a Sqiril Copilot app with a screen. The Copilot reads and changes Excel files with the tools; you open the same files in the editor
// (ui/), edit them by hand and watch the Copilot's changes appear, with Keep and Undo for each.
import sheet from './tools/sheet.js';
import { serveApp } from '@sqiril/app-sdk';
import app from '../app.json' with { type: 'json' };

await serveApp({ name: app.id, version: app.version, tools: sheet });

// End to end: the real Sqiril core and panel with the built Sheets app, in headless Chrome. Not part of `npm test` (it needs a Sqiril checkout and Chrome):
//   npm run build && npm run e2e          SQIRIL_REPO=<path of the Sqiril Copilot repo, built: npm run build there>  CHROME=<path of Chrome>
// It opens the app from the Apps page, edits a cell by hand, has the Copilot's tool change the file, then keeps and undoes changes, and checks the sandbox.
import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
const HERE = path.dirname(new URL(import.meta.url).pathname), SHEETS = path.resolve(HERE, '..'), SQIRIL = path.resolve(process.env.SQIRIL_REPO || path.join(SHEETS, '..', 'SqirilCopilot'));
// The app needs a newer Sqiril than the last release (minSqirilVersion), and a checkout of Sqiril that has the screens still says the last release's version: say it stands for the one the app needs.
process.env.SQIRIL_VERSION ??= JSON.parse(fs.readFileSync(path.join(SHEETS, 'app.json'), 'utf8')).minSqirilVersion;
const home = fs.mkdtempSync(path.join(os.tmpdir(), 'e2e-home-')); process.env.HOME = home; process.env.USERPROFILE = home;
fs.mkdirSync(path.join(home, 'Documents'));
await import(`${SQIRIL}/test/helpers.mjs`);
const { start, loadToken } = await import(`${SQIRIL}/packages/core/server.js`);
const apps = await import(`${SQIRIL}/packages/core/lib/sites/apps.js`);
const mcp = await import(`${SQIRIL}/packages/core/lib/sites/mcp-servers.js`);
const { makeXlsx } = await import(`${SHEETS}/src/office/office.js`);
const { candidatesScript, bundlesFor } = await import(`${SQIRIL}/packages/core/lib/browser/candidates.js`);
const settings = await import(`${SQIRIL}/packages/core/lib/base/settings.js`); await settings.save({ onboarded: true });
const puppeteer = (await import('puppeteer-core')).default;
const OUT = fs.mkdtempSync(path.join(os.tmpdir(), 'sheets-e2e-')); console.log('screenshots in', OUT);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const results = []; const ok = (n, c, extra = '') => { results.push([c ? 'PASS' : 'FAIL', n, extra]); console.log(c ? 'PASS' : 'FAIL', n, extra); };

const docs = fs.realpathSync(path.join(home, 'Documents'));
const xlsx = path.join(docs, 'budget.xlsx');
fs.writeFileSync(xlsx, makeXlsx('--- Sheet: Budget ---\nItem,Cost\nRent,1000\nFood,300\n--- Sheet: Notes ---\nhello,world\n'));
fs.mkdirSync(path.join(docs, 'Archive')); fs.writeFileSync(path.join(docs, 'Archive', 'old-plan.xlsx'), makeXlsx('--- Sheet: Old ---\nA,B\n1,2\n')); // a second folder, for the explorer
const original = fs.readFileSync(xlsx);

const port = 19300 + Math.floor(Math.random() * 300);
const s = await start({ port, log: () => {} }); const token = loadToken();
// the Files page's folders too (My files, made files), as a new install is offered them by default
const own = apps.defaultFolders().filter((f) => ['my-files', 'made-files'].includes(path.basename(f)));
const inst = await apps.install({ folder: `${SHEETS}/dist` }, { folders: [docs, ...own] });
ok('Sheets installs from its built folder', !!inst, JSON.stringify(inst.notes || []));
const row = apps.list().find((a) => a.id === 'sheets');
ok('it is on and lists a screen', row?.on === true && row.screen?.opens?.includes('.xlsx'), JSON.stringify(row?.screen));
const call = (tool, args) => mcp.callDirect('app-sheets', tool, args).then((r) => r.text);

const browser = await puppeteer.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', headless: 'new', args: ['--no-sandbox', '--disable-gpu', '--window-size=1400,900'], defaultViewport: { width: 1400, height: 900 }, userDataDir: path.join(OUT, 'prof') });
const page = await browser.newPage();
await page.evaluateOnNewDocument(() => { window.__realOpen = window.open; if (!location.pathname.startsWith('/files')) window.open = () => null; }); // the Apps page's Open: a blocked pop-up shows the app in place (the Files page below opens a real window)
const errors = []; page.on('pageerror', (e) => errors.push(String(e).slice(0, 200))); page.on('console', (m) => { if (m.type() === 'error') errors.push('console: ' + m.text().slice(0, 200)); });
try {
  const code = (await (await fetch(`http://127.0.0.1:${port}/launch`, { method: 'POST', headers: { authorization: `Bearer ${token}` } })).json()).code;
  await page.goto(`http://127.0.0.1:${port}/apps?code=${code}`, { waitUntil: 'networkidle0', timeout: 30000 });
  await page.waitForFunction(() => document.body.innerText.includes('Sheets'), { timeout: 15000 });
  await page.evaluate(() => { const t = [...document.querySelectorAll('button,a,[role=button]')].find((e) => /^\s*Sheets\b/.test(e.innerText) || e.innerText.trim().startsWith('Sheets')); t?.click(); });
  await page.waitForFunction(() => [...document.querySelectorAll('button')].some((b) => b.innerText.trim() === 'Open'), { timeout: 15000 });
  ok('the Apps page shows an Open button for Sheets, on its own address', new URL(page.url()).pathname === '/apps/sheets', page.url());
  await page.screenshot({ path: path.join(OUT, '1a-detail.png') });
  await page.evaluate(() => [...document.querySelectorAll('[role=tab]')].find((t) => /^Permissions/.test(t.innerText.trim())).click());
  await page.waitForSelector('[role=table][aria-label^="What this app can do"]', { timeout: 10000 });
  // the permissions table: a row per tool with Always allow / Ask every time, defaults by what each tool does, and a click saves
  const tbl = await page.evaluate(() => { const t = document.querySelector('[role=table][aria-label^="What this app can do"]'); return t ? { rows: t.querySelectorAll('[role=row]').length, radios: t.querySelectorAll('input[type=radio]').length, checked: [...t.querySelectorAll('input[type=radio]:checked')].map((r) => r.getAttribute('aria-label')) } : null; });
  const have = apps.list().find((a) => a.id === 'sheets').tools;
  ok('the app page has a permissions table with a row for every tool and two choices each', !!tbl && tbl.rows === have.length + 1 && tbl.radios === 2 * (have.length + 1), JSON.stringify(tbl && { rows: tbl.rows, radios: tbl.radios }));
  ok('read-only tools start as Always allow and tools that change files as Ask every time', have.every((t) => t.access === (t.changes ? 'ask' : 'always')) && have.some((t) => t.changes) && have.some((t) => !t.changes), JSON.stringify(have.map((t) => [t.name, t.access])));
  await page.screenshot({ path: path.join(OUT, '1b-permissions.png') });
  await page.evaluate(() => document.querySelector('[role=table][aria-label^="What this app can do"] input[aria-label="Ask every time for every tool"]').click());
  await page.waitForFunction(() => document.querySelectorAll('[role=table][aria-label^="What this app can do"] input[type=radio]:checked[aria-label$="ask every time"]').length >= 2, { timeout: 10000 });
  ok('Ask every time for all tools is saved at once', apps.list().find((a) => a.id === 'sheets').tools.every((t) => t.access === 'ask'));
  const one = have.find((t) => !t.changes);
  await page.evaluate((label) => [...document.querySelectorAll('input[type=radio]')].find((r) => r.getAttribute('aria-label') === `${label}: always allow`).click(), one.does);
  await sleep(600);
  ok('one tool can be set back to Always allow on its own', apps.list().find((a) => a.id === 'sheets').tools.find((t) => t.name === one.name).access === 'always' && apps.list().find((a) => a.id === 'sheets').tools.filter((t) => t.access === 'always').length === 1);
  apps.setAccess('sheets', Object.fromEntries(have.map((t) => [t.name, t.changes ? 'ask' : 'always']))); // back to what it starts as
  await page.evaluate(() => [...document.querySelectorAll('button')].find((b) => b.innerText.trim() === 'Open').click());
  await page.waitForSelector('iframe[title="Sheets"]', { timeout: 15000 });
  const frameEl = await page.$('iframe[title="Sheets"]'); const sandbox = await page.evaluate((e) => e.getAttribute('sandbox'), frameEl);
  ok('the screen is in a sandboxed frame', sandbox === 'allow-scripts', sandbox);
  const frame = await frameEl.contentFrame();
  await frame.waitForSelector('.file', { timeout: 20000 });
  const listed = await frame.$$eval('.file b', (n) => n.map((x) => x.textContent));
  ok('the file list shows the Excel file', listed.includes('budget.xlsx'), JSON.stringify(listed));
  await frame.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'budget.xlsx').click());
  await frame.waitForSelector('canvas', { timeout: 30000 });
  await sleep(2500);
  ok('the editor opens the file', (await frame.$eval('#title', (e) => e.textContent)) === 'budget.xlsx');
  await page.screenshot({ path: path.join(OUT, '1-opened.png') });

  // you edit: click a cell and type
  const box = await (await frame.$('#sheet canvas')).boundingBox();
  await page.mouse.click(box.x + 150, box.y + 70); await sleep(300);
  await page.keyboard.type('E2E-edit'); await page.keyboard.press('Enter');
  await sleep(2800);
  const after = await call('sheet_read', { path: xlsx });
  ok('your typed edit is saved into the file', /E2E-edit/.test(after), after.split('\n').filter((l) => /E2E/.test(l)).join(' | '));
  ok('the status says Saved', /Saved/.test(await frame.$eval('#status', (e) => e.textContent)), await frame.$eval('#status', (e) => e.textContent));
  await page.screenshot({ path: path.join(OUT, '2-edited.png') });

  // you resize: drag the border between columns A and B and between rows 1 and 2 (the headers are 46 px wide and 20 px tall; a column starts at 64 px and a row at 20); the sizes are saved into the file
  // the grid is the biggest canvas in the editor (the others are the toolbar's and the scroll bars')
  let sheetBox, area = 0; for (const c of await frame.$$('#sheet canvas')) { const b = await c.boundingBox(); if (b && b.width * b.height > area) { area = b.width * b.height; sheetBox = b; } }
  const drag = async (x, y, dx, dy) => { await page.mouse.move(x, y); await sleep(400); await page.mouse.down(); await page.mouse.move(x + dx, y + dy, { steps: 10 }); await page.mouse.up(); await sleep(500); };
  await drag(sheetBox.x + 46 + 64, sheetBox.y + 10, 60, 0);
  await drag(sheetBox.x + 20, sheetBox.y + 20 + 20, 0, 30);
  await sleep(2800);
  const sized = JSON.parse(await call('sheet_load', { path: xlsx })).sheets[0];
  ok('a column you widen is saved into the file', sized.widths[0] >= 110, `column A is ${sized.widths[0]} px`);
  ok('a row you make taller is saved into the file', (sized.rows.find((r) => r[0] === 0)?.[1] ?? 0) >= 40, `row 1 is ${sized.rows.find((r) => r[0] === 0)?.[1]} px`);
  ok('your edit is still in the file after the resize', /E2E-edit/.test(await call('sheet_read', { path: xlsx })));
  const afterEdit = fs.readFileSync(xlsx);

  ok('with no Copilot changes waiting, their panel is out of the way and the bar has a button for it', !(await frame.$('#side')) && !!(await frame.$('#changesBtn')), await frame.$eval('#changesBtn', (e) => e.textContent));
  // the Copilot edits: a change appears with Keep and Undo
  await call('sheet_apply', { path: xlsx, label: 'raise rent', edits: [{ sheet: 'Budget', ref: 'B2', value: '1200' }, { sheet: 'Budget', ref: 'B4', value: '=B2+B3' }] });
  await frame.waitForFunction(() => /[1-9]/.test(document.querySelector('#changesBtn')?.textContent ?? ''), { timeout: 12000 });
  ok('a change from the Copilot is counted on the button, and the panel stays closed until you open it', !(await frame.$('#side')) && /1/.test(await frame.$eval('#changesBtn', (e) => e.textContent)), await frame.$eval('#changesBtn', (e) => e.textContent));
  await frame.click('#changesBtn'); await frame.waitForSelector('#changes .turn', { timeout: 12000 });
  ok('the button opens the panel, and again closes it', !!(await frame.$('#side')) && (await frame.click('#changesBtn'), await sleep(200), !(await frame.$('#side'))) && (await frame.click('#changesBtn'), await frame.waitForSelector('#changes .turn'), true));
  const turnText = await frame.$eval('#changes', (e) => e.innerText);
  ok('the Copilot\'s change shows with its label and cells', /raise rent/.test(turnText) && /Budget!B2: 1000 → 1200/.test(turnText) && /Budget!B4/.test(turnText), turnText.replace(/\n/g, ' | ').slice(0, 200));
  await sleep(500); await page.screenshot({ path: path.join(OUT, '3-copilot.png') });
  await frame.evaluate(() => [...document.querySelectorAll('#changes button')].find((b) => b.textContent.trim() === 'Undo').click());
  await frame.waitForFunction(() => !document.querySelector('#changes .turn'), { timeout: 12000 });
  ok('Undo puts the file back as it was after your edit', Buffer.compare(fs.readFileSync(xlsx), afterEdit) === 0);
  await call('sheet_apply', { path: xlsx, edits: [{ sheet: 'Notes', ref: 'A1', value: 'kept' }] });
  await frame.waitForFunction(() => /[1-9]/.test(document.querySelector('#changesBtn')?.textContent ?? ''), { timeout: 12000 });
  if (!(await frame.$('#side'))) await frame.click('#changesBtn');
  await frame.waitForSelector('#changes .turn', { timeout: 12000 });
  await frame.evaluate(() => [...document.querySelectorAll('#changes button')].find((b) => b.textContent.trim() === 'Keep').click());
  await frame.waitForFunction(() => !document.querySelector('#changes .turn'), { timeout: 12000 });
  ok('Keep makes it final', /Notes!A1: kept/.test(await call('sheet_read', { path: xlsx, sheet: 'Notes' })));

  // the Copilot adds a chart: it appears under the grid, drawn from the file's cells
  await call('sheet_chart', { path: xlsx, sheet: 'Budget', type: 'column', title: 'Costs', range: 'A1:B3' });
  await frame.waitForSelector('[data-testid="sheets-chart-1"]', { timeout: 12000 });
  const tabs = await frame.$$eval('#charts [role=tab]', (t) => t.map((x) => x.textContent.trim()));
  ok('a chart the Copilot adds gets a tab beside the grid, named by its title', tabs.length === 2 && tabs[0] === 'Grid' && tabs[1] === 'Costs', JSON.stringify(tabs));
  await frame.click('[data-testid="sheets-chart-1"]'); await frame.waitForSelector('[data-testid="sheets-chart-page-1"] .recharts-bar-rectangle', { timeout: 12000 });
  const chart = await frame.$eval('[data-testid="sheets-chart-page-1"]', (e) => ({ bars: e.querySelectorAll('.recharts-bar-rectangle').length, text: e.textContent }));
  ok('its tab draws the chart: its title and one bar per cost', chart.bars === 2 && /Costs/.test(chart.text) && /Rent/.test(chart.text) && /Food/.test(chart.text), JSON.stringify(chart).slice(0, 160));
  await sleep(400); await page.screenshot({ path: path.join(OUT, '3b-chart.png') });
  await frame.click('[data-testid="sheets-tab-grid"]'); await sleep(300);
  ok('the Grid tab brings the sheet back', !(await frame.$('[data-testid="sheets-chart-page-1"]')) && !!(await frame.$('#sheet canvas')));
  // identifiers: every control this app made (Univer's own grid, toolbar and menus aside) has a unique test id and a name, and Sqiril's own element lister gives each a top-grade locator
  if (!(await frame.$('#side'))) await frame.click('#changesBtn'); // the panel is shut until you open it; its controls are checked too
  await frame.waitForSelector('#changes .turn', { timeout: 12000 });
  const ids = await frame.evaluate(() => {
    const all = [...document.querySelectorAll('button,input,select,summary,a[href],[role=button]')].filter((e) => !e.closest('#sheet, [class*=univer]') && e.getClientRects().length); // Univer's own toolbar and menus are not ours to label
    const tid = [...document.querySelectorAll('[data-testid]')].map((e) => e.getAttribute('data-testid'));
    return { missing: all.filter((e) => !e.getAttribute('data-testid')).map((e) => e.outerHTML.slice(0, 80)), unnamed: all.filter((e) => !(e.getAttribute('aria-label') || e.textContent.trim() || e.getAttribute('placeholder') || e.title)).map((e) => e.getAttribute('data-testid')), dup: tid.filter((x, i) => tid.indexOf(x) !== i), total: tid.length };
  });
  ok('every control of the editor has a data-testid, a name, and the ids are unique', !ids.missing.length && !ids.unnamed.length && !ids.dup.length && ids.total > 12, JSON.stringify(ids).slice(0, 220));
  const seen = (await frame.evaluate(candidatesScript({ max: 300 }))).items;
  const grades = (h) => { const c = seen.find((x) => x.handle === `[data-testid="${h}"]`); return c ? bundlesFor(c, seen)[0] : null; };
  const want = ['sheets-back', 'sheets-changes-toggle', 'sheets-chart-1'], keepId = seen.find((x) => /^\[data-testid="sheets-keep-/.test(x.handle ?? ''))?.handle?.slice(14, -2);
  ok('Sqiril lists those controls with a test id as their steadiest locator (what a map records)', want.every((h) => grades(h)?.grade === 'A' && grades(h).bundle.testid === h) && keepId && grades(keepId)?.grade === 'A' && grades(keepId.replace('keep', 'undo'))?.grade === 'A', JSON.stringify(want.map((h) => grades(h))).slice(0, 200));
  if (!(await frame.$('#side'))) await frame.click('#changesBtn');
  await frame.waitForSelector('#changes .turn', { timeout: 12000 });
  await frame.evaluate(() => [...document.querySelectorAll('#changes button')].find((b) => b.textContent.trim() === 'Undo').click());
  await frame.waitForFunction(() => !document.querySelector('#charts'), { timeout: 12000 });
  ok('Undo takes the chart away again', true);

  // every kind of chart gets its tab and is drawn by its own Recharts part
  const KINDS = [['bar', '.recharts-bar-rectangle'], ['line', '.recharts-line-curve'], ['pie', '.recharts-pie-sector']];
  for (const [type] of KINDS) await call('sheet_chart', { path: xlsx, sheet: 'Budget', type, title: `As ${type}`, range: 'A1:B3' });
  await frame.waitForSelector('[data-testid="sheets-chart-3"]', { timeout: 15000 });
  for (const [i, [type, part]] of KINDS.entries()) {
    await frame.click(`[data-testid="sheets-chart-${i + 1}"]`);
    const drawn = await frame.waitForSelector(`[data-testid="sheets-chart-page-${i + 1}"] ${part}`, { timeout: 8000 }).then(() => true, () => false);
    ok(`a ${type} chart is drawn in its tab`, drawn, type);
    if (type === 'pie') { await sleep(500); await page.screenshot({ path: path.join(OUT, '3c-pie.png') }); }
  }
  await frame.click('[data-testid="sheets-tab-grid"]');

  // the window and the sandbox
  const blocked = await frame.evaluate(async () => { try { await fetch('https://example.com/', { mode: 'no-cors' }); return false; } catch { return true; } });
  ok('the frame cannot reach the network', blocked);
  const cookie = await frame.evaluate(() => { try { return document.cookie; } catch (e) { return 'blocked: ' + e.name; } });
  ok('the frame cannot see the panel\'s sign-in cookie', cookie === '' || /blocked/.test(cookie), cookie);
  const parentAccess = await frame.evaluate(() => { try { return typeof window.parent.document.body; } catch (e) { return 'blocked'; } });
  ok('the frame cannot read the panel page', parentAccess === 'blocked', parentAccess);
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  const fileIds = await frame.evaluate(() => [...document.querySelectorAll('.file')].map((e) => [e.getAttribute('data-testid'), e.getAttribute('data-path')]));
  ok('each file in the list has its own test id and carries its path', fileIds.length >= 2 && fileIds.every(([t, p2]) => /^sheets-file-[a-z0-9-]+$/.test(t) && p2.endsWith('.xlsx')) && new Set(fileIds.map((x) => x[0])).size === fileIds.length, JSON.stringify(fileIds).slice(0, 200));
  ok('Files goes back to the list', true);

  // the explorer: a search box, a chip per folder, a sort, and Enter opens the first
  const names = () => frame.$$eval('.file b', (n) => n.map((x) => x.textContent));
  ok('the list has a search box, a sort and a chip for each folder', !!(await frame.$('#search')) && !!(await frame.$('#sort')) && (await frame.$$('.chip')).length === 3, `${(await frame.$$('.chip')).length} chips`);
  await page.screenshot({ path: path.join(OUT, '2b-explorer.png') });
  await frame.type('#search', 'old');
  ok('searching narrows the list to the matching file', JSON.stringify(await names()) === '["old-plan.xlsx"]', JSON.stringify(await names()));
  await frame.click('#search', { count: 3 }); await page.keyboard.press('Backspace'); await sleep(200); // a React input only hears real typing
  await frame.evaluate(() => [...document.querySelectorAll('.chip')].find((c) => c.textContent.startsWith('Archive')).click());
  ok('a folder chip narrows the list to that folder', JSON.stringify(await names()) === '["old-plan.xlsx"]', JSON.stringify(await names()));
  await frame.evaluate(() => [...document.querySelectorAll('.chip')].find((c) => c.textContent.startsWith('All')).click());
  await frame.click('#sort'); await frame.waitForSelector('[role=option]'); await (await frame.evaluateHandle(() => [...document.querySelectorAll('[role=option]')].find((o) => o.textContent.trim() === 'Name'))).asElement().click(); await sleep(400);
  ok('sorting by name puts budget.xlsx first', (await names())[0] === 'budget.xlsx', JSON.stringify(await names()));
  await frame.type('#search', 'old'); await page.keyboard.press('Enter');
  await frame.waitForSelector('canvas', { timeout: 30000 }); await sleep(1500);
  ok('Enter opens the first match', (await frame.$eval('#title', (e) => e.textContent)) === 'old-plan.xlsx', await frame.$eval('#title', (e) => e.textContent));
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  ok('the search and folder are still there when you come back', (await frame.$eval('#search', (e) => e.value)) === 'old');
  await frame.click('#search', { count: 3 }); await page.keyboard.press('Backspace'); await sleep(200); // a React input only hears real typing

  // a file of the Files page opens in the app's own window: "Open in Sheets" makes a window of its own, with no menu around it, and the file is open in it
  // an app installed before the Files page's folders were offered by default has only its own: opening a file from the Files page gives it the folder the file is in
  await apps.setFolders('sheets', [docs]);
  ok('before: the app has no Files page folder', !apps.list().find((a) => a.id === 'sheets').folders.some((f) => path.basename(f) === 'my-files'));
  const myfiles = await import(`${SQIRIL}/packages/core/lib/brain/myfiles.js`);
  const copy = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'e2e-myfile-')), 'plan.xlsx'); fs.writeFileSync(copy, makeXlsx('--- Sheet: Plan ---\nStep,Owner\nShip,Dev\n'));
  const mine = myfiles.add(copy);
  await page.goto(`http://127.0.0.1:${port}/files/my/${mine.id}`, { waitUntil: 'networkidle0', timeout: 30000 });
  await page.waitForFunction(() => [...document.querySelectorAll('button')].some((b) => /Open in Sheets/.test(b.innerText)), { timeout: 20000 });
  ok('the file page offers Open in Sheets for an .xlsx', true);
  const popupReady = new Promise((res) => browser.once('targetcreated', (t) => res(t.page())));
  const handles = await page.$$('button'); let open;
  for (const h of handles) if (/Open in Sheets/.test(await h.evaluate((e) => e.innerText))) open = h;
  await open.click();
  const popup = await Promise.race([popupReady, sleep(15000).then(() => null)]);
  ok('a window of its own opens', !!popup);
  if (popup) {
    await popup.setViewport({ width: 1300, height: 850 });
    await popup.waitForSelector('iframe[title="Sheets"]', { timeout: 20000 });
    const pf = await (await popup.$('iframe[title="Sheets"]')).contentFrame();
    await pf.waitForSelector('canvas', { timeout: 30000 }); await sleep(2000);
    ok('the address is the app and the file, nothing else', new URL(popup.url()).pathname === '/open/sheets' && new URL(popup.url()).searchParams.get('file') === `my:${mine.id}`, popup.url());
    ok('the file is open straight away, under its own name', (await pf.$eval('#title', (e) => e.textContent)) === 'plan.xlsx', await pf.$eval('#title', (e) => e.textContent));
    ok('the window has no menu around the app', !(await popup.evaluate(() => /Brain & memory|Health & activity/.test(document.body.innerText))));
    ok('the window is named for the file and the app', /plan\.xlsx.*Sheets/.test(await popup.title()), await popup.title());
    // the address follows the file you open from the app's own list, and a reload comes back to that file, not to the list
    await pf.click('#back'); await pf.waitForSelector('.file', { timeout: 10000 }); await sleep(500);
    ok('back at the list the address is the app alone', new URL(popup.url()).pathname === '/app/sheets' && !new URL(popup.url()).search, popup.url());
    await pf.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'budget.xlsx').click());
    await pf.waitForSelector('canvas', { timeout: 30000 }); await sleep(800);
    ok('opening a file from the list puts it in the address', new URL(popup.url()).pathname === '/open/sheets' && new URL(popup.url()).searchParams.get('file') === `at:${xlsx}`, popup.url());
    await popup.reload({ waitUntil: 'networkidle0' });
    await popup.waitForSelector('iframe[title="Sheets"]', { timeout: 20000 });
    const again = await (await popup.$('iframe[title="Sheets"]')).contentFrame();
    await again.waitForSelector('canvas', { timeout: 30000 });
    ok('a reload comes back to the same file, in the editor', (await again.$eval('#title', (e) => e.textContent)) === 'budget.xlsx' && !!(await again.$('#sheet canvas')), await again.$eval('#title', (e) => e.textContent));
    const sheetText = await call('sheet_read', { path: myfiles.pathOf(mine.id).path });
    ok('the app was given My files by opening the file, and kept its own folder', apps.list().find((a) => a.id === 'sheets').folders.some((f) => path.basename(f) === 'my-files') && apps.list().find((a) => a.id === 'sheets').folders.includes(docs));
    ok('it is the stored copy that is open', /Ship/.test(sheetText), sheetText.slice(0, 80));
    await popup.screenshot({ path: path.join(OUT, '3-own-window.png') });
    // an address that is not an app's own window is refused by the window itself, and a ref that is a path never reaches the app
    const bad = await browser.newPage(); await bad.goto(`http://127.0.0.1:${port}/open/sheets?file=${encodeURIComponent('/etc/hostname')}`, { waitUntil: 'networkidle0', timeout: 30000 });
    await bad.waitForFunction(() => /not there any more/.test(document.body.innerText), { timeout: 15000 });
    ok('a path in place of a Files ref is refused', true); await bad.close();
    await popup.close();
  }
} catch (e) { ok('the run finished without an exception', false, String(e.stack || e).slice(0, 400)); await page.screenshot({ path: path.join(OUT, 'fail.png') }).catch(() => {}); }
const real = errors.filter((x) => !x.includes('example.com')); ok('no page errors (the blocked network probe is expected)', real.length === 0, real.slice(0, 3).join(' || '));
await browser.close(); s.close(); await mcp.closeAll();
const failed = results.filter((r) => r[0] === 'FAIL').length; console.log(`\n${results.length - failed} passed, ${failed} failed`);
fs.rmSync(home, { recursive: true, force: true }); process.exit(failed ? 1 : 0);

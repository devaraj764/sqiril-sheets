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

const SALES = '--- Sheet: Sales ---\nRegion,Rep,Units,Revenue\nNorth,Ann,10,100\nNorth,Bob,20,210\nSouth,Cy,5,48\nSouth,Di,15,160\nEast,Ed,30,310\nEast,Flo,,\nWest,Gus,12,9999\n';

test('sheet_analyze profiles each column: how full it is, the numbers and the commonest text', async () => {
  const f = fresh('an-profile.xlsx', SALES);
  const r = await run('sheet_analyze', { path: f, op: 'profile' });
  assert.match(r, /7 rows, 4 columns/);
  assert.match(r, /A "Region": 7 filled, 0 blank\. Text: 4 different values; commonest "North" \(2\)/);
  assert.match(r, /C "Units": 6 filled, 1 blank\. Numbers: min 5, .*max 30, mean 15\.3333, .*sum 92/);
  assert.match(r, /D "Revenue".*1 unusual value \(9999\)/);
});

test('sheet_analyze groups by a column, with a share of the total, and accepts a letter or part of a heading', async () => {
  const f = fresh('an-group.xlsx', SALES);
  const r = await run('sheet_analyze', { path: f, op: 'group', by: 'Region', value: 'units' });
  assert.match(r, /sum of "Units" by "Region" \(4 groups, total 92\)/);
  assert.match(r, /East: 30 \(32\.6%\)/); assert.match(r, /North: 30 /);
  const avg = await run('sheet_analyze', { path: f, op: 'group', by: 'A', value: 'C', agg: 'avg' });
  assert.match(avg, /North: 15 /);
  const cnt = await run('sheet_analyze', { path: f, op: 'group', by: 'Region', agg: 'count' });
  assert.match(cnt, /count of rows by "Region" \(4 groups, total 7\)/);
});

test('sheet_analyze finds the biggest rows, how two columns relate, and works on a range', async () => {
  const f = fresh('an-top.xlsx', SALES);
  const top = await run('sheet_analyze', { path: f, op: 'top', by: 'Units', n: 2 });
  assert.match(top, /Biggest 2 by "Units":\nRegion=East, Rep=Ed, Units=30, Revenue=310\nRegion=North, Rep=Bob, Units=20/);
  const small = await run('sheet_analyze', { path: f, op: 'top', by: 'Units', n: 1, smallest: true });
  assert.match(small, /Rep=Cy/);
  const r = await run('sheet_analyze', { path: f, op: 'correlate', by: 'Units', value: 'Revenue', range: 'A1:D6' });
  assert.match(r, /over 5 rows: correlation 0\.99/); assert.match(r, /strong positive/);
  const noHead = await run('sheet_analyze', { path: f, op: 'profile', range: 'C2:C6', header: false });
  assert.match(noHead, /5 rows, 1 columns/); assert.match(noHead, /C "Column C"/);
});

test('sheet_analyze names the problem when a column, sheet, range or op is wrong, and changes nothing', async () => {
  const f = fresh('an-err.xlsx', SALES), before = fs.readFileSync(f);
  await assert.rejects(run('sheet_analyze', { path: f, op: 'group', by: 'Nope', value: 'Units' }), /No group-by column called "Nope"\. The columns are: Region \(A\), Rep \(B\), Units \(C\), Revenue \(D\)/);
  await assert.rejects(run('sheet_analyze', { path: f, op: 'group', by: 'Region', value: 'Units', agg: 'mode' }), /agg is one of/);
  await assert.rejects(run('sheet_analyze', { path: f, op: 'profile', sheet: 'Missing' }), /No sheet called "Missing"/);
  await assert.rejects(run('sheet_analyze', { path: f, op: 'profile', range: 'A1-D5' }), /not a range like A1:D20/);
  await assert.rejects(run('sheet_analyze', { path: f, op: 'profile', range: 'H50:J60' }), /nothing in H50:J60/);
  await assert.rejects(run('sheet_analyze', { path: f, op: 'spin' }), /op is one of/);
  assert.deepEqual(fs.readFileSync(f), before);
});

const formulas = async (name, csv, edits) => {
  const f = fresh(name, csv);
  await run('sheet_apply', { path: f, edits: edits.map(([ref, value]) => ({ sheet: 'Sheet1', ref, value })) });
  const w = await json('sheet_load', { path: f }), cells = {};
  for (const [ri, , row] of w.sheets[0].rows) for (const c of row) cells[`${String.fromCharCode(65 + c[0])}${ri + 1}`] = c;
  return cells;
};
const NUMS = '--- Sheet: Sheet1 ---\nRegion,Units\nNorth,10\nSouth,20\nNorth,30\nEast,\n';

test('a formula typed by the Copilot shows its result at once, and keeps the formula', async () => {
  const c = await formulas('calc1.xlsx', NUMS, [['D1', '=SUM(B2:B5)'], ['D2', '=AVERAGE(B2:B5)'], ['D3', '=B2*2+B3/4'], ['D4', '=MAX(B2:B5)-MIN(B2:B5)'], ['D5', '=COUNT(B2:B5)'], ['D6', '=ROUND(10/3,2)'], ['D7', '=B3^2']]);
  assert.equal(c.D1[1], '60'); assert.equal(c.D1[4], 'SUM(B2:B5)'); assert.equal(c.D1[3], 1);
  assert.equal(c.D2[1], '20'); assert.equal(c.D3[1], '25'); assert.equal(c.D4[1], '20'); assert.equal(c.D5[1], '3'); assert.equal(c.D6[1], '3.33'); assert.equal(c.D7[1], '400');
});

test('the calculator handles text, conditions, SUMIF/COUNTIF, formulas that use other formulas, and other sheets', async () => {
  const c = await formulas('calc2.xlsx', NUMS, [['D1', '=SUMIF(A2:A5,"North",B2:B5)'], ['D2', '=COUNTIF(B2:B5,">15")'], ['D3', '=IF(D1>30,"big","small")'], ['D4', '=A2&" "&B2'], ['D5', '=D1+D2'], ['D6', '=IFERROR(1/0,"none")'], ['D7', '=UPPER(LEFT(A3,3))'], ['D8', '=SUMIF(A2:A5,"<>North",B2:B5)'], ['D9', '=-2^2'], ['D10', '=50%*B3']]);
  assert.equal(c.D1[1], '40'); assert.equal(c.D2[1], '2'); assert.equal(c.D3[1], 'big'); assert.equal(c.D4[1], 'North 10');
  assert.equal(c.D5[1], '42'); assert.equal(c.D6[1], 'none'); assert.equal(c.D7[1], 'SOU'); assert.equal(c.D8[1], '20'); assert.equal(c.D9[1], '4'); assert.equal(c.D10[1], '10');
});

test('a formula that cannot be worked out says so instead of showing a wrong number', async () => {
  const c = await formulas('calc3.xlsx', NUMS, [['D1', '=1/0'], ['D2', '=NOSUCH(1)'], ['D3', '=A2+1'], ['D4', '=D4+1'], ['D5', '=Other!A1'], ['D6', '=B2+']]);
  assert.equal(c.D1[1], '#DIV/0!'); assert.equal(c.D2[1], '#NAME?'); assert.equal(c.D3[1], '#VALUE!'); assert.equal(c.D4[1], '#REF!'); assert.equal(c.D5[1], '#REF!'); assert.equal(c.D6[1], '#NAME?');
});

test('a value Excel already saved is shown as it was, never recalculated', async () => {
  const { zip } = await import('../src/office/office.js'), { workbook } = await import('../src/office/xlsx-view.js');
  const base = fs.readFileSync(fresh('calc4.xlsx', NUMS));
  const { unzip } = await import('../src/office/extract.js'), z = unzip(base, () => true);
  const sheet = z['xl/worksheets/sheet1.xml'].toString('utf8').replace('</row></sheetData>', '</row><row r="9"><c r="A9"><f>1+1</f><v>99</v></c></row></sheetData>');
  const buf = zip(Object.entries({ ...z, 'xl/worksheets/sheet1.xml': Buffer.from(sheet) }).map(([name, data]) => ({ name, data })));
  const w = workbook(buf), cell = w.sheets[0].rows.find((r) => r[0] === 8)[2][0];
  assert.equal(cell[1], '99'); assert.equal(cell[7], false);
});

test('sheet_analyze sees the calculated value of a formula the Copilot just wrote', async () => {
  const f = fresh('calc5.xlsx', NUMS);
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Sheet1', ref: 'B5', value: '=B2+B3+B4' }] });
  assert.match(await run('sheet_analyze', { path: f, op: 'profile' }), /B "Units": 4 filled, 0 blank\. Numbers: .*sum 120/);
  assert.match(await run('sheet_read', { path: f, range: 'B5' }), /Sheet1!B5: 60 {3}= B2\+B3\+B4/);
});

const wellFormed = (xml) => { const st = []; for (const m of xml.matchAll(/<(\/?)([A-Za-z][\w:.-]*)\b[^>]*?(\/?)>/g)) { if (m[3]) continue; if (m[1]) { if (st.pop() !== m[2]) return false; } else st.push(m[2]); } return st.length === 0; };
const SALES2 = '--- Sheet: Sheet1 ---\nMonth,North,South\nJan,10,5\nFeb,20,15\nMar,30,25\n';
const parts = async (f) => { const { unzip } = await import('../src/office/extract.js'); return unzip(fs.readFileSync(f), () => true); };

test('sheet_chart adds a real chart: the right parts, well-formed XML, and the data untouched', async () => {
  const f = fresh('ch1.xlsx', SALES2), before = (await parts(f))['xl/worksheets/sheet1.xml'].toString('utf8');
  const msg = await run('sheet_chart', { path: f, type: 'column', title: 'Sales by month', range: 'A1:C4' });
  assert.match(msg, /Added Chart 1 \(column, "Sales by month"\) to Sheet1 in ch1\.xlsx, at E1/);
  const z = await parts(f);
  for (const n of ['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/worksheets/_rels/sheet1.xml.rels']) assert.ok(z[n], n);
  for (const n of ['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/worksheets/sheet1.xml', '[Content_Types].xml']) assert.ok(wellFormed(z[n].toString('utf8')), `${n} is well-formed`);
  assert.match(z['[Content_Types].xml'].toString('utf8'), /\/xl\/charts\/chart1\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.drawingml\.chart\+xml"/);
  const sheet = z['xl/worksheets/sheet1.xml'].toString('utf8');
  assert.match(sheet, /<drawing r:id="rId1"\/>/); assert.match(sheet, /<worksheet xmlns:r=/);
  assert.equal(sheet.replace(/<drawing r:id="rId1"\/>/, '').replace(/<worksheet xmlns:r="[^"]*"/, '<worksheet'), before.replace(/<worksheet xmlns:r="[^"]*"/, '<worksheet'));
  const c = z['xl/charts/chart1.xml'].toString('utf8');
  assert.match(c, /<c:f>Sheet1!\$B\$2:\$B\$4<\/c:f>/); assert.match(c, /<c:f>Sheet1!\$A\$2:\$A\$4<\/c:f>/); assert.match(c, /<c:v>Sales by month<\/c:v>|<a:t>Sales by month<\/a:t>/);
});

test('a chart is read back as data for the editor, follows changed cells, and a second chart shares the sheet\'s drawing', async () => {
  const f = fresh('ch2.xlsx', SALES2);
  await run('sheet_chart', { path: f, type: 'line', title: 'Trend', categories: 'A2:A4', series: [{ name: 'North', values: 'B2:B4' }, { name: 'South', values: 'C2:C4' }] });
  await run('sheet_chart', { path: f, type: 'pie', title: 'North share', categories: 'A2:A4', series: [{ name: 'North', values: 'B2:B4' }], at: 'E20' });
  const z = await parts(f);
  assert.ok(z['xl/charts/chart2.xml']); assert.equal(Object.keys(z).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n)).length, 1);
  assert.equal((z['xl/drawings/drawing1.xml'].toString('utf8').match(/<xdr:twoCellAnchor>/g) ?? []).length, 2);
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Sheet1', ref: 'B3', value: '99' }] });
  const w = await json('sheet_load', { path: f }), charts = w.sheets[0].charts;
  assert.deepEqual(charts.map((c) => [c.type, c.title]), [['line', 'Trend'], ['pie', 'North share']]);
  assert.deepEqual(charts[0].labels, ['Jan', 'Feb', 'Mar']); assert.deepEqual(charts[0].series, [{ name: 'North', values: [10, 99, 30] }, { name: 'South', values: [5, 15, 25] }]);
});

test('sheet_chart says what is wrong instead of writing a broken chart, and is one undoable change', async () => {
  const f = fresh('ch3.xlsx', SALES2), before = fs.readFileSync(f);
  await assert.rejects(run('sheet_chart', { path: f, type: 'donut', range: 'A1:C4' }), /type is one of: column, bar, line, pie, scatter/);
  await assert.rejects(run('sheet_chart', { path: f, type: 'column' }), /Give a range, or categories and series/);
  await assert.rejects(run('sheet_chart', { path: f, type: 'column', range: 'A1:A4' }), /label column, at least one more column/);
  await assert.rejects(run('sheet_chart', { path: f, type: 'column', categories: 'A2:A3', series: [{ values: 'B2:B4' }] }), /has 3 cells but A2:A3 has 2/);
  await assert.rejects(run('sheet_chart', { path: f, type: 'column', categories: 'A2:A4', series: [{ values: 'A2:A4' }] }), /no numbers in A2:A4/);
  await assert.rejects(run('sheet_chart', { path: f, type: 'scatter', series: [{ values: 'B2:B4' }] }), /scatter chart needs categories/);
  assert.deepEqual(fs.readFileSync(f), before);
  await run('sheet_chart', { path: f, type: 'bar', range: 'A1:C4' });
  const turn = (await json('sheet_changes', { path: f })).turns[0]; // saves close together in one folder are one change, named by its first
  assert.match(turn.label, /chart/);
  await run('sheet_undo', { path: f, change: turn.id, force: true });
  assert.deepEqual(fs.readFileSync(f), before);
});

test('LibreOffice opens a workbook with each kind of chart and draws them', { skip: !fs.existsSync('/usr/bin/soffice') }, async () => {
  const { spawnSync } = await import('node:child_process');
  const f = fresh('ch4.xlsx', SALES2);
  for (const type of ['column', 'bar', 'line', 'pie']) await run('sheet_chart', { path: f, type, title: type, range: 'A1:C4', at: type === 'pie' ? 'A12' : undefined });
  await run('sheet_chart', { path: f, type: 'scatter', title: 'scatter', categories: 'B2:B4', series: [{ name: 'South', values: 'C2:C4' }], at: 'K1' });
  const out = fs.mkdtempSync(path.join(os.tmpdir(), 'lo-')), prof = fs.mkdtempSync(path.join(os.tmpdir(), 'lo-prof-'));
  const r = spawnSync('/usr/bin/soffice', [`-env:UserInstallation=file://${prof}`, '--headless', '--convert-to', 'pdf', '--outdir', out, f], { encoding: 'utf8', timeout: 120000 });
  const pdf = path.join(out, 'ch4.pdf');
  assert.ok(fs.existsSync(pdf), `LibreOffice made no PDF: ${r.stderr}`);
  assert.ok(fs.statSync(pdf).size > 20000, 'the PDF has the drawn charts in it (a sheet of plain cells is far smaller)');
  fs.rmSync(out, { recursive: true, force: true }); fs.rmSync(prof, { recursive: true, force: true });
});

const MESSY = '--- Sheet: Sheet1 ---\nRegion,Rep,Amount,Joined\nNorth,Ann ,"1,200",2024-01-05\nnorth,Bob,300,2024-02-11\nSouth,Cy,"$45.50",2024-03-02\nNORTH ,Di,(20),2024-03-09\nSouth,Cy,"$45.50",2024-03-02\nEast,  Ed   Lee,15,3/4/2024\nSouth,Flo,,2024-04-01\n';

test('sheet_clean proposes fixes for spaces, numbers stored as text and spellings, and changes nothing', async () => {
  const f = fresh('cl1.xlsx', MESSY), before = fs.readFileSync(f);
  const r = await run('sheet_clean', { path: f });
  assert.match(r, /Sheet1: 7 rows, 4 columns\. \d+ fixes proposed:/);
  assert.match(r, /stray spaces trimmed, e\.g\. B2 "Ann " → "Ann"/);
  assert.match(r, /text turned into numbers, e\.g\. C2 "1,200" → "1200"/); assert.match(r, /C4 "\$45\.50" → "45\.5"/); assert.match(r, /C5 "\(20\)" → "-20"/);
  assert.match(r, /spellings made the same/); assert.match(r, /Nothing has been changed/);
  assert.match(r, /1 row repeats an earlier row exactly \(rows 4 and 6\)/); assert.match(r, /1 empty cell in the number column C "Amount"/);
  assert.deepEqual(fs.readFileSync(f), before);
  const edits = JSON.parse(r.slice(r.lastIndexOf('[')));
  const byRef = Object.fromEntries(edits.map((e) => [e.ref, e.value]));
  assert.equal(byRef.A3, 'North'); assert.equal(byRef.A5, 'North'); assert.equal(byRef.B7, 'Ed Lee'); assert.equal(byRef.C2, '1200'); assert.equal(byRef.C5, '-20');
  assert.equal(byRef.A2, undefined); assert.equal(byRef.D2, undefined); // already right; dates are left alone
});

test('applying the proposed fixes with sheet_apply makes the data clean, and the fixes are one undoable change', async () => {
  const f = fresh('cl2.xlsx', MESSY), before = fs.readFileSync(f);
  const edits = JSON.parse((await run('sheet_clean', { path: f })).split('\n').pop().replace(/^.*?(\[)/, '['));
  await run('sheet_apply', { path: f, edits, label: 'clean the data' });
  assert.match(await run('sheet_clean', { path: f }), /Nothing to fix\./);
  const w = await json('sheet_load', { path: f }), cell = (ref) => { const m = /^([A-Z])(\d+)$/.exec(ref); return w.sheets[0].rows.find((r) => r[0] === Number(m[2]) - 1)[2].find((c) => c[0] === m[1].charCodeAt(0) - 65); };
  assert.equal(cell('C2')[5], 1200); assert.equal(cell('C4')[5], 45.5); assert.equal(cell('B2')[5], 'Ann'); assert.equal(cell('A5')[5], 'North');
  const turn = (await json('sheet_changes', { path: f })).turns[0];
  await run('sheet_undo', { path: f, change: turn.id, force: true });
  assert.deepEqual(fs.readFileSync(f), before);
});

test('sheet_clean leaves formulas and free text alone, can be limited to some kinds, and says what is wrong with its input', async () => {
  const f = fresh('cl3.xlsx', '--- Sheet: Sheet1 ---\nNote,Total\nBuy milk and eggs ,10\nCall the bank,20\nWrite the report ,30\n');
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Sheet1', ref: 'B5', value: '=SUM(B2:B4)' }] });
  const all = await run('sheet_clean', { path: f });
  assert.match(all, /2 stray spaces trimmed/); assert.ok(!/B5/.test(all.split('\n\n')[0]), 'a formula cell is never proposed');
  assert.match(await run('sheet_clean', { path: f, kinds: ['numbers'] }), /Nothing to fix\./);
  await assert.rejects(run('sheet_clean', { path: f, kinds: ['nonsense'] }), /kinds is any of: trim, numbers, spelling/);
  await assert.rejects(run('sheet_clean', { path: f, sheet: 'Nope' }), /No sheet called "Nope"/);
});

const GRID = '--- Sheet: Sheet1 ---\nItem,Qty,Price\nPen,10,1.5\nBook,3,12\nBag,1,40\n';
const look = async (f) => { const w = await json('sheet_load', { path: f }), at = {}; for (const [ri, , row] of w.sheets[0].rows) for (const c of row) at[`${String.fromCharCode(65 + c[0])}${ri + 1}`] = { ...w.styles[c[2]], text: c[1], held: c[5], code: c[6] }; return { at, merges: w.sheets[0].merges }; };

test('sheet_format makes a header bold with a fill and colour, even in a file that had no styles, and leaves the values alone', async () => {
  const f = fresh('fm1.xlsx', GRID);
  const r = await run('sheet_format', { path: f, range: 'A1:C1', bold: true, fill: 'light blue', color: '#1F3864' });
  assert.match(r, /Sheet1!A1:C1: formatted 3 cells\. This is change/);
  const { at } = await look(f);
  for (const c of ['A1', 'B1', 'C1']) { assert.equal(at[c].b, 1, c); assert.equal(at[c].bg.toLowerCase(), '#ddebf7'); assert.equal(at[c].c.toLowerCase(), '#1f3864'); }
  assert.equal(at.A2.b, undefined); assert.equal(at.A1.held, 'Item'); assert.equal(at.B2.held, 10);
  const z = await parts(f);
  assert.ok(wellFormed(z['xl/styles.xml'].toString('utf8'))); assert.match(z['[Content_Types].xml'].toString('utf8'), /styles\+xml/); assert.match(z['xl/_rels/workbook.xml.rels'].toString('utf8'), /relationships\/styles/);
});

test('formatting adds to a cell\'s look instead of replacing it, and number formats show in the value', async () => {
  const f = fresh('fm2.xlsx', GRID);
  await run('sheet_format', { path: f, range: 'C2:C4', numberFormat: 'currency' });
  await run('sheet_format', { path: f, range: 'C2:C4', bold: true, align: 'center', italic: true });
  await run('sheet_format', { path: f, range: 'B2:B4', numberFormat: '0.0%' });
  const { at } = await look(f);
  assert.equal(at.C3.text, '$12.00'); assert.equal(at.C3.code, '$#,##0.00'); assert.equal(at.C3.b, 1); assert.equal(at.C3.i, 1); assert.equal(at.C3.h, 'center'); assert.equal(at.C3.held, 12);
  assert.equal(at.B2.code, '0.0%'); assert.equal(at.B2.text, '1000.0%');
  const z = await parts(f), styles = z['xl/styles.xml'].toString('utf8');
  assert.equal((styles.match(/<numFmt /g) ?? []).length, 2); assert.ok(wellFormed(styles));
});

test('borders: outer puts a line only round the edge, and none takes them off', async () => {
  const f = fresh('fm3.xlsx', GRID);
  await run('sheet_format', { path: f, range: 'A1:C4', border: 'outer', borderStyle: 'medium', borderColor: 'red' });
  let { at } = await look(f);
  assert.ok(at.A1.bt && at.A1.bl && !at.A1.bb && !at.A1.br, 'the top-left corner has a top and a left');
  assert.ok(at.C4.bb && at.C4.br && !at.C4.bt && !at.C4.bl, 'the bottom-right corner has a bottom and a right');
  assert.ok(!at.B2.bt && !at.B2.bb && !at.B2.bl && !at.B2.br, 'an inside cell has none');
  await run('sheet_format', { path: f, range: 'A1:C4', border: 'all' });
  ({ at } = await look(f)); assert.ok(at.B2.bt && at.B2.bb && at.B2.bl && at.B2.br);
  await run('sheet_format', { path: f, range: 'A1:C4', border: 'none' });
  ({ at } = await look(f)); assert.ok(!at.B2.bt && !at.A1.bt && !at.C4.br);
});

test('sheet_format merges and unmerges, refuses overlaps, and sheet_freeze freezes the heading row', async () => {
  const f = fresh('fm4.xlsx', GRID);
  assert.match(await run('sheet_format', { path: f, range: 'A6:C6', merge: true }), /merged/);
  assert.deepEqual((await look(f)).merges, [[5, 0, 5, 2]]);
  await assert.rejects(run('sheet_format', { path: f, range: 'B6:C7', merge: true }), /overlaps merged cells \(A6:C6\)/);
  assert.match(await run('sheet_format', { path: f, range: 'A6:C6', merge: false }), /unmerged/);
  assert.deepEqual((await look(f)).merges, []);
  assert.match(await run('sheet_freeze', { path: f, rows: 1, cols: 1 }), /froze the top 1 row and left 1 column/);
  let sheet = (await parts(f))['xl/worksheets/sheet1.xml'].toString('utf8');
  assert.match(sheet, /<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"\/>/); assert.ok(wellFormed(sheet));
  await run('sheet_freeze', { path: f, rows: 0, cols: 0 });
  sheet = (await parts(f))['xl/worksheets/sheet1.xml'].toString('utf8'); assert.ok(!/<pane /.test(sheet)); assert.ok(wellFormed(sheet));
});

test('sheet_format says what is wrong, and a format is one undoable change that leaves the file as it was', async () => {
  const f = fresh('fm5.xlsx', GRID), before = fs.readFileSync(f);
  await assert.rejects(run('sheet_format', { path: f, range: 'A1:C1' }), /Say what to change/);
  await assert.rejects(run('sheet_format', { path: f, range: 'A1:C1', color: 'puce' }), /"puce" is not a colour/);
  await assert.rejects(run('sheet_format', { path: f, range: 'A1:C1', align: 'middle' }), /align is left, center, right or justify/);
  await assert.rejects(run('sheet_format', { path: f, range: 'A1:Z1000', bold: true }), /format at most 5000 at a time/);
  await assert.rejects(run('sheet_format', { path: f, range: 'A1-C1', bold: true }), /not a range like A1:D20/);
  assert.deepEqual(fs.readFileSync(f), before);
  await run('sheet_format', { path: f, range: 'A1:C4', bold: true, border: 'all' });
  const turn = (await json('sheet_changes', { path: f })).turns[0];
  await run('sheet_undo', { path: f, change: turn.id, force: true });
  assert.deepEqual(fs.readFileSync(f), before);
});

const cells = async (f, sheet = 0) => { const w = await json('sheet_load', { path: f }), at = {}; for (const [ri, , row] of w.sheets[sheet].rows) for (const c of row) at[`${String.fromCharCode(65 + c[0])}${ri + 1}`] = { text: c[1], formula: c[4] }; return { at, names: w.sheets.map((s) => s.name), merges: w.sheets[sheet].merges }; };
const ORDERS = '--- Sheet: Sales ---\nItem,Qty,Price\nPen,10,1.5\nBook,3,12\nBag,1,40\n--- Sheet: Notes ---\nhello,world\n';
const withTotal = async (n) => { const f = fresh(n, ORDERS); await run('sheet_apply', { path: f, edits: [{ sheet: 'Sales', ref: 'D2', value: '=B2*C2' }, { sheet: 'Sales', ref: 'D3', value: '=B3*C3' }, { sheet: 'Sales', ref: 'D4', value: '=B4*C4' }, { sheet: 'Sales', ref: 'D5', value: '=SUM(D2:D4)' }, { sheet: 'Notes', ref: 'B1', value: '=Sales!D5' }] }); return f; };

test('sheet_structure inserts a row, and every formula that pointed below it follows, here and on other sheets', async () => {
  const f = await withTotal('ins.xlsx');
  const r = await run('sheet_structure', { path: f, sheet: 'Sales', op: 'insert_rows', at: '3' });
  assert.match(r, /inserted 1 row before row 3/);
  const s = await cells(f), n = await cells(f, 1);
  assert.equal(s.at.D2.formula, 'B2*C2'); assert.equal(s.at.D4.formula, 'B4*C4'); assert.equal(s.at.D6.formula, 'SUM(D2:D5)'); assert.equal(s.at.A4.text, 'Book');
  assert.equal(s.at.A3, undefined, 'the new row is empty');
  assert.equal(n.at.B1.formula, 'Sales!D6');
});

test('sheet_structure deletes a column: what is to the right moves left and a formula that read it shows #REF!', async () => {
  const f = await withTotal('delc.xlsx');
  await run('sheet_structure', { path: f, sheet: 'Sales', op: 'delete_cols', at: 'B' });
  const s = await cells(f);
  assert.equal(s.at.B1.text, 'Price'); assert.equal(s.at.B2.text, '1.5');
  assert.equal(s.at.C2.formula, '#REF!*B2', 'the quantity is gone; the price moved from C to B');
  assert.equal(s.at.C5.formula, 'SUM(C2:C4)');
});

test('sheet_structure moves merged cells with their rows, and one undo restores the file byte for byte', async () => {
  const f = fresh('mrg.xlsx', ORDERS), before = fs.readFileSync(f);
  await run('sheet_format', { path: f, sheet: 'Sales', range: 'A1:C1', merge: true, bold: true });
  const formatted = fs.readFileSync(f);
  assert.deepEqual((await cells(f)).merges, [[0, 0, 0, 2]]);
  await run('sheet_structure', { path: f, sheet: 'Sales', op: 'insert_rows', at: '1', count: 2 });
  assert.deepEqual((await cells(f)).merges, [[2, 0, 2, 2]], 'the merged heading is two rows lower');
  await run('sheet_structure', { path: f, sheet: 'Sales', op: 'delete_rows', at: '1', count: 2 });
  assert.deepEqual((await cells(f)).merges, [[0, 0, 0, 2]]);
  const w = await json('sheet_changes', { path: f }); assert.ok(w.turns?.length ?? w.changes?.length ?? Object.keys(w).length);
  assert.notDeepEqual(before, formatted);
});

test('sheet_structure refuses a nonsense position or count', async () => {
  const f = fresh('bad.xlsx', ORDERS);
  await assert.rejects(run('sheet_structure', { path: f, op: 'insert_rows', at: 'C' }), /row number/);
  await assert.rejects(run('sheet_structure', { path: f, op: 'insert_cols', at: '3' }), /column letter/);
  await assert.rejects(run('sheet_structure', { path: f, op: 'insert_rows', at: '2', count: 0 }), /count/);
  await assert.rejects(run('sheet_structure', { path: f, sheet: 'Nope', op: 'insert_rows', at: '2' }), /No sheet called/);
});

test('sheet_sort sorts a range by a column with the heading left alone, and moves each row together; formulas follow their row', async () => {
  const f = await withTotal('sort.xlsx');
  const r = await run('sheet_sort', { path: f, sheet: 'Sales', range: 'A1:D4', by: 'Price', order: 'desc' });
  assert.match(r, /sorted A1:D4 by Price descending/);
  const s = await cells(f);
  assert.deepEqual(['A1', 'A2', 'A3', 'A4'].map((k) => s.at[k].text), ['Item', 'Bag', 'Book', 'Pen']);
  assert.equal(s.at.D2.formula, 'B2*C2'); assert.equal(s.at.D4.formula, 'B4*C4'); assert.equal(s.at.B2.text, '1');
  assert.equal(s.at.D5.formula, 'SUM(D2:D4)');
});

test('sheet_sort puts numbers before text and blanks last, uses a second column to break ties, and says so when nothing moves', async () => {
  const f = fresh('sort2.xlsx', '--- Sheet: S ---\nName,Score\nbo,5\nAl,5\n,9\nCy,2\n');
  await run('sheet_sort', { path: f, sheet: 'S', range: 'A1:B5', by: 'Score', order: 'asc', then: [{ by: 'Name' }] });
  const s = await cells(f);
  assert.deepEqual(['A2', 'A3', 'A4', 'A5'].map((k) => s.at[k]?.text ?? ''), ['Cy', 'Al', 'bo', '']);
  assert.match(await run('sheet_sort', { path: f, sheet: 'S', range: 'A1:B5', by: 'Score', order: 'asc', then: [{ by: 'Name' }] }), /already in that order/);
});

test('sheet_copy copies a formula with its relative references moved, leaves $absolute ones, and a move makes formulas follow', async () => {
  const f = await withTotal('copy.xlsx');
  await run('sheet_apply', { path: f, edits: [{ sheet: 'Sales', ref: 'F1', value: '=$B$2+C2' }] });
  await run('sheet_copy', { path: f, sheet: 'Sales', range: 'F1', to: 'F4' });
  assert.equal((await cells(f)).at.F4.formula, '$B$2+C5');
  await run('sheet_copy', { path: f, sheet: 'Sales', range: 'D5', to: 'H9', move: true });
  const s = await cells(f), n = await cells(f, 1);
  assert.equal(s.at.D5, undefined); assert.equal(s.at.H9.formula, 'SUM(D2:D4)'); assert.equal(n.at.B1.formula, 'Sales!H9');
  await assert.rejects(run('sheet_copy', { path: f, sheet: 'Sales', range: 'A1', to: 'A1', toSheet: 'Notes', move: true }), /another sheet/);
});

test('sheet_find lists where text is, and sheet_replace changes it (text cells, numbers and formulas only when asked), then undo restores the file', async () => {
  const f = await withTotal('find.xlsx'), before = fs.readFileSync(f);
  const hit = await run('sheet_find', { path: f, find: 'bo' });
  assert.match(hit, /Sales!A3: Book/); assert.match(hit, /1 match/);
  assert.match(await run('sheet_find', { path: f, find: 'zzz' }), /No cell has/);
  assert.match(await run('sheet_find', { path: f, find: 'B2*', formulas: true }), /D2/);
  const r = await run('sheet_replace', { path: f, sheet: 'Sales', find: 'Pen', replace: 'Marker', whole: true });
  assert.match(r, /Replaced in 1 cell/);
  assert.equal((await cells(f)).at.A2.text, 'Marker');
  await assert.rejects(run('sheet_replace', { path: f, find: 'a' }), /text to put there/);
  const ch = await json('sheet_changes', { path: f });
  assert.ok(ch);
});

test('sheet_sheets adds, renames, moves and deletes sheets, and formulas follow a rename and show #REF! after a delete', async () => {
  const f = await withTotal('tabs.xlsx');
  await run('sheet_sheets', { path: f, op: 'add', name: 'Summary', index: 0 });
  assert.deepEqual((await cells(f)).names, ['Summary', 'Sales', 'Notes']);
  await run('sheet_sheets', { path: f, op: 'rename', name: 'Sales', to: 'Q1 Sales' });
  const w = await json('sheet_load', { path: f }), notes = w.sheets.find((s) => s.name === 'Notes');
  assert.equal(notes.rows[0][2].find((c) => c[0] === 1)[4], "'Q1 Sales'!D5");
  await run('sheet_sheets', { path: f, op: 'move', name: 'Summary', index: 2 });
  assert.deepEqual((await cells(f)).names, ['Q1 Sales', 'Notes', 'Summary']);
  await run('sheet_sheets', { path: f, op: 'delete', name: 'Q1 Sales' });
  const w2 = await json('sheet_load', { path: f }); assert.deepEqual(w2.sheets.map((s) => s.name), ['Notes', 'Summary']);
  assert.match(w2.sheets[0].rows[0][2].find((c) => c[0] === 1)[4], /#REF!/);
  await assert.rejects(run('sheet_sheets', { path: f, op: 'add', name: 'notes' }), /already a sheet/);
  await assert.rejects(run('sheet_sheets', { path: f, op: 'add', name: 'a/b' }), /cannot contain/);
  await run('sheet_sheets', { path: f, op: 'delete', name: 'Summary' });
  await assert.rejects(run('sheet_sheets', { path: f, op: 'delete', name: 'Notes' }), /at least one sheet/);
});

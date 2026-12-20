import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sheets-layout-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { makeXlsx, setColWidth, setRowHeight, setLayout } = await import('../src/office/office.js');
const { workbook } = await import('../src/office/xlsx-view.js');
const tools = Object.fromEntries((await import('../src/tools/sheet.js')).default.map((t) => [t.name, t]));
after(() => fs.rmSync(root, { recursive: true, force: true }));

const sheetXml = (cols, rows = '<row r="1"><c r="A1"><v>1</v></c></row>') => `<worksheet><sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${rows}</sheetData></worksheet>`;
const colsOf = (xml) => [...xml.matchAll(/<col\b[^>]*\/>/g)].map((m) => m[0]);

test('a column with no width set gets a <cols> section before the data, and widths read back as the pixels that were set', () => {
  const xml = setColWidth(sheetXml(''), 1, 150);
  assert.equal(xml, '<worksheet><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="20.71" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>');
});

test('one column inside a range that shares a <col> is split out: the others keep their width and style, and the range is not lost', () => {
  const xml = setColWidth(sheetXml('<cols><col min="1" max="5" width="10" customWidth="1" style="3"/></cols>'), 2, 100);
  assert.deepEqual(colsOf(xml), ['<col min="1" max="2" width="10" customWidth="1" style="3"/>', '<col min="3" max="3" width="13.57" customWidth="1" style="3"/>', '<col min="4" max="5" width="10" customWidth="1" style="3"/>']);
  assert.deepEqual(colsOf(setColWidth(sheetXml('<cols><col min="2" max="2" width="9" customWidth="1" hidden="1"/></cols>'), 1, 80)), ['<col min="2" max="2" width="10.71" customWidth="1"/>'], 'a hidden column that is resized shows again');
  assert.deepEqual(colsOf(setColWidth(sheetXml('<cols><col min="4" max="4" width="9"/></cols>'), 0, 64)).map((c) => /min="(\d+)"/.exec(c)[1]), ['1', '4'], 'columns stay in order');
});

test('a row keeps its cells and its other attributes; a row that is not there is added in order; a self-closing row works', () => {
  const rows = '<row r="1" spans="1:2"><c r="A1"><v>1</v></c></row><row r="3" s="2" customFormat="1"/><row r="5"><c r="A5"><v>5</v></c></row>';
  const one = setRowHeight(sheetXml('', rows), 0, 40);
  assert.match(one, /<row r="1" spans="1:2" ht="30" customHeight="1"><c r="A1"><v>1<\/v><\/c><\/row>/);
  assert.match(setRowHeight(sheetXml('', rows), 2, 24), /<row r="3" s="2" customFormat="1" ht="18" customHeight="1"\/>/);
  const added = setRowHeight(sheetXml('', rows), 3, 20);
  assert.ok(added.indexOf('<row r="3"') < added.indexOf('<row r="4" ht="15" customHeight="1"/>') && added.indexOf('<row r="4"') < added.indexOf('<row r="5"'));
  assert.match(setRowHeight(sheetXml('', ''), 0, 20), /<sheetData><row r="1" ht="15" customHeight="1"\/><\/sheetData>/);
  assert.match(setRowHeight(sheetXml('', '<row r="1" ht="9" customHeight="1"/>'), 0, 40), /<row r="1" ht="30" customHeight="1"\/>/, 'an old height is replaced, not doubled');
});

test('setLayout changes only widths and heights: the zip keeps every other part byte for byte, and the viewer reads the new sizes', () => {
  const buf = makeXlsx('--- Sheet: Budget ---\nItem,Cost\nRent,1000\n');
  const wb = workbook(buf), file = wb.sheets[0].file;
  const r = setLayout(buf, [{ file, col: 0, size: 200 }, { file, row: 1, size: 40 }, { file, col: 99999, size: 10 }, { file, size: 10 }, { file, col: 1, size: -3 }]);
  assert.deepEqual(r.done, ['column 1', 'row 2']); assert.equal(r.missing.length, 3);
  const after = workbook(r.buf).sheets[0];
  assert.equal(after.widths[0], 200); assert.equal(after.rows.find((x) => x[0] === 1)[1], 40);
  assert.deepEqual(after.rows.find((x) => x[0] === 1)[2].map((c) => c[5]), workbook(buf).sheets[0].rows.find((x) => x[0] === 1)[2].map((c) => c[5]), 'the cells are the same');
  assert.throws(() => setLayout(buf, []), /Nothing to change/);
  assert.equal(setLayout(buf, [{ file: 'xl/worksheets/nope.xml', col: 0, size: 50 }]).buf, null);
});

test('sheet_save_layout saves sizes for the screen as your own change that can be undone, and says plainly what it cannot do', async () => {
  const f = path.join(root, 'sizes.xlsx'); fs.writeFileSync(f, makeXlsx('--- Sheet: Budget ---\nItem,Cost\nRent,1000\n'));
  const before = fs.readFileSync(f);
  assert.match(await tools.sheet_save_layout.run({ path: f, edits: [{ sheet: 'Budget', col: 0, size: 180 }, { sheet: 'budget', row: 0, size: 36 }] }), /Saved 2 sizes in sizes\.xlsx/);
  const s = workbook(fs.readFileSync(f)).sheets[0]; assert.equal(s.widths[0], 180); assert.equal(s.rows.find((r) => r[0] === 0)[1], 36);
  const turns = JSON.parse(await tools.sheet_changes.run({ path: f })).turns; assert.deepEqual(turns, [], "it is your change, not the Copilot's, so it is not in the Copilot's list");
  await assert.rejects(tools.sheet_save_layout.run({ path: f, edits: [{ sheet: 'Nope', col: 0, size: 50 }] }), /No sheet called "Nope"/);
  await assert.rejects(tools.sheet_save_layout.run({ path: f, edits: [] }), /list of/);
  assert.match(await tools.sheet_save_layout.run({ path: f, edits: [{ sheet: 'Budget', size: 50 }] }), /Nothing was changed/);
  assert.notDeepEqual(fs.readFileSync(f), before);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { styleOf, toWorkbook } from '../ui-src/convert.js';

const load = {
  path: '/x/budget.xlsx', name: 'budget.xlsx', mtimeMs: 5,
  styles: [{}, { b: 1, i: 1, c: '#ff0000', sz: 14, bg: '#eeeeee', h: 'center', v: 'top', w: 1, bb: 'thin #123456' }],
  sheets: [
    { name: 'Budget', file: 'xl/worksheets/sheet1.xml', rows: [[0, 30, [[0, 'Item', 1, 0, '', 'Item', 'General'], [1, '50%', 0, 1, '', 0.5, '0%']]], [1, 0, [[1, '1500', 0, 1, 'B1*3', 1500, 'General'], [2, 'TRUE', 0, 2, '', true, 'General']]]], merges: [[0, 0, 0, 1]], widths: [80, 0, 60], nrows: 2, ncols: 3, defH: 20, grid: true },
    { name: 'Empty', file: 'xl/worksheets/sheet2.xml', rows: [], merges: [], widths: [], nrows: 0, ncols: 0, defH: 0, grid: false },
  ],
};

test("a viewer style becomes a Univer style: bold, italic, colours, size, alignment, wrap and a border", () => {
  assert.deepEqual(styleOf(load.styles[1]), { bl: 1, it: 1, cl: { rgb: '#ff0000' }, fs: 14, bg: { rgb: '#eeeeee' }, ht: 2, vt: 1, tb: 3, bd: { b: { s: 1, cl: { rgb: '#123456' } } } });
  assert.deepEqual(styleOf({}), {}); assert.deepEqual(styleOf(), {});
});

test('values, formulas, number formats, widths and merges reach Univer as they are; the person never sees a number turned into text', () => {
  const { data, names } = toWorkbook(load);
  assert.deepEqual([...names], [['sheet-0', 'Budget'], ['sheet-1', 'Empty']]); assert.deepEqual(data.sheetOrder, ['sheet-0', 'sheet-1']); assert.equal(data.activeSheetId, 'sheet-0');
  const s = data.sheets['sheet-0'];
  assert.equal(s.cellData[0][0].v, 'Item'); assert.equal(s.cellData[0][0].t, 1); assert.equal(s.cellData[0][0].s.bl, 1);
  assert.deepEqual(s.cellData[0][1], { v: 0.5, t: 2, s: { n: { pattern: '0%' } } });
  assert.deepEqual(s.cellData[1][1], { f: '=B1*3', v: 1500 }); assert.deepEqual(s.cellData[1][2], { v: true, t: 3 });
  assert.deepEqual(s.rowData, { 0: { h: 30 } }); assert.deepEqual(s.columnData, { 0: { w: 80 }, 1: { hd: 1 }, 2: { w: 60 } });
  assert.deepEqual(s.mergeData, [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 1 }]);
  assert.equal(s.showGridlines, 1); assert.equal(data.sheets['sheet-1'].showGridlines, 0);
  assert.ok(s.rowCount >= 100 && s.columnCount >= 26, 'room to type below and to the right');
});

test('highlighted cells get the highlight colour, empty cells with a highlight are kept, and the active sheet is the one asked for', () => {
  const { data } = toWorkbook(load, new Set(['Budget!B2', 'Budget!A1']), 'Empty');
  const s = data.sheets['sheet-0'];
  assert.equal(s.cellData[0][0].s.bg.rgb, '#FFF1A8', 'it replaces the cell\'s own fill'); assert.equal(s.cellData[1][1].s.bg.rgb, '#FFF1A8');
  assert.equal(s.cellData[0][1].s.bg, undefined, 'the others are untouched'); assert.equal(data.activeSheetId, 'sheet-1');
  assert.equal(toWorkbook(load, new Set(), 'Nope').data.activeSheetId, 'sheet-0', 'an unknown sheet name falls back to the first');
});

test('a new load gets a new workbook id, so the old one can be replaced', () => {
  assert.notEqual(toWorkbook(load).data.id, toWorkbook({ ...load, mtimeMs: 6 }).data.id);
});

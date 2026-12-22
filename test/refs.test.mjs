import test from 'node:test';
import assert from 'node:assert/strict';
import { parts, translate, restructure, moved, renamed, deletedSheet } from '../src/office/refs.js';

const ins = (axis, at, count = 1) => ({ axis, at, count, kind: 'insert' }), del = (axis, at, count = 1) => ({ axis, at, count, kind: 'delete' });
const rs = (f, op, home = 'S', target = 'S') => restructure(f, home, target, op);

test('parts finds cells, ranges, whole columns and rows, sheet names, and leaves strings and function names alone', () => {
  const refs = (f) => parts(f).filter((p) => p.ref).map((p) => p.raw);
  assert.deepEqual(refs('SUM(A1:B2)+C3'), ['A1:B2', 'C3']);
  assert.deepEqual(refs('Sheet2!A1+\'My Sheet\'!$B$2:C4'), ['Sheet2!A1', "'My Sheet'!$B$2:C4"]);
  assert.deepEqual(refs('SUM(A:A)+SUM(2:5)'), ['A:A', '2:5']);
  assert.deepEqual(refs('"A1 is text"&B1'), ['B1']);
  assert.deepEqual(refs('LOG10(A1)+ATAN2(B1,C1)'), ['A1', 'B1', 'C1']);
  assert.deepEqual(refs('IF(A1>0,"x""A2""",B1)'), ['A1', 'B1']);
});

test('translate moves relative references and keeps $absolute ones', () => {
  assert.equal(translate('B2*C2', 3, 0), 'B5*C5');
  assert.equal(translate('$B2+B$2+$B$2', 1, 1), '$B3+C$2+$B$2');
  assert.equal(translate('SUM(A1:A3)', 0, 2), 'SUM(C1:C3)');
  assert.equal(translate("Data!A1+'My Sheet'!B2", 1, 0), "Data!A2+'My Sheet'!B3");
  assert.equal(translate('A1', -1, 0), '#REF!');
});

test('inserting rows shifts what is below, grows a range that spans it, and leaves what is above', () => {
  assert.equal(rs('A5+A1', ins('row', 2)), 'A6+A1');
  assert.equal(rs('SUM(A1:A5)', ins('row', 2)), 'SUM(A1:A6)');
  assert.equal(rs('SUM(A1:A5)', ins('row', 0, 2)), 'SUM(A3:A7)');
  assert.equal(rs('SUM(A1:A5)', ins('row', 5)), 'SUM(A1:A5)', 'inserting just below the range does not grow it');
  assert.equal(rs('$A$5+B$5', ins('row', 2, 3)), '$A$8+B$8');
  assert.equal(rs('SUM(A:A)+SUM(3:4)', ins('row', 1)), 'SUM(A:A)+SUM(4:5)');
});

test('inserting columns works the same way along the other axis', () => {
  assert.equal(rs('C1+A1', ins('col', 1)), 'D1+A1');
  assert.equal(rs('SUM(A1:C1)', ins('col', 1)), 'SUM(A1:D1)');
  assert.equal(rs('SUM(B:C)', ins('col', 0)), 'SUM(C:D)');
});

test('deleting rows shifts what is below, shrinks a range, and a reference to a deleted cell becomes #REF!', () => {
  assert.equal(rs('A5', del('row', 1)), 'A4');
  assert.equal(rs('A2', del('row', 1)), '#REF!');
  assert.equal(rs('SUM(A1:A5)', del('row', 2)), 'SUM(A1:A4)');
  assert.equal(rs('SUM(A1:A5)', del('row', 1, 2)), 'SUM(A1:A3)');
  assert.equal(rs('SUM(A2:A3)', del('row', 1, 2)), 'SUM(#REF!)');
  assert.equal(rs('SUM(A3:A9)', del('row', 1, 3)), 'SUM(A2:A6)');
  assert.equal(rs('SUM(A1:A5)', del('row', 4, 3)), 'SUM(A1:A4)');
  assert.equal(rs('B2+C2', del('col', 1)), '#REF!+B2');
});

test('only references to the changed sheet move: other sheets, and the same sheet from elsewhere, by name', () => {
  assert.equal(rs('A5+Other!A5', ins('row', 0), 'S', 'S'), 'A6+Other!A5');
  assert.equal(rs('A5+S!A5', ins('row', 0), 'Other', 'S'), 'A5+S!A6');
  assert.equal(rs("A5+'My Sheet'!A5", ins('row', 0), 'S', 'My Sheet'), "A5+'My Sheet'!A6");
});

test('moving a block makes references into it follow it, and a rename or delete of a sheet changes the names', () => {
  const box = { c1: 0, c2: 1, r1: 0, r2: 2 };
  assert.equal(moved('SUM(A1:B3)+C1+A2', 'S', 'S', box, 0, 5), 'SUM(F1:G3)+C1+F2');
  assert.equal(moved('SUM(A1:B5)', 'S', 'S', box, 0, 5), 'SUM(A1:B5)', 'a range only partly inside does not move');
  assert.equal(renamed("Old!A1+'Old'!B2+X!A1", 'Old', 'New Name'), "'New Name'!A1+'New Name'!B2+X!A1");
  assert.equal(deletedSheet('Gone!A1+B2', 'Gone'), '#REF!+B2');
});

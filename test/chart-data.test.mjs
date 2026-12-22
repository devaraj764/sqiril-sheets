import test from 'node:test';
import assert from 'node:assert/strict';
import { chartData, colorOf } from '../ui-src/chart-data.js';

const costs = { type: 'column', title: 'Costs', labels: ['Rent', 'Food'], series: [{ name: 'Cost', values: [1000, 300] }, { name: 'Budget', values: [900, null] }] };

test('a column chart becomes one row per label with a column per series, and a colour per series', () => {
  const d = chartData(costs);
  assert.deepEqual(d.rows, [{ label: 'Rent', s0: 1000, s1: 900 }, { label: 'Food', s0: 300, s1: null }]);
  assert.deepEqual(d.series.map((s) => [s.key, s.name, s.color]), [['s0', 'Cost', 'var(--chart-1)'], ['s1', 'Budget', 'var(--chart-2)']]);
  assert.deepEqual(d.config, { s0: { label: 'Cost', color: 'var(--chart-1)' }, s1: { label: 'Budget', color: 'var(--chart-2)' } });
  assert.equal(d.empty, false);
});

test('colours repeat after five series', () => assert.equal(colorOf(5), colorOf(0)));

test('a pie keeps the positive slices of the first series only, one colour each', () => {
  const d = chartData({ type: 'pie', labels: ['A', 'B', 'C'], series: [{ name: 'x', values: [3, -1, 7] }] });
  assert.deepEqual(d.rows.map((r) => [r.name, r.value, r.fill]), [['A', 3, 'var(--chart-1)'], ['C', 7, 'var(--chart-3)']]);
  assert.equal(chartData({ type: 'pie', labels: ['A'], series: [{ name: 'x', values: [0] }] }).empty, true);
});

test('a scatter plot takes its x from the labels and drops points that are not numbers', () => {
  const d = chartData({ type: 'scatter', labels: ['1', '2', 'x', '4'], series: [{ name: 'y', values: [5, null, 6, 8] }] });
  assert.deepEqual(d.series[0].points, [{ x: 1, y: 5 }, { x: 4, y: 8 }]);
});

test('a chart with no numbers is empty, and labels fall back to 1, 2, 3', () => {
  assert.equal(chartData({ type: 'line', labels: [], series: [{ name: 'a', values: [null, null] }] }).empty, true);
  assert.deepEqual(chartData({ type: 'line', labels: [], series: [{ name: 'a', values: [1, 2] }] }).rows.map((r) => r.label), ['1', '2']);
});

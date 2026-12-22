import test from 'node:test';
import assert from 'node:assert/strict';
import { chartSvg, niceAxis } from '../ui-src/charts.js';

const data = { labels: ['Jan', 'Feb', 'Mar'], series: [{ name: 'North', values: [10, 20, 30] }, { name: 'South', values: [5, null, 25] }] };
const noStyle = (svg) => assert.ok(!/\sstyle=|<style/.test(svg), 'only SVG attributes: the frame allows no inline style');

test('niceAxis picks round steps that cover the values, and includes zero for bars', () => {
  assert.deepEqual(niceAxis(10, 30, true), { min: 0, max: 30, step: 5 });
  assert.deepEqual(niceAxis(0, 7, false), { min: 0, max: 7, step: 1 });
  assert.deepEqual(niceAxis(0, 1000, true), { min: 0, max: 1000, step: 200 });
  assert.deepEqual(niceAxis(-5, 12, true), { min: -5, max: 15, step: 5 });
  assert.equal(niceAxis(4, 4, false).min < 4, true);
  assert.deepEqual(niceAxis(NaN, 1, true), { min: 0, max: 1, step: 0.25 });
});

test('a column chart has one bar per value that exists, the title, the labels and a legend', () => {
  const svg = chartSvg({ type: 'column', title: 'Sales', ...data });
  noStyle(svg);
  assert.equal((svg.match(/<title>/g) ?? []).length, 5); // 3 + 2: a bar has a title; the empty cell has no bar
  assert.match(svg, />Sales</); assert.match(svg, />Jan</); assert.match(svg, />North</); assert.match(svg, />South</);
  assert.match(svg, /<title>North, Jan: 10<\/title>/);
});

test('bar, line, scatter and pie each draw', () => {
  const bar = chartSvg({ type: 'bar', title: 'B', ...data }), line = chartSvg({ type: 'line', title: 'L', ...data });
  assert.equal((bar.match(/<title>/g) ?? []).length, 5); assert.match(bar, />Mar</);
  assert.equal((line.match(/<circle/g) ?? []).length, 5); assert.match(line, /<path d="M [\d.]+ [\d.]+ L /);
  const sc = chartSvg({ type: 'scatter', title: 'S', labels: ['1', '2', '3'], series: [{ name: 'y', values: [2, 4, 5] }] });
  assert.equal((sc.match(/<circle/g) ?? []).length, 3);
  const pie = chartSvg({ type: 'pie', title: 'P', labels: ['a', 'b', 'c'], series: [{ name: 'n', values: [1, 1, 2] }] });
  assert.equal((pie.match(/<path d="M/g) ?? []).length, 3); assert.match(pie, /c: 2 \(50%\)/);
  for (const svg of [bar, line, sc, pie]) noStyle(svg);
});

test('text from the file is escaped, and a chart with nothing to show says so', () => {
  const svg = chartSvg({ type: 'column', title: '<img src=x onerror=alert(1)>', labels: ['<b>'], series: [{ name: 'a&b', values: [1] }] });
  assert.ok(!svg.includes('<img') && !svg.includes('<b>')); assert.match(svg, /&lt;img src=x onerror=alert\(1\)&gt;/); assert.match(svg, /a&amp;b/);
  assert.match(chartSvg({ type: 'line', labels: ['a'], series: [{ name: 'x', values: [null] }] }), /Nothing to show: no numbers/);
  assert.match(chartSvg({ type: 'pie', labels: ['a'], series: [{ name: 'x', values: [0] }] }), /no positive numbers/);
});

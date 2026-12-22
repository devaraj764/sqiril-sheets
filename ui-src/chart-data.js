// Turns a chart as the file holds it ({ type, title, labels, series: [{ name, values }] }) into what the Recharts components draw. Pure, so it is tested without a browser.
// Colours are the theme's --chart-1..5 (shadcn's chart tokens), taken in turn.
export const colorOf = (i) => `var(--chart-${(i % 5) + 1})`;
const num = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : null);

export function chartData(chart) {
  const { type, labels = [], series = [] } = chart;
  const names = series.map((s, i) => ({ key: `s${i}`, name: s.name || `Series ${i + 1}`, color: colorOf(i) }));
  const config = Object.fromEntries(names.map((s) => [s.key, { label: s.name, color: s.color }]));
  if (type === 'pie') {
    const rows = (series[0]?.values ?? []).map((v, i) => ({ key: `p${i}`, name: String(labels[i] ?? i + 1), value: num(v) > 0 ? v : 0, fill: colorOf(i) })).filter((r) => r.value > 0);
    return { type, rows, config: Object.fromEntries(rows.map((r) => [r.key, { label: r.name, color: r.fill }])), empty: !rows.length };
  }
  if (type === 'scatter') {
    const lines = series.map((s, i) => ({ ...names[i], points: s.values.map((v, k) => ({ x: Number(labels[k]), y: num(v) })).filter((p) => Number.isFinite(p.x) && p.y !== null) }));
    return { type, series: lines, config, empty: !lines.some((l) => l.points.length) };
  }
  const n = Math.max(labels.length, ...series.map((s) => s.values.length), 0);
  const rows = Array.from({ length: n }, (_, k) => ({ label: String(labels[k] ?? k + 1), ...Object.fromEntries(series.map((s, i) => [`s${i}`, num(s.values[k])])) }));
  return { type, rows, series: names, config, empty: !rows.some((r) => names.some((s) => r[s.key] !== null)) };
}

// Draws a chart (as chartsOf reads it: { type, title, labels, series: [{ name, values }] }) as an SVG string. Pure, so it is tested without a browser.
// Only SVG attributes are used (no style attribute or <style>), because the screen runs in a locked-down frame; text and lines use currentColor,
// so the chart follows the screen's light and dark colours.
const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const W = 440, H = 280;
const clip = (s, n) => { s = String(s); return s.length > n ? `${s.slice(0, n - 1)}…` : s; };
const short = (n) => { const a = Math.abs(n); const f = (x) => String(Math.round(x * 100) / 100); return a >= 1e9 ? `${f(n / 1e9)}B` : a >= 1e6 ? `${f(n / 1e6)}M` : a >= 1e4 ? `${f(n / 1e3)}k` : f(n); };

/** A "nice" axis: { min, max, step } covering the values (and zero, for bars). */
export function niceAxis(lo, hi, zero) {
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) return { min: 0, max: 1, step: 0.25 };
  if (zero) { lo = Math.min(lo, 0); hi = Math.max(hi, 0); }
  if (lo === hi) { lo -= 1; hi += 1; if (zero && lo < 0 && hi > 0) lo = Math.min(lo, 0); }
  const raw = (hi - lo) / 5, mag = 10 ** Math.floor(Math.log10(raw)), n = raw / mag;
  const step = (n < 1.5 ? 1 : n < 3 ? 2 : n < 7 ? 5 : 10) * mag;
  return { min: Math.floor(lo / step + 1e-9) * step, max: Math.ceil(hi / step - 1e-9) * step, step };
}
const ticks = (a) => { const out = []; for (let v = a.min; v <= a.max + a.step / 2; v += a.step) out.push(Math.round(v / a.step) * a.step); return out; };

function legend(names, y) {
  let x = 12, out = '';
  names.forEach((n, i) => { const t = clip(n, 18), w = 22 + t.length * 6.2; if (x + w > W - 8) return; out += `<rect x="${x}" y="${y - 8}" width="10" height="10" rx="2" fill="${PALETTE[i % PALETTE.length]}"/><text x="${x + 15}" y="${y + 1}" font-size="11" fill="currentColor">${esc(t)}</text>`; x += w; });
  return out;
}

export function chartSvg(chart) {
  const { type, title, labels = [], series = [] } = chart;
  const head = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="${esc(title || 'Chart')}" font-family="system-ui, sans-serif">`;
  const titleSvg = title ? `<text x="${W / 2}" y="20" font-size="14" font-weight="600" text-anchor="middle" fill="currentColor">${esc(clip(title, 56))}</text>` : '';
  const top = title ? 34 : 14, bottom = series.length > 1 || type === 'pie' ? 30 : 12;
  const names = type === 'pie' ? labels : series.map((s) => s.name);
  const key = names.length > 1 || type === 'pie' ? legend(names, H - 10) : '';
  if (type === 'pie') {
    const vals = (series[0]?.values ?? []).map((v) => (v !== null && v > 0 ? v : 0)), total = vals.reduce((a, b) => a + b, 0);
    if (!total) return `${head}${titleSvg}<text x="${W / 2}" y="${H / 2}" text-anchor="middle" font-size="12" fill="currentColor">Nothing to show: no positive numbers.</text></svg>`;
    const cx = W / 2, cy = (top + H - bottom) / 2 + 4, r = Math.min(110, (H - top - bottom) / 2 - 4);
    let a0 = -Math.PI / 2, body = '';
    vals.forEach((v, i) => {
      if (!v) return;
      const a1 = a0 + (v / total) * Math.PI * 2, large = a1 - a0 > Math.PI ? 1 : 0;
      const p = (a) => `${(cx + r * Math.cos(a)).toFixed(1)} ${(cy + r * Math.sin(a)).toFixed(1)}`;
      body += v === total ? `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${PALETTE[i % PALETTE.length]}"><title>${esc(labels[i] ?? '')}: ${v}</title></circle>` : `<path d="M ${cx} ${cy} L ${p(a0)} A ${r} ${r} 0 ${large} 1 ${p(a1)} Z" fill="${PALETTE[i % PALETTE.length]}" stroke="#fff" stroke-width="1"><title>${esc(labels[i] ?? '')}: ${v} (${Math.round((v / total) * 1000) / 10}%)</title></path>`;
      a0 = a1;
    });
    return `${head}${titleSvg}${body}${key}</svg>`;
  }
  const all = series.flatMap((s) => s.values).filter((v) => v !== null);
  if (!all.length) return `${head}${titleSvg}<text x="${W / 2}" y="${H / 2}" text-anchor="middle" font-size="12" fill="currentColor">Nothing to show: no numbers.</text></svg>`;
  const bars = type === 'column' || type === 'bar', horizontal = type === 'bar';
  const left = horizontal ? 64 : 46, right = 14, plotW = W - left - right, plotH = H - top - bottom - 20, y0 = top;
  const ax = niceAxis(Math.min(...all), Math.max(...all), bars);
  const n = Math.max(labels.length, ...series.map((s) => s.values.length));
  let body = '';
  if (type === 'scatter') {
    const xs = labels.map(Number).filter(Number.isFinite), xa = niceAxis(Math.min(...xs), Math.max(...xs), false);
    const X = (v) => left + ((v - xa.min) / (xa.max - xa.min || 1)) * plotW, Y = (v) => y0 + plotH - ((v - ax.min) / (ax.max - ax.min || 1)) * plotH;
    for (const v of ticks(ax)) body += `<line x1="${left}" x2="${left + plotW}" y1="${Y(v)}" y2="${Y(v)}" stroke="currentColor" stroke-opacity="0.15"/><text x="${left - 6}" y="${Y(v) + 4}" font-size="10" text-anchor="end" fill="currentColor">${esc(short(v))}</text>`;
    for (const v of ticks(xa)) body += `<text x="${X(v)}" y="${y0 + plotH + 14}" font-size="10" text-anchor="middle" fill="currentColor">${esc(short(v))}</text>`;
    series.forEach((s, i) => s.values.forEach((v, k) => { const x = Number(labels[k]); if (v !== null && Number.isFinite(x)) body += `<circle cx="${X(x).toFixed(1)}" cy="${Y(v).toFixed(1)}" r="4" fill="${PALETTE[i % PALETTE.length]}"><title>${esc(labels[k])}, ${v}</title></circle>`; }));
    return `${head}${titleSvg}${body}${key}</svg>`;
  }
  if (horizontal) {
    const X = (v) => left + ((v - ax.min) / (ax.max - ax.min || 1)) * plotW, band = plotH / (n || 1), bw = Math.min(26, (band * 0.7) / series.length);
    for (const v of ticks(ax)) body += `<line x1="${X(v)}" x2="${X(v)}" y1="${y0}" y2="${y0 + plotH}" stroke="currentColor" stroke-opacity="0.15"/><text x="${X(v)}" y="${y0 + plotH + 14}" font-size="10" text-anchor="middle" fill="currentColor">${esc(short(v))}</text>`;
    for (let k = 0; k < n; k++) {
      const cyk = y0 + band * k + band / 2;
      body += `<text x="${left - 6}" y="${cyk + 4}" font-size="10" text-anchor="end" fill="currentColor">${esc(clip(labels[k] ?? k + 1, 9))}</text>`;
      series.forEach((s, i) => { const v = s.values[k]; if (v === null || v === undefined) return; const x1 = X(Math.min(0, v)), x2 = X(Math.max(0, v)), by = cyk - (bw * series.length) / 2 + i * bw; body += `<rect x="${x1.toFixed(1)}" y="${by.toFixed(1)}" width="${Math.max(1, x2 - x1).toFixed(1)}" height="${(bw - 1).toFixed(1)}" fill="${PALETTE[i % PALETTE.length]}"><title>${esc(s.name)}, ${esc(labels[k] ?? '')}: ${v}</title></rect>`; });
    }
    return `${head}${titleSvg}${body}${key}</svg>`;
  }
  const Y = (v) => y0 + plotH - ((v - ax.min) / (ax.max - ax.min || 1)) * plotH, band = plotW / (n || 1);
  for (const v of ticks(ax)) body += `<line x1="${left}" x2="${left + plotW}" y1="${Y(v)}" y2="${Y(v)}" stroke="currentColor" stroke-opacity="0.15"/><text x="${left - 6}" y="${Y(v) + 4}" font-size="10" text-anchor="end" fill="currentColor">${esc(short(v))}</text>`;
  const every = Math.max(1, Math.ceil(n / Math.floor(plotW / 44)));
  for (let k = 0; k < n; k += every) body += `<text x="${left + band * k + band / 2}" y="${y0 + plotH + 14}" font-size="10" text-anchor="middle" fill="currentColor">${esc(clip(labels[k] ?? k + 1, 8))}</text>`;
  if (bars) {
    const bw = Math.min(34, (band * 0.75) / series.length);
    series.forEach((s, i) => s.values.forEach((v, k) => { if (v === null) return; const x = left + band * k + band / 2 - (bw * series.length) / 2 + i * bw, y1 = Y(Math.max(0, v)), y2 = Y(Math.min(0, v)); body += `<rect x="${x.toFixed(1)}" y="${y1.toFixed(1)}" width="${(bw - 1).toFixed(1)}" height="${Math.max(1, y2 - y1).toFixed(1)}" fill="${PALETTE[i % PALETTE.length]}"><title>${esc(s.name)}, ${esc(labels[k] ?? '')}: ${v}</title></rect>`; }));
  } else {
    series.forEach((s, i) => {
      const pts = s.values.map((v, k) => (v === null ? null : [left + band * k + band / 2, Y(v), v, k]));
      const path = pts.reduce((d, p, k) => (p ? `${d}${pts[k - 1] ? 'L' : 'M'} ${p[0].toFixed(1)} ${p[1].toFixed(1)} ` : d), '');
      body += `<path d="${path}" fill="none" stroke="${PALETTE[i % PALETTE.length]}" stroke-width="2.5" stroke-linejoin="round"/>`;
      for (const p of pts) if (p) body += `<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="3.5" fill="${PALETTE[i % PALETTE.length]}"><title>${esc(s.name)}, ${esc(labels[p[3]] ?? '')}: ${p[2]}</title></circle>`;
    });
  }
  return `${head}${titleSvg}${body}${key}</svg>`;
}

// Charts in an .xlsx. `addChart` puts a real Excel chart into a workbook (so it opens in Excel, LibreOffice and Numbers); `chartsOf` reads the simple ones
// back as plain data ({ type, title, labels, series: [{ name, values }] }) for the editor to draw. Nothing here touches the disk.
import { unzip } from './extract.js';
import { zip } from './office.js';
import { parseRange } from './analyze.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart', NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const REL_DRAWING = `${NS_R}/drawing`, REL_CHART = `${NS_R}/chart`;
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml', CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const TYPES = ['column', 'bar', 'line', 'pie', 'scatter'];
export const PALETTE = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E', '636363', '997300'];
const MAX_POINTS = 500, MAX_SERIES = 12, MAX_CHARTS = 20;

/** The cells of a range of a sheet (as the viewer reads it), row by row: [{ t: shown text, n: number or null }]. */
export function cellsOf(sheet, range) {
  const box = parseRange(range); if (!box) throw new Error('Give a range like B2:B10.');
  const at = new Map();
  for (const [ri, , row] of sheet.rows) if (ri >= box.r1 && ri <= box.r2) for (const c of row) if (c[0] >= box.c1 && c[0] <= box.c2) at.set(`${ri},${c[0]}`, c);
  const out = [];
  for (let r = box.r1; r <= box.r2; r++) for (let c = box.c1; c <= box.c2; c++) {
    const cell = at.get(`${r},${c}`);
    out.push({ t: cell?.[1] ?? '', n: cell && typeof cell[5] === 'number' && cell[3] === 1 ? cell[5] : (cell && cell[1] !== '' && Number.isFinite(Number(String(cell[1]).replace(/,/g, ''))) ? Number(String(cell[1]).replace(/,/g, '')) : null) });
  }
  if (out.length > MAX_POINTS) throw new Error(`A chart takes at most ${MAX_POINTS} points: ${range} has ${out.length}.`);
  return out;
}

const quote = (name) => (/^[A-Za-z_][\w.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
const absolute = (range) => range.toUpperCase().split(':').map((p) => p.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')).join(':');

function textCache(values) { return `<c:strCache><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strCache>`; }
function numCache(values) { return `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${values.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache>`; }
const fill = (hex) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;

/**
 * The XML of one chart. spec: { type, title, sheet (name), categories: 'A2:A6' | null, series: [{ name, nameRef?, values: 'B2:B6' }] }; `data`
 * has the cached values: { cats: [text], series: [{ name, nums: [number|null] }] }. The caches let a viewer that does not recalculate show the chart.
 */
export function chartXml(spec, data) {
  const sh = quote(spec.sheet), type = spec.type;
  const ser = spec.series.map((s, i) => {
    const color = PALETTE[i % PALETTE.length], d = data.series[i];
    const tx = s.nameRef ? `<c:tx><c:strRef><c:f>${esc(`${sh}!${absolute(s.nameRef)}`)}</c:f>${textCache([d.name])}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(d.name)}</c:v></c:tx>`;
    const vals = `<c:numRef><c:f>${esc(`${sh}!${absolute(s.values)}`)}</c:f>${numCache(d.nums)}</c:numRef>`;
    const cat = spec.categories ? `<c:cat><c:strRef><c:f>${esc(`${sh}!${absolute(spec.categories)}`)}</c:f>${textCache(data.cats)}</c:strRef></c:cat>` : '';
    if (type === 'pie') {
      const pts = d.nums.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr>${fill(PALETTE[k % PALETTE.length])}</c:spPr></c:dPt>`).join('');
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${pts}${cat}<c:val>${vals}</c:val></c:ser>`;
    }
    if (type === 'scatter') {
      const xs = spec.categories ? `<c:xVal><c:numRef><c:f>${esc(`${sh}!${absolute(spec.categories)}`)}</c:f>${numCache(data.xs)}</c:numRef></c:xVal>` : '';
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr>${fill(color)}</c:spPr></c:marker>${xs}<c:yVal>${vals}</c:yVal><c:smooth val="0"/></c:ser>`;
    }
    if (type === 'line') return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:ln w="28575" cap="rnd">${fill(color)}<a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill(color)}</c:spPr></c:marker>${cat}<c:val>${vals}</c:val><c:smooth val="0"/></c:ser>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr>${fill(color)}</c:spPr><c:invertIfNegative val="0"/>${cat}<c:val>${vals}</c:val></c:ser>`;
  }).join('');
  const ax = '<c:axId val="111111111"/><c:axId val="222222222"/>';
  const horizontal = type === 'bar';
  const grid = '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>';
  const catAx = `<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="${horizontal ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'l' : 'b'}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
  const valAx = (id, cross, pos) => `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${grid}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="${horizontal ? 'max' : 'autoZero'}"/><c:crossBetween val="${type === 'scatter' ? 'midCat' : 'between'}"/></c:valAx>`;
  let plot;
  if (type === 'pie') plot = `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`;
  else if (type === 'line') plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ax}</c:lineChart>${catAx}${valAx('222222222', '111111111', 'l')}`;
  else if (type === 'scatter') plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${ax}</c:scatterChart>${valAx('111111111', '222222222', 'b')}${valAx('222222222', '111111111', 'l')}`;
  else plot = `<c:barChart><c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:gapWidth val="80"/>${ax}</c:barChart>${catAx}${valAx('222222222', '111111111', horizontal ? 'b' : 'l')}`;
  const title = spec.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1400" b="1"/><a:t>${esc(spec.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '';
  const legend = spec.series.length > 1 || type === 'pie' ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : '';
  return `${XML}<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${spec.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

const nextFree = (names, pattern) => { let n = 1; while (names.has(pattern(n))) n++; return n; };
const rels = (items) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;
const relsOf = (xml) => [...xml.matchAll(/<Relationship\b([^>]*?)\/?>/g)].map((m) => ({ id: /\bId="([^"]*)"/.exec(m[1])?.[1], type: /\bType="([^"]*)"/.exec(m[1])?.[1], target: /\bTarget="([^"]*)"/.exec(m[1])?.[1] }));
const nextRid = (xml) => `rId${Math.max(0, ...[...xml.matchAll(/\bId="rId(\d+)"/g)].map((m) => Number(m[1]))) + 1}`;
/** Where a relationship target points, as a path inside the zip. `fromPart` is the part that owns the relationship (not its .rels file). */
const resolve = (fromPart, target) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = fromPart.split('/').slice(0, -1);
  for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
  return parts.join('/');
};

/**
 * Add a chart to a workbook. `sheet` is the sheet as the viewer reads it ({ name, file, rows }), `spec` { type, title, categories, series: [{ name?, nameRef?, values }], at }.
 * `at` is the cell where the chart's top-left corner goes (like "F2"). Returns { buf, name } with the workbook's bytes, the chart added and nothing else touched.
 */
export function addChart(buf, sheet, spec) {
  if (!TYPES.includes(spec.type)) throw new Error(`type is one of: ${TYPES.join(', ')}.`);
  if (!spec.series?.length) throw new Error('Give at least one series (the cells to plot).');
  if (spec.series.length > MAX_SERIES) throw new Error(`At most ${MAX_SERIES} series in one chart.`);
  const data = { cats: [], xs: [], series: [] };
  if (spec.categories) { const c = cellsOf(sheet, spec.categories); data.cats = c.map((x) => x.t); data.xs = c.map((x) => x.n); }
  for (const s of spec.series) {
    const v = cellsOf(sheet, s.values), nums = v.map((x) => x.n);
    if (!nums.some((n) => n !== null)) throw new Error(`There are no numbers in ${s.values} to chart.`);
    if (spec.categories && v.length !== data.cats.length) throw new Error(`${s.values} has ${v.length} cells but ${spec.categories} has ${data.cats.length}: they must match.`);
    data.series.push({ name: s.name ?? (s.nameRef ? cellsOf(sheet, s.nameRef)[0]?.t : '') ?? '', nums });
  }
  if (spec.type === 'scatter' && !spec.categories) throw new Error('A scatter chart needs categories: the cells for the horizontal axis.');
  const all = unzip(buf, () => true), names = new Set(Object.keys(all));
  if (!all['xl/workbook.xml'] || !all[sheet.file]) throw new Error('This is not an Excel file I can add a chart to.');
  const sheetRels = `${sheet.file.replace(/[^/]+$/, '_rels/')}${sheet.file.split('/').pop()}.rels`;
  let sheetXml = all[sheet.file].toString('utf8'), drawingPath, drawingXml, drawingRelsPath, drawingRels = [];
  const existing = all[sheetRels] ? relsOf(all[sheetRels].toString('utf8')).find((r) => r.type === REL_DRAWING) : null;
  const charts = [...names].filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)).length;
  if (charts >= MAX_CHARTS) throw new Error(`This workbook already has ${charts} charts.`);
  if (existing) {
    drawingPath = resolve(sheet.file, existing.target);
    if (!all[drawingPath]) throw new Error('This sheet points at a drawing that is not in the file.');
    drawingXml = all[drawingPath].toString('utf8');
    drawingRelsPath = `${drawingPath.replace(/[^/]+$/, '_rels/')}${drawingPath.split('/').pop()}.rels`;
    drawingRels = all[drawingRelsPath] ? relsOf(all[drawingRelsPath].toString('utf8')) : [];
  } else {
    const n = nextFree(names, (k) => `xl/drawings/drawing${k}.xml`);
    drawingPath = `xl/drawings/drawing${n}.xml`; drawingRelsPath = `xl/drawings/_rels/drawing${n}.xml.rels`;
    drawingXml = `${XML}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"></xdr:wsDr>`;
  }
  const n = nextFree(names, (k) => `xl/charts/chart${k}.xml`), chartPath = `xl/charts/chart${n}.xml`;
  const rid = nextRid(drawingRels.map((r) => `Id="${r.id}"`).join(' '));
  const at = parseRange(spec.at ?? 'A1'), c0 = at.c1, r0 = at.r1;
  const count = (drawingXml.match(/<xdr:(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b/g) ?? []).length;
  const label = `Chart ${count + 1}`;
  const anchor = `<xdr:twoCellAnchor><xdr:from><xdr:col>${c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c0 + 8}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r0 + 16}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${count + 2}" name="${esc(label)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
  drawingXml = drawingXml.replace('</xdr:wsDr>', `${anchor}</xdr:wsDr>`);
  if (!drawingXml.includes(anchor)) throw new Error('This sheet\'s drawing could not be read.');
  all[drawingPath] = Buffer.from(drawingXml, 'utf8');
  all[drawingRelsPath] = Buffer.from(rels([...drawingRels.map((r) => [r.id, r.type, r.target]), [rid, REL_CHART, `../charts/chart${n}.xml`]]), 'utf8');
  all[chartPath] = Buffer.from(chartXml({ ...spec, sheet: sheet.name }, data), 'utf8');
  if (!existing) {
    const old = all[sheetRels] ? relsOf(all[sheetRels].toString('utf8')) : [], srid = nextRid(old.map((r) => `Id="${r.id}"`).join(' '));
    all[sheetRels] = Buffer.from(rels([...old.map((r) => [r.id, r.type, r.target]), [srid, REL_DRAWING, `../drawings/${drawingPath.split('/').pop()}`]]), 'utf8');
    if (!/<worksheet\b[^>]*\sxmlns:r=/.test(sheetXml)) sheetXml = sheetXml.replace(/<worksheet\b/, `<worksheet xmlns:r="${NS_R}"`);
    const tag = `<drawing r:id="${srid}"/>`;
    // <drawing> comes after the page set-up parts and before legacyDrawing, tables and extensions
    const before = /<legacyDrawing\b|<legacyDrawingHF\b|<picture\b|<oleObjects\b|<controls\b|<webPublishItems\b|<tableParts\b|<extLst\b/.exec(sheetXml);
    sheetXml = before ? sheetXml.slice(0, before.index) + tag + sheetXml.slice(before.index) : sheetXml.replace('</worksheet>', `${tag}</worksheet>`);
    all[sheet.file] = Buffer.from(sheetXml, 'utf8');
  }
  let ct = all['[Content_Types].xml']?.toString('utf8');
  if (!ct) throw new Error('This file has no content types, so it is not a normal Excel file.');
  const addType = (part, type) => { if (!ct.includes(`PartName="/${part}"`)) ct = ct.replace('</Types>', `<Override PartName="/${part}" ContentType="${type}"/></Types>`); };
  addType(drawingPath, CT_DRAWING); addType(chartPath, CT_CHART);
  all['[Content_Types].xml'] = Buffer.from(ct, 'utf8');
  const order = [...names]; for (const k of [drawingPath, drawingRelsPath, chartPath, sheetRels]) if (!names.has(k)) order.push(k);
  return { buf: zip(order.map((name) => ({ name, data: all[name] }))), name: label };
}

const TYPE_OF = [[/<c:barChart>[\s\S]*?<c:barDir val="bar"/, 'bar'], [/<c:barChart>/, 'column'], [/<c:(?:line|area)Chart>/, 'line'], [/<c:pieChart>|<c:doughnutChart>/, 'pie'], [/<c:scatterChart>/, 'scatter']];

/** Resolve a chart formula like Sheet1!$B$2:$B$6 to the cells it points at, or null. */
function pointsAt(f, sheets, home) {
  const m = /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(unesc(f).trim().replace(/^(\(|\))+|(\(|\))+$/g, ''));
  if (!m) return null;
  const name = (m[1] ?? m[2] ?? '').replace(/''/g, "'"), sh = name ? sheets.find((s) => s.name.toLowerCase() === name.toLowerCase()) : home;
  if (!sh) return null;
  try { return cellsOf(sh, `${m[3]}${m[4]}:${m[5] ?? m[3]}${m[6] ?? m[4]}`); } catch { return null; }
}

/**
 * The charts in each sheet, drawn from the cells' current values: { [sheetFile]: [{ type, title, labels, series: [{ name, values }] }] }.
 * `z` is the unzipped workbook (drawings, charts and their relationship files at least), `sheets` as the viewer reads them.
 * A chart it cannot make sense of (an unusual kind, or data that is not in the workbook) is left out.
 */
export function chartsOf(z, sheets) {
  const out = {};
  const text = (p) => z[p]?.toString('utf8');
  for (const sh of sheets) {
    const rp = `${sh.file.replace(/[^/]+$/, '_rels/')}${sh.file.split('/').pop()}.rels`, rx = text(rp);
    if (!rx) continue;
    const list = [];
    for (const d of relsOf(rx).filter((r) => r.type === REL_DRAWING)) {
      const dp = resolve(sh.file, d.target), dx = text(dp); if (!dx) continue;
      const drp = `${dp.replace(/[^/]+$/, '_rels/')}${dp.split('/').pop()}.rels`, drels = text(drp) ? relsOf(text(drp)) : [];
      for (const m of dx.matchAll(/<c:chart\b[^>]*\br:id="([^"]+)"/g)) {
        if (list.length >= MAX_CHARTS) break;
        const target = drels.find((r) => r.id === m[1] && r.type === REL_CHART)?.target, cx = target ? text(resolve(dp, target)) : null;
        if (!cx) continue;
        const type = TYPE_OF.find(([re]) => re.test(cx))?.[1]; if (!type) continue;
        const title = unesc([...(/<c:title>([\s\S]*?)<\/c:title>/.exec(cx)?.[1] ?? '').matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((x) => x[1]).join('')) || '';
        const series = []; let labels = null;
        for (const s of cx.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
          const body = s[1], nameF = /<c:tx>[\s\S]*?<c:f>([^<]*)<\/c:f>/.exec(body)?.[1], nameV = /<c:tx>\s*<c:v>([^<]*)<\/c:v>/.exec(body)?.[1];
          const valF = (type === 'scatter' ? /<c:yVal>[\s\S]*?<c:f>([^<]*)<\/c:f>/ : /<c:val>[\s\S]*?<c:f>([^<]*)<\/c:f>/).exec(body)?.[1];
          const catF = (type === 'scatter' ? /<c:xVal>[\s\S]*?<c:f>([^<]*)<\/c:f>/ : /<c:cat>[\s\S]*?<c:f>([^<]*)<\/c:f>/).exec(body)?.[1];
          const v = valF ? pointsAt(valF, sheets, sh) : null; if (!v) { series.length = 0; break; }
          if (catF && !labels) labels = pointsAt(catF, sheets, sh)?.map((c) => c.t) ?? null;
          series.push({ name: nameV ? unesc(nameV) : nameF ? (pointsAt(nameF, sheets, sh)?.[0]?.t ?? '') : `Series ${series.length + 1}`, values: v.map((c) => c.n) });
        }
        if (!series.length) continue;
        list.push({ type, title, labels: labels ?? series[0].values.map((_, i) => String(i + 1)), series: series.slice(0, MAX_SERIES) });
      }
    }
    if (list.length) out[sh.file] = list;
  }
  return out;
}


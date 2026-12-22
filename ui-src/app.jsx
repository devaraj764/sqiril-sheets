// The Sheets screen, built from shadcn/ui components (the same nova preset as Sqiril's panel): a bar, a file picker, the grid with a tab for each chart, and the Copilot's changes.
// Univer draws the grid itself into #sheet; everything around it is here. Every control keeps a steady data-testid (and a name) so a site map or pack finds it again.
import { useMemo, useState } from 'react';
import { ArrowLeft, ChartBar, ChartColumn, ChartLine, ChartPie, ChartScatter, Check, FileSpreadsheet, Search, Sparkles, Table2, Undo2, X } from 'lucide-react';
import { Bar, BarChart, CartesianGrid, Line, LineChart, Pie, PieChart, Scatter, ScatterChart, XAxis, YAxis } from 'recharts';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { Card, CardContent, CardDescription, CardFooter, CardHeader, CardTitle } from '@/components/ui/card';
import { ChartContainer, ChartLegend, ChartLegendContent, ChartTooltip, ChartTooltipContent } from '@/components/ui/chart';
import { Empty, EmptyDescription, EmptyHeader, EmptyMedia, EmptyTitle } from '@/components/ui/empty';
import { Input } from '@/components/ui/input';
import { ScrollArea } from '@/components/ui/scroll-area';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select';
import { Skeleton } from '@/components/ui/skeleton';
import { Tabs, TabsList, TabsTrigger } from '@/components/ui/tabs';
import { cn } from '@/lib/utils';
import { ago, cleanName, folders as foldersOf, select, sizeLabel } from './explorer.js';
import { chartData } from './chart-data.js';
import { actions, setEx, useStore } from './store.js';

const slug = (s) => String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60) || 'item';
const short = (n) => { const a = Math.abs(n), f = (x) => String(Math.round(x * 100) / 100); return a >= 1e9 ? `${f(n / 1e9)}B` : a >= 1e6 ? `${f(n / 1e6)}M` : a >= 1e4 ? `${f(n / 1e3)}k` : f(n); };
const ICONS = { column: ChartColumn, bar: ChartBar, line: ChartLine, pie: ChartPie, scatter: ChartScatter };
const KINDS = { column: 'Column chart', bar: 'Bar chart', line: 'Line chart', pie: 'Pie chart', scatter: 'Scatter chart' };
const SORTS = [{ value: 'recent', label: 'Recently changed' }, { value: 'name', label: 'Name' }, { value: 'size', label: 'Largest' }];

function Bar_({ s }) {
  const n = s.turns.length;
  return (
    <header className={cn('h-12 shrink-0 items-center gap-2 border-b bg-background px-3', s.view === 'book' ? 'flex' : 'hidden')}>
      {s.view === 'book' && <Button id="back" variant="ghost" size="sm" data-testid="sheets-back" aria-label="Choose another file" onClick={() => actions.back()}><ArrowLeft />Files</Button>}
      <h1 id="title" data-testid="sheets-title" className="min-w-0 flex-1 truncate text-sm font-semibold">{s.title}</h1>
      <span id="status" data-testid="sheets-status" role="status" aria-live="polite" className={cn('text-xs text-muted-foreground', s.status.bad && 'text-destructive')}>{s.status.text}</span>
      {s.view === 'book' && (
        <Button id="changesBtn" variant={s.sideOpen ? 'secondary' : 'outline'} size="sm" data-testid="sheets-changes-toggle" aria-expanded={s.sideOpen} aria-controls="side" onClick={() => actions.toggleSide()}>
          <Sparkles />Copilot changes{n > 0 && <Badge className="ml-0.5 px-1.5">{n}</Badge>}
        </Button>
      )}
    </header>
  );
}

// ---- the file picker ----------------------------------------------------------------------------------------------------------------------------
function Picker({ s }) {
  const { ex } = s, shown = select(ex.files, ex), groups = foldersOf(ex.files);
  const count = ex.files.length ? `${shown.length === ex.files.length ? shown.length : `${shown.length} of ${ex.files.length}`} file${ex.files.length === 1 ? '' : 's'}${ex.more ? ' (the newest)' : ''}` : '';
  const onKey = (e) => {
    if (e.key === 'Enter') { const first = shown[0]; if (first) actions.open(first.path, cleanName(first)); }
    else if (e.key === 'Escape' && ex.q) setEx({ q: '' });
  };
  return (
    <section id="picker" data-testid="sheets-picker" aria-label="Open a spreadsheet" className={cn('h-full overflow-auto', s.view !== 'picker' && 'hidden')}>
      <div className="mx-auto grid max-w-4xl gap-4 p-6">
        <div className="flex items-baseline justify-between gap-3">
          <h2 className="text-lg font-semibold tracking-tight">Open a spreadsheet</h2>
          <span id="count" data-testid="sheets-count" className="text-xs text-muted-foreground">{count}</span>
        </div>
        {(ex.files.length > 0 || ex.q) && (
          <div id="tools" className="flex gap-2">
            <div className="relative flex-1">
              <Search className="pointer-events-none absolute top-1/2 left-2.5 size-4 -translate-y-1/2 text-muted-foreground" />
              <Input id="search" type="search" data-testid="sheets-search" placeholder="Search by name or folder" aria-label="Search spreadsheets" autoComplete="off" autoFocus className="h-9 pl-8" value={ex.q} onChange={(e) => setEx({ q: e.target.value })} onKeyDown={onKey} />
            </div>
            <Select items={SORTS} value={ex.sort} onValueChange={(v) => setEx({ sort: v })}>
              <SelectTrigger id="sort" data-testid="sheets-sort" aria-label="Sort by" className="h-9 w-44"><SelectValue /></SelectTrigger>
              <SelectContent>{SORTS.map((o) => <SelectItem key={o.value} value={o.value}>{o.label}</SelectItem>)}</SelectContent>
            </Select>
          </div>
        )}
        {groups.length > 1 && (
          <div id="folders" data-testid="sheets-folders" role="group" aria-label="Folders" className="flex flex-wrap gap-1.5">
            {[{ dir: '', label: 'All', count: ex.files.length }, ...groups].map((g) => (
              <Button key={g.dir || 'all'} type="button" size="xs" variant={ex.dir === g.dir ? 'secondary' : 'outline'} className="chip rounded-full" data-testid={`sheets-folder-${slug(g.dir || 'all')}`} aria-pressed={ex.dir === g.dir} title={g.dir || 'Every folder'} onClick={() => setEx({ dir: g.dir })}>
                {g.label}<span className="text-muted-foreground">{g.count}</span>
              </Button>
            ))}
          </div>
        )}
        <div id="files" data-testid="sheets-files" aria-label="Spreadsheets" className="grid gap-2 sm:grid-cols-2 lg:grid-cols-3">
          {ex.loading && [0, 1, 2].map((i) => <Skeleton key={i} className="h-[62px] rounded-xl" />)}
          {!ex.loading && ex.error && <p className="col-span-full text-sm text-destructive">{ex.error}</p>}
          {!ex.loading && !ex.error && !ex.files.length && (
            <Empty className="col-span-full"><EmptyHeader><EmptyMedia variant="icon"><FileSpreadsheet /></EmptyMedia><EmptyTitle>No spreadsheets yet</EmptyTitle><EmptyDescription>There are no Excel files (.xlsx or .xlsm) in the folders you chose for this app. Add a folder on the Apps page.</EmptyDescription></EmptyHeader></Empty>
          )}
          {!ex.loading && !ex.error && ex.files.length > 0 && !shown.length && (
            <Empty className="col-span-full"><EmptyHeader><EmptyMedia variant="icon"><Search /></EmptyMedia><EmptyTitle>Nothing found</EmptyTitle><EmptyDescription>{ex.q.trim() ? `No spreadsheet matches "${ex.q.trim()}".` : 'No spreadsheet in this folder.'}</EmptyDescription></EmptyHeader></Empty>
          )}
          {!ex.loading && !ex.error && shown.map((f) => (
            <Button key={f.path} type="button" variant="outline" data-path={f.path} data-testid={`sheets-file-${slug(f.path)}`} title={f.path} className="file h-auto min-w-0 justify-start gap-3 rounded-xl p-3 text-left font-normal" onClick={() => actions.open(f.path, cleanName(f))}>
              <span className="grid size-9 shrink-0 place-items-center rounded-lg bg-emerald-500/15 text-emerald-600 dark:text-emerald-400"><FileSpreadsheet className="size-4.5" /></span>
              <span className="grid min-w-0 gap-0.5"><b className="truncate font-medium">{cleanName(f)}</b><span className="truncate text-xs text-muted-foreground">{`${foldersOf([f])[0].label} · ${ago(f.modified)} · ${sizeLabel(f.size)}`}</span></span>
            </Button>
          ))}
        </div>
      </div>
    </section>
  );
}

// ---- a chart, drawn with shadcn's chart component (Recharts) ------------------------------------------------------------------------------------
function Plot({ d }) {
  const axis = { tickLine: false, axisLine: false, tickMargin: 8 };
  const tip = <ChartTooltip content={<ChartTooltipContent />} />, legend = d.series?.length > 1 ? <ChartLegend content={<ChartLegendContent />} /> : null;
  if (d.type === 'pie') return (
    <PieChart accessibilityLayer>
      <ChartTooltip content={<ChartTooltipContent nameKey="name" hideLabel />} />
      <Pie isAnimationActive={false} data={d.rows} dataKey="value" nameKey="name" innerRadius="45%" outerRadius="80%" strokeWidth={2} />
      <ChartLegend content={<ChartLegendContent nameKey="key" />} />
    </PieChart>
  );
  if (d.type === 'scatter') return (
    <ScatterChart accessibilityLayer margin={{ left: 4, right: 12 }}>
      <CartesianGrid />
      <XAxis type="number" dataKey="x" name="x" {...axis} tickFormatter={short} /><YAxis type="number" dataKey="y" name="y" width={48} {...axis} tickFormatter={short} />
      {tip}{legend}
      {d.series.map((s) => <Scatter isAnimationActive={false} key={s.key} name={s.name} data={s.points} fill={`var(--color-${s.key})`} />)}
    </ScatterChart>
  );
  if (d.type === 'line') return (
    <LineChart accessibilityLayer data={d.rows} margin={{ left: 4, right: 12 }}>
      <CartesianGrid vertical={false} /><XAxis dataKey="label" {...axis} /><YAxis width={48} {...axis} tickFormatter={short} />
      {tip}{legend}
      {d.series.map((s) => <Line isAnimationActive={false} key={s.key} dataKey={s.key} type="monotone" stroke={`var(--color-${s.key})`} strokeWidth={2} dot={{ r: 3 }} connectNulls />)}
    </LineChart>
  );
  const horizontal = d.type === 'bar';
  return (
    <BarChart accessibilityLayer data={d.rows} layout={horizontal ? 'vertical' : 'horizontal'} margin={{ left: 4, right: 12 }}>
      <CartesianGrid vertical={horizontal} horizontal={!horizontal} />
      {horizontal ? <><YAxis type="category" dataKey="label" width={72} {...axis} /><XAxis type="number" {...axis} tickFormatter={short} /></> : <><XAxis dataKey="label" {...axis} /><YAxis width={48} {...axis} tickFormatter={short} /></>}
      {tip}{legend}
      {d.series.map((s) => <Bar isAnimationActive={false} key={s.key} dataKey={s.key} fill={`var(--color-${s.key})`} radius={4} maxBarSize={72} />)}
    </BarChart>
  );
}

function ChartPage({ chart, index, multi }) {
  const d = useMemo(() => chartData(chart), [chart]);
  const Icon = ICONS[chart.type] ?? ChartColumn;
  return (
    <div className="absolute inset-0 overflow-auto bg-muted/30 p-4">
      <Card data-testid={`sheets-chart-page-${index + 1}`} aria-label={chart.title || `Chart ${index + 1}`} className="mx-auto h-full min-h-[360px] max-w-5xl">
        <CardHeader><CardTitle className="flex items-center gap-2"><Icon className="size-4 text-muted-foreground" />{chart.title || `Chart ${index + 1}`}</CardTitle><CardDescription>{KINDS[chart.type] ?? 'Chart'}{multi ? ` · from ${chart.sheet}` : ''}</CardDescription></CardHeader>
        <CardContent className="min-h-0 flex-1">
          {d.empty ? <p className="grid h-full place-items-center text-sm text-muted-foreground">Nothing to show: there are no numbers to draw.</p>
            : <ChartContainer config={d.config} className="aspect-auto h-full w-full">{Plot({ d })}</ChartContainer>}
        </CardContent>
      </Card>
    </div>
  );
}

// ---- the open file: the grid, and a tab beside it for every chart in the file ----------------------------------------------------------------
function Book({ s }) {
  const at = s.tab.startsWith('chart-') ? Number(s.tab.slice(6)) : -1, chart = s.charts[at];
  return (
    <section id="book" data-testid="sheets-book" aria-label="Spreadsheet" className={cn('flex h-full min-w-0 flex-1 flex-col', s.view !== 'book' && 'hidden')}>
      {s.charts.length > 0 && (
        <Tabs id="charts" data-testid="sheets-charts" aria-label="Grid and charts" value={chart ? s.tab : 'grid'} onValueChange={(v) => actions.setTab(v)} className="shrink-0 border-b bg-background px-3 pt-1.5">
          <TabsList variant="line" className="h-9 gap-1">
            <TabsTrigger value="grid" data-testid="sheets-tab-grid"><Table2 />Grid</TabsTrigger>
            {s.charts.map((c, i) => { const Icon = ICONS[c.type] ?? ChartColumn; return <TabsTrigger key={i} value={`chart-${i}`} data-testid={`sheets-chart-${i + 1}`}><Icon />{c.title || `Chart ${i + 1}`}</TabsTrigger>; })}
          </TabsList>
        </Tabs>
      )}
      <div className="relative min-h-0 flex-1">
        <div className={cn('absolute inset-0', chart && 'invisible')}><div id="sheet" data-testid="sheets-grid" aria-label="Grid" /></div>
        {chart && <ChartPage chart={chart} index={at} multi={s.multi} />}
      </div>
    </section>
  );
}

// ---- the Copilot's changes: a panel beside the grid, only when you open it -----------------------------------------------------------------------
function Turn({ t }) {
  const [msg, setMsg] = useState(''), [force, setForce] = useState(false), [busy, setBusy] = useState(false);
  const label = t.label || 'A change by the Copilot', total = t.cells.length + t.moreCells;
  const act = async (tool, forced) => {
    setBusy(true); setMsg(''); setForce(false);
    try { await actions.decide(t, tool, forced); }
    catch (e) { const text = String(e.message || e); if (/changed after/.test(text)) { setMsg('You changed the file after this, so undoing it would lose those edits.'); setForce(true); } else setMsg(text); }
    finally { setBusy(false); }
  };
  return (
    <Card className="turn" data-testid={`sheets-change-${slug(t.id)}`} aria-label={label}>
      <CardHeader><CardTitle>{label}</CardTitle><CardDescription>{new Date(t.at).toLocaleTimeString()} · {total ? `${total} ${total === 1 ? 'cell' : 'cells'}` : 'no cell values (a chart or layout)'}</CardDescription></CardHeader>
      {total > 0 && (
        <CardContent>
          <ul className="grid gap-1 text-xs break-words text-muted-foreground">
            {t.cells.slice(0, 8).map((c, i) => <li key={i}><span className="font-medium text-foreground">{c.sheet}!{c.ref}</span>: {c.before || '(empty)'} → {c.after || '(empty)'}</li>)}
            {total > 8 && <li>and {total - 8} more</li>}
          </ul>
        </CardContent>
      )}
      <CardFooter className="flex-wrap gap-2">
        <Button size="sm" disabled={busy} data-testid={`sheets-keep-${slug(t.id)}`} aria-label={`Keep: ${label}`} onClick={() => act('sheet_keep')}><Check />Keep</Button>
        <Button size="sm" variant="outline" disabled={busy} data-testid={`sheets-undo-${slug(t.id)}`} aria-label={`Undo: ${label}`} onClick={() => act('sheet_undo')}><Undo2 />Undo</Button>
        {msg && <p className="w-full text-xs text-destructive">{msg}{force && <> <Button size="xs" variant="outline" data-testid={`sheets-undo-anyway-${slug(t.id)}`} onClick={() => act('sheet_undo', true)}>Undo anyway</Button></>}</p>}
      </CardFooter>
    </Card>
  );
}

function Side({ s }) {
  if (s.view !== 'book' || !s.sideOpen) return null;
  return (
    <aside id="side" data-testid="sheets-changes" aria-label="The Copilot's changes" className="flex w-80 shrink-0 flex-col border-l bg-muted/20">
      <div className="flex h-11 shrink-0 items-center justify-between border-b px-3"><h2 className="text-sm font-semibold">The Copilot's changes</h2><Button variant="ghost" size="icon-xs" data-testid="sheets-changes-close" aria-label="Close the changes" onClick={() => actions.toggleSide()}><X /></Button></div>
      <ScrollArea className="min-h-0 flex-1">
        <div id="changes" data-testid="sheets-change-list" className="grid gap-3 p-3">
          {s.turns.length ? s.turns.map((t) => <Turn key={t.id} t={t} />) : <p className="text-xs text-muted-foreground">No changes from the Copilot are waiting for you. When it changes this file they appear here, highlighted in the sheet, and you keep or undo each one.</p>}
        </div>
      </ScrollArea>
    </aside>
  );
}

export function App() {
  const s = useStore();
  return (
    <div className="flex h-full flex-col bg-background text-foreground">
      <Bar_ s={s} />
      {s.cut && <p id="cut" data-testid="sheets-cut-note" className="shrink-0 border-b bg-primary/10 px-3 py-1.5 text-xs">{s.cut}</p>}
      <main aria-label="Spreadsheet editor" className="flex min-h-0 flex-1"><div className="min-w-0 flex-1"><Picker s={s} /><Book s={s} /></div><Side s={s} /></main>
    </div>
  );
}

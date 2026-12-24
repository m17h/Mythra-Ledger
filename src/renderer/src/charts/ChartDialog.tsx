/**
 * Insert Chart / Change Chart Type (every subtype with a picture of the user's own data, combos per
 * series, templates) and Select Data (range, series, categories, hidden and empty cells).
 */
import { useMemo, useState } from 'react'
import { ArrowDown, ArrowUp, BarChart3, ChartArea, ChartColumn, ChartLine, ChartNoAxesGantt, ChartPie, ChartScatter, Filter, Hexagon, Layers, Mountain, Plus, Save, Sparkles, SquareDashed, Trash2, TrendingUp } from 'lucide-react'
import { chartDataRange, chartFromRange, DEFAULT_CHART_H, DEFAULT_CHART_W, guessLayout, recommendType, seriesByColumns } from '@core/charts/fromRange'
import { applyTemplate } from '@core/charts/presets'
import { PIE_TYPES } from '@core/charts/defaults'
import { defaultVariant, ONE_SERIES, VARIANT_GROUPS, variantById, variantOf, VARIANTS, type ChartVariant, type VariantGroup } from '@core/charts/variants'
import { formatRange, parseSheetRange, type RangeAddress } from '@core/model/address'
import type { ChartDef, ChartSeries, ChartType } from '@core/model/types'
import { cellPivot, type PivotHit } from '../analysis/pivotCalls'
import { dataRegion } from '../commands/actions'
import { closeDialog, Modal } from '../dialogs/Modal'
import { chartsCmd, objectsCmd } from '../host/cmd'
import { hostFor } from '../host/current'
import { after, docCall, docQuery, isPromise, type Maybe } from '../host/route'
import { useDocValue, useHydrated } from '../host/useDocValue'
import { ChartView } from '../objects/LazyChartView'
import { chartRangeText, chartWithRange, insertChart } from '../objects/objectActions'
import { useDoc } from '../state/doc'
import { badRef, keepLooks, retype } from './chartData'
import { useTemplates } from './templates'
import './charts.css'

type Body = Omit<ChartDef, 'id' | 'anchor'>
export type ChartDialogProps = { sheetId: string; chartId?: string; page?: 'type' | 'data' }
const PREVIEW_AT = { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } }
const ICONS: Record<VariantGroup, typeof ChartColumn> = {
  Column: ChartColumn, Bar: BarChart3, Line: ChartLine, Area: ChartArea, Pie: ChartPie, 'X Y (Scatter)': ChartScatter, Radar: Hexagon, Stock: TrendingUp, Surface: Mountain,
  Statistical: ChartNoAxesGantt, Hierarchy: SquareDashed, 'Waterfall & Funnel': Filter, Combo: Layers
}

function Preview({ chart, sheetId, w, h, className }: { chart: ChartDef; sheetId: string; w: number; h: number; className: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), version = useDoc((s) => s.version)
  return <div className={className} style={{ width: w, height: h }}><ChartView wb={wb} sheetId={sheetId} chart={chart} width={DEFAULT_CHART_W} height={DEFAULT_CHART_H} pxWidth={w} pxHeight={h} version={version} /></div>
}

/**
 * DocumentHost gate: the chart's data block (or the selection's data region) is hydrated into the
 * replica first, since series layout and previews read it synchronously while the dialog renders.
 */
export function ChartDialog(props: ChartDialogProps): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), host = hostFor(wb), sheet = wb.getSheet(props.sheetId) ?? wb.sheets[0]
  const existing = props.chartId ? sheet.props.charts.find((c) => c.id === props.chartId) : undefined
  const [hit] = useState<PivotHit | null>(() => (props.chartId ? null : cellPivot()))
  const title = !props.chartId ? 'Insert Chart' : props.page === 'data' ? 'Select Data Source' : 'Change Chart Type'
  const { value: region, pending } = useDocValue<RangeAddress | null>(() => (existing || hit ? null : host ? docQuery<RangeAddress | null>('dataRegion') : dataRegion()), [], null)
  const { value: pivoted, pending: waiting } = useDocValue<Body | null>(() => (hit ? docCall(wb, 'charts', 'pivotChartDef', chartsCmd.pivotChartDef, [hit.sheetId, hit.pivot.id, {}], true) : null), [], null)
  const block = existing ? chartDataRange(existing) : region ? { sheet: undefined, range: region } : null
  const blockSheet = block?.sheet ? wb.getSheetByName(block.sheet)?.id : sheet.id
  const ranges = block ? [{ start: block.range.start, end: { row: Math.min(block.range.end.row, block.range.start.row + 1023), col: block.range.end.col } }] : []
  const ready = useHydrated(wb, blockSheet, ranges, block ? formatRange(block.range) : '')
  if (props.chartId && !existing) return <Modal title={title}><p>The chart no longer exists.</p></Modal>
  if (host && (pending || waiting || !ready)) return <Modal title={title}><p>Loading…</p></Modal>
  if (existing && props.page === 'data') return <SelectData chart={existing} sheetId={sheet.id} />
  return <TypeDialog title={title} sheetId={sheet.id} existing={existing} range={region} hit={hit} pivoted={pivoted} />
}

type Pick = { kind: 'recommended'; at: number } | { kind: 'variant'; id: string } | { kind: 'template'; id: string }

function TypeDialog({ title, sheetId, existing, range, hit, pivoted }: { title: string; sheetId: string; existing: ChartDef | undefined; range: RangeAddress | null; hit: PivotHit | null; pivoted: Body | null }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), sheet = wb.getSheet(sheetId)!, templates = useTemplates((s) => s.list)
  const [base] = useState<ChartDef>(() => existing ?? { id: 'preview', anchor: PREVIEW_AT, ...(pivoted ?? (range ? chartFromRange(wb, sheet, range, 'column') : { type: 'column' as const, series: [] })) })
  const pivot = !!base.pivot, refused = chartsCmd.PIVOT_CHART_TYPES_REFUSED
  const recommended = useMemo<ChartVariant[]>(() => (existing ? [] : pivot ? ['column', 'bar', 'line', 'pie'].map((id) => variantById(id)!) : range ? suggestions(recommendType(wb, sheet, range), wb, sheetId, range) : [variantById('column')!]), []) // eslint-disable-line react-hooks/exhaustive-deps
  const [page, setPage] = useState<VariantGroup | 'recommended' | 'templates'>(existing ? variantOf(existing).group : 'recommended')
  const [pick, setPick] = useState<Pick>(existing ? { kind: 'variant', id: variantOf(existing).id } : { kind: 'recommended', at: 0 })
  /** Combo: what the user changed per series. */
  const [mix, setMix] = useState<Record<number, Pick2>>(() => (existing?.type === 'combo' ? Object.fromEntries(existing.series.map((s, i) => [i, { chartType: s.chartType ?? (i ? 'line' : 'column'), secondaryAxis: !!s.secondaryAxis }])) : {}))
  const [error, setError] = useState('')

  const mixed = (def: ChartDef): ChartDef => (def.type !== 'combo' || !Object.keys(mix).length ? def : { ...def, series: def.series.map((s, i) => (mix[i] ? { ...s, chartType: mix[i].chartType, secondaryAxis: mix[i].secondaryAxis || undefined } : s)) })
  const as = (v: ChartVariant): ChartDef => {
    if (!existing && !pivot && range) {
      // A new chart: laid out for the type, as it will be inserted.
      const def = { ...base, ...chartFromRange(wb, sheet, range, v.type) }
      return { ...def, ...retype(wb, sheetId, def, v, true) }
    }
    return { ...base, ...retype(wb, sheetId, base, v, true) }
  }
  const withTemplate = (id: string): ChartDef => {
    const t = templates.find((x) => x.id === id)
    if (!t) return base
    const typed = as(defaultVariant(t.chart.type ?? 'column'))
    return { ...typed, ...applyTemplate(typed, t) }
  }
  const show = (p: Pick): ChartDef => (p.kind === 'template' ? withTemplate(p.id) : p.kind === 'recommended' ? as(recommended[p.at]) : mixed(as(variantById(p.id)!)))
  const current = show(pick), version = useDoc((s) => s.version)
  const variants = page === 'recommended' ? recommended : page === 'templates' ? [] : VARIANTS.filter((v) => v.group === page && !(pivot && refused.has(v.type)))
  // The pictures only change with the data, not with every click.
  const thumbs = useMemo(() => variants.map((v) => as(v)), [page, version]) // eslint-disable-line react-hooks/exhaustive-deps
  const groups = VARIANT_GROUPS.filter((g) => !pivot || VARIANTS.some((v) => v.group === g && !refused.has(v.type)))
  const openPage = (p: typeof page) => {
    setPage(p)
    if (p === 'recommended') setPick({ kind: 'recommended', at: 0 })
    else if (p === 'templates') { if (templates.length) setPick({ kind: 'template', id: templates[0].id }) } else setPick({ kind: 'variant', id: existing && variantOf(existing).group === p ? variantOf(existing).id : VARIANTS.find((v) => v.group === p && !(pivot && refused.has(v.type)))!.id })
  }
  const label = pick.kind === 'template' ? templates.find((t) => t.id === pick.id)?.name ?? '' : (pick.kind === 'recommended' ? recommended[pick.at] : variantById(pick.id)!).label

  const ok = (): boolean => {
    if (!existing) {
      const v = pick.kind === 'recommended' ? recommended[pick.at] : pick.kind === 'variant' ? variantById(pick.id) : undefined
      const template = pick.kind === 'template' ? pick.id : undefined, choice = { variant: v?.id, template }
      const extra = pick.kind === 'variant' && v?.type === 'combo' && Object.keys(mix).length ? { mix } : {}
      // DocumentHost: the first recommendation is decided on the host from the whole block (the
      // replica only holds a sample of it for the previews).
      if (hit) return insertChart({ ...choice, ...extra, pivot: hit }) !== null
      insertChart(pick.kind === 'recommended' && pick.at === 0 && hostFor(wb) && range ? { range } : { ...choice, ...extra, range })
      return true
    }
    const commit = (patch: Partial<ChartDef>) => {
      if (useDoc.getState().workbook !== wb) return
      objectsCmd.updateChart(wb, sheetId, existing.id, patch, { label: 'Change chart type' })
    }
    const t = pick.kind === 'template' ? templates.find((x) => x.id === pick.id) : undefined
    if (pivot && t && refused.has(t.chart.type ?? 'column')) { setError('This chart type cannot show a PivotTable.'); return false }
    const v = t ? defaultVariant(t.chart.type ?? 'column') : pick.kind === 'variant' ? variantById(pick.id)! : recommended[0]
    // Series are rebuilt from the whole block on the host, never from the previews' sample.
    void after(retype(wb, sheetId, existing, v), (patch) => {
      const def = mixed({ ...existing, ...patch })
      commit(t ? { ...patch, ...applyTemplate(def, t) } : { ...patch, series: def.series })
    })
    return true
  }

  return (
    <Modal title={title} width={760} okLabel={existing ? 'OK' : 'Insert'} onOk={ok}>
      <div className="chart-dialog">
        <div className="chart-types" role="listbox" aria-label="Chart types">
          {!existing && <TypeButton icon={Sparkles} label="Recommended" on={page === 'recommended'} pick={() => openPage('recommended')} />}
          <TypeButton icon={Save} label="Templates" on={page === 'templates'} pick={() => openPage('templates')} />
          {groups.map((g) => <TypeButton key={g} icon={ICONS[g]} label={g} on={page === g} pick={() => openPage(g)} />)}
        </div>
        <div className="chart-main">
          {page === 'templates' ? (
            templates.length ? <div className="chart-variants">{templates.map((t) => <VariantButton key={t.id} label={t.name} on={pick.kind === 'template' && pick.id === t.id} pick={() => setPick({ kind: 'template', id: t.id })} chart={pivot && refused.has(t.chart.type ?? 'column') ? base : withTemplate(t.id)} sheetId={sheetId} />)}</div>
              : <p className="cf-note">There are no templates yet. Format a chart the way you like and choose Chart Design › Save as Template.</p>
          ) : (
            <div className="chart-variants">
              {variants.map((v, i) => <VariantButton key={v.id} label={v.label} on={pick.kind === 'recommended' ? pick.at === i : pick.kind === 'variant' && pick.id === v.id} pick={() => { setMix({}); setPick(page === 'recommended' ? { kind: 'recommended', at: i } : { kind: 'variant', id: v.id }) }} chart={thumbs[i] ?? base} sheetId={sheetId} />)}
            </div>
          )}
          {!(page === 'templates' && !templates.length) && <>
            <b>{label}</b>
            <Preview chart={current} sheetId={sheetId} w={page === 'Combo' ? 360 : 480} h={page === 'Combo' ? 216 : 288} className="chart-preview" />
          </>}
          {page === 'Combo' && pick.kind === 'variant' && <Mix series={current.series} names={(i) => seriesLabel(current.series[i], i)} set={(i, p) => setMix({ ...Object.fromEntries(current.series.map((s, j) => [j, { chartType: s.chartType ?? 'column', secondaryAxis: !!s.secondaryAxis }])), [i]: p })} />}
          {!existing && !range && !hit && <div className="chart-error">Select a range of cells with data first, or insert an empty chart and use Select Data.</div>}
          {ONE_SERIES.has(current.type) && base.series.length > 1 && <p className="cf-note">This type shows one series: {seriesLabel(current.series[0], 0)}.</p>}
          {error && <div className="chart-error" role="alert">{error}</div>}
        </div>
      </div>
    </Modal>
  )
}
type Pick2 = { chartType: ChartType; secondaryAxis: boolean }

/** The best guess first, then other pictures of the same data that make sense. */
function suggestions(first: ChartType, wb: ReturnType<typeof useDoc.getState>['workbook'], sheetId: string, range: RangeAddress): ChartVariant[] {
  const sheet = wb.getSheet(sheetId)!, n = chartFromRange(wb, sheet, range, 'column').series.length, l = guessLayout(sheet, range)
  const points = (l.byColumns ? range.end.row - range.start.row + 1 - (l.headerRow ? 1 : 0) : range.end.col - range.start.col + 1 - (l.labelCol ? 1 : 0))
  const ids = first === 'scatter' ? ['scatter', 'scatterLinesMarkers', 'line', 'column'] : [first, 'column', ...(n > 1 ? ['columnStacked', 'comboSecondary'] : points <= 8 ? ['pie'] : []), 'bar', 'line', 'area']
  return [...new Set(ids)].slice(0, 6).map((id) => variantById(id)!)
}
/** A series as the lists name it: its typed name, or where the name is. */
export function seriesLabel(s: ChartSeries | undefined, i: number): string {
  const wb = useDoc.getState().workbook
  if (!s?.name) return `Series${i + 1}`
  const p = /!|^\$?[A-Z]{1,3}\$?\d+$/.test(s.name) ? parseSheetRange(s.name.replace(/^=/, '')) : null
  const v = p?.sheet ? wb.getSheetByName(p.sheet)?.getCell(p.range.start.row, p.range.start.col)?.value : undefined
  return p ? (v === null || v === undefined || v === '' ? s.name : String(v)) : s.name
}

function TypeButton({ icon: I, label, on, pick }: { icon: typeof ChartColumn; label: string; on: boolean; pick: () => void }): React.JSX.Element {
  return <button type="button" role="option" aria-selected={on} className={on ? 'active' : ''} onClick={pick}><I size={16} /> {label}</button>
}
function VariantButton({ label, on, pick, chart, sheetId }: { label: string; on: boolean; pick: () => void; chart: ChartDef; sheetId: string }): React.JSX.Element {
  return <button type="button" className={`chart-variant ${on ? 'active' : ''}`} title={label} aria-label={label} aria-pressed={on} onClick={pick}><Preview chart={chart} sheetId={sheetId} w={92} h={56} className="chart-thumb" /><span>{label}</span></button>
}

const MIX_TYPES: [ChartType, string][] = [['column', 'Column'], ['line', 'Line'], ['area', 'Area']]
function Mix({ series, names, set }: { series: ChartSeries[]; names: (i: number) => string; set: (i: number, p: Pick2) => void }): React.JSX.Element {
  return (
    <div className="chart-mix">
      <table>
        <thead><tr><th>Series</th><th>Chart type</th><th>Secondary axis</th></tr></thead>
        <tbody>{series.map((s, i) => { const type = s.chartType ?? 'column', secondary = !!s.secondaryAxis; return (
          <tr key={i}>
            <td>{names(i)}</td>
            <td><select aria-label={`Type of ${names(i)}`} value={type} onChange={(e) => set(i, { chartType: e.target.value as ChartType, secondaryAxis: secondary })}>{MIX_TYPES.map(([t, l]) => <option key={t} value={t}>{l}</option>)}</select></td>
            <td><input type="checkbox" aria-label={`${names(i)} on the secondary axis`} checked={secondary} onChange={(e) => set(i, { chartType: type, secondaryAxis: e.target.checked })} /></td>
          </tr>) })}</tbody>
      </table>
    </div>
  )
}

// --- Select Data -------------------------------------------------------------

const xy = (t: ChartType) => t === 'scatter' || t === 'bubble'
const eq = (s: string | undefined) => (s ? `=${s.replace(/^=/, '')}` : '')
const bare = (s: string) => s.trim().replace(/^=/, '')

function SelectData({ chart, sheetId }: { chart: ChartDef; sheetId: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const [draft, setDraft] = useState(chart), [at, setAt] = useState(0), [error, setError] = useState<string | null>(null)
  const [rangeText, setRangeText] = useState(() => chartRangeText(chart)), [applied, setApplied] = useState(rangeText)
  const pivot = !!draft.pivot, cur: ChartSeries | undefined = draft.series[at], plotXY = xy(draft.type), one = ONE_SERIES.has(draft.type)
  const put = (series: ChartSeries[], next = at) => { const d = { ...draft, series }; setDraft(d); const t = chartRangeText(d); setRangeText(t); setApplied(t); setAt(Math.max(0, Math.min(next, series.length - 1))); setError(null) }
  const patch = (p: Partial<ChartSeries>) => put(draft.series.map((s, i) => (i === at ? { ...s, ...p } : s)))

  /** Lay the series out again from the range; keeps the formatting of the series by position. */
  const applyRange = (byColumns?: boolean): Maybe<ChartDef | null> => after(chartWithRange(wb, sheetId, draft, rangeText, byColumns), (next) => {
    if (typeof next === 'string') { setError(next); return null }
    const d = { ...next, series: keepLooks(draft.series, next.series) }
    setDraft(d); setApplied(rangeText); setAt(0); setError(null)
    return d
  })
  const commit = (d: ChartDef) => {
    if (useDoc.getState().workbook !== wb) return
    const { series, blanks, plotHidden } = d
    if (JSON.stringify([series, blanks, plotHidden]) === JSON.stringify([chart.series, chart.blanks, chart.plotHidden])) return
    objectsCmd.updateChart(wb, sheetId, chart.id, { ...(pivot ? {} : { series }), blanks, plotHidden }, { label: 'Select data' })
  }
  const check = (d: ChartDef): string | null => {
    if (pivot) return null
    for (const [i, s] of d.series.entries()) {
      const bad = badRef(wb, s.values, plotXY ? 'Y values' : 'series values') ?? (s.xValues ? badRef(wb, s.xValues, 'X values') : null) ?? (s.sizes ? badRef(wb, s.sizes, 'bubble sizes') : null) ?? (s.categories ? badRef(wb, s.categories, 'category labels') : null)
      if (bad) { setAt(i); return bad }
    }
    return null
  }
  const ok = (): boolean => {
    if (rangeText !== applied && rangeText.trim()) {
      // Enter in the range field: commit exactly what was validated now, not the previous draft.
      const next = applyRange()
      if (isPromise(next)) { void next.then((n) => { if (n) { commit(n); closeDialog() } }); return false }
      if (!next) return false
      commit(next as ChartDef)
      return true
    }
    const bad = check(draft)
    if (bad) { setError(bad); return false }
    commit(draft)
    return true
  }
  const move = (d: -1 | 1) => { const s = [...draft.series], j = at + d; [s[at], s[j]] = [s[j], s[at]]; put(s, j) }
  const cats = draft.series.find((s) => s.categories)?.categories

  return (
    <Modal title="Select Data Source" width={760} onOk={ok}>
      <div className="select-data">
        <div className="select-data-form">
          {pivot ? <p className="cf-note">This is a PivotChart: its series come from the PivotTable. Change the PivotTable&apos;s fields or filters to change them.</p> : (
            <div className="select-data-range">
              <label htmlFor="sd-range">Chart data range:</label>
              <input id="sd-range" className="mono" value={rangeText} placeholder={applied ? '=Sheet1!$A$1:$C$5' : 'The series come from several places'} spellCheck={false} onChange={(e) => setRangeText(e.target.value)} onBlur={() => { if (rangeText !== applied && rangeText.trim()) void applyRange() }} />
              <button type="button" className="btn" disabled={!rangeText.trim()} onClick={() => void applyRange(!seriesByColumns(draft))}>Switch Row/Column</button>
            </div>
          )}
          <fieldset disabled={pivot}>
            <legend>Series</legend>
            <div className="select-data-series">
              <div className="sd-list" role="listbox" aria-label="Series">
                {draft.series.map((s, i) => <button type="button" key={i} role="option" aria-selected={i === at} className={i === at ? 'active' : ''} onClick={() => setAt(i)}>{seriesLabel(s, i)}</button>)}
                {!draft.series.length && <span className="cf-note">No series yet.</span>}
              </div>
              <div className="sd-buttons">
                <button type="button" className="icon-btn" aria-label="Add series" title="Add series" onClick={() => put([...draft.series, { values: '{1}', ...(plotXY ? {} : cats ? { categories: cats } : {}) }], draft.series.length)}><Plus size={14} /></button>
                <button type="button" className="icon-btn" aria-label="Remove series" title="Remove series" disabled={draft.series.length < 2} onClick={() => put(draft.series.filter((_, i) => i !== at))}><Trash2 size={14} /></button>
                <button type="button" className="icon-btn" aria-label="Move series up" title="Move up" disabled={at < 1} onClick={() => move(-1)}><ArrowUp size={14} /></button>
                <button type="button" className="icon-btn" aria-label="Move series down" title="Move down" disabled={at >= draft.series.length - 1} onClick={() => move(1)}><ArrowDown size={14} /></button>
              </div>
            </div>
            {cur && !pivot && (
              <div className="sd-fields" key={at}>
                <Ref label="Series name" value={/!|^\$?[A-Z]{1,3}\$?\d+$/.test(cur.name ?? '') ? eq(cur.name) : cur.name ?? ''} hint="Text or =Sheet1!$B$1" set={(v) => patch({ name: v.trim() ? (v.trim().startsWith('=') ? bare(v) : v.trim()) : undefined })} />
                {plotXY && <Ref label="X values" value={eq(cur.xValues)} hint="=Sheet1!$A$2:$A$9" set={(v) => patch({ xValues: bare(v) || undefined })} />}
                <Ref label={plotXY ? 'Y values' : 'Series values'} value={eq(cur.values)} hint="=Sheet1!$B$2:$B$9" set={(v) => patch({ values: bare(v) })} />
                {draft.type === 'bubble' && <Ref label="Bubble sizes" value={eq(cur.sizes)} hint="=Sheet1!$C$2:$C$9" set={(v) => patch({ sizes: bare(v) || undefined })} />}
                {!plotXY && <Ref label={PIE_TYPES.has(draft.type) ? 'Slice labels' : 'Category labels'} value={eq(cats)} hint="=Sheet1!$A$2:$A$9" set={(v) => put(draft.series.map((s) => ({ ...s, categories: bare(v) || undefined })))} />}
              </div>
            )}
            {one && draft.series.length > 1 && <p className="cf-note">This chart type shows the first series only.</p>}
          </fieldset>
          <fieldset>
            <legend>Hidden and Empty Cells</legend>
            <label className="sd-row">Show empty cells as:
              <select value={draft.blanks ?? 'gap'} onChange={(e) => setDraft({ ...draft, blanks: e.target.value === 'gap' ? undefined : (e.target.value as 'zero' | 'span') })}><option value="gap">Gaps</option><option value="zero">Zero</option><option value="span">Connect data points with line</option></select>
            </label>
            <label className="check"><input type="checkbox" checked={!!draft.plotHidden} onChange={(e) => setDraft({ ...draft, plotHidden: e.target.checked || undefined })} /> Show data in hidden rows and columns</label>
          </fieldset>
          {error && <div className="chart-error" role="alert">{error}</div>}
        </div>
        <Preview chart={draft} sheetId={sheetId} w={330} h={198} className="chart-preview" />
      </div>
    </Modal>
  )
}

function Ref({ label, value, hint, set }: { label: string; value: string; hint: string; set: (v: string) => void }): React.JSX.Element {
  return <label className="sd-row"><span>{label}:</span><input className="mono" value={value} placeholder={hint} spellCheck={false} onChange={(e) => set(e.target.value)} /></label>
}

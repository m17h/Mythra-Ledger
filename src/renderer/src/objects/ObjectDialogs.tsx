/**
 * Insert Chart / Format Chart dialog (type picker with live previews, design options, data range)
 * and the Create Sparklines dialog. Both use the shared Modal (motion: dialog + fade).
 */
import { useMemo, useState } from 'react'
import { BarChart3, ChartArea, ChartColumn, ChartLine, ChartPie, ChartScatter, CircleDot, Donut, Hexagon, Layers, Sparkles, TrendingUp } from 'lucide-react'
import { formatRange, parseSheetRange, type RangeAddress } from '@core/model/address'
import type { ChartDef, ChartType, SparklineType } from '@core/model/types'
import { chartFromRange, recommendType, seriesByColumns, DEFAULT_CHART_H, DEFAULT_CHART_W } from '@core/charts/fromRange'
import { PALETTES } from '@core/charts/palette'
import { objectsCmd } from '../host/cmd'
const { updateChart } = objectsCmd
import { sparklinesCmd } from '../host/cmd'
const { addSparklines } = sparklinesCmd
import { Modal, Field, closeDialog } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { dataRegion } from '../commands/actions'
import { chartDataRange } from '@core/charts/fromRange'
import { hostFor } from '../host/current'
import { docQuery } from '../host/route'
import { useDocValue, useHydrated } from '../host/useDocValue'
import { ChartView } from './LazyChartView'
import { CHART_TYPE_LABELS, chartDef, chartRangeText, chartWithRange, insertChart } from './objectActions'
import { after, type Maybe } from '../host/route'

type Variant = { label: string; stacked: ChartDef['stacked'] }
const STACKS: Variant[] = [
  { label: 'Clustered', stacked: 'none' },
  { label: 'Stacked', stacked: 'stacked' },
  { label: '100% Stacked', stacked: 'percent' }
]
const TYPES: { type: ChartType | 'recommended'; icon: typeof ChartColumn }[] = [
  { type: 'recommended', icon: Sparkles },
  { type: 'column', icon: ChartColumn },
  { type: 'bar', icon: BarChart3 },
  { type: 'line', icon: ChartLine },
  { type: 'area', icon: ChartArea },
  { type: 'pie', icon: ChartPie },
  { type: 'doughnut', icon: Donut },
  { type: 'scatter', icon: ChartScatter },
  { type: 'bubble', icon: CircleDot },
  { type: 'radar', icon: Hexagon },
  { type: 'stock', icon: TrendingUp },
  { type: 'combo', icon: Layers }
]
const stackable = (t: ChartType) => t === 'column' || t === 'bar' || t === 'line' || t === 'area'

function variantLabel(t: ChartType, v: Variant): string {
  const base = CHART_TYPE_LABELS[t]
  if (t === 'line' || t === 'area') return v.stacked === 'none' ? base : `${v.stacked === 'percent' ? '100% Stacked' : 'Stacked'} ${base}`
  return `${v.label} ${base}`
}

function Preview({ chart, sheetId, w, h, className }: { chart: ChartDef; sheetId: string; w: number; h: number; className: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const version = useDoc((s) => s.version)
  return (
    <div className={className} style={{ width: w, height: h }}>
      <ChartView wb={wb} sheetId={sheetId} chart={chart} width={DEFAULT_CHART_W} height={DEFAULT_CHART_H} pxWidth={w} pxHeight={h} version={version} />
    </div>
  )
}

const dummyAnchor = { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } }

type ChartDialogProps = { sheetId: string; chartId?: string; page?: 'type' | 'design' | 'data' }

/**
 * DocumentHost gate: the chart's data block (or the selection's data region) is hydrated into the
 * replica first, since series layout and previews read it synchronously while the dialog renders.
 */
export function ChartDialog(props: ChartDialogProps): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const host = hostFor(wb)
  const sheet = wb.getSheet(props.sheetId) ?? wb.sheets[0]
  const existing = props.chartId ? sheet.props.charts.find((c) => c.id === props.chartId) : undefined
  const { value: region, pending } = useDocValue<RangeAddress | null | undefined>(() => (host && !existing ? docQuery<RangeAddress | null>('dataRegion') : undefined), [], undefined)
  const block = existing ? chartDataRange(existing) : region ? { sheet: undefined, range: region } : null
  const blockSheet = block?.sheet ? wb.getSheetByName(block.sheet)?.id : sheet.id
  const ranges = block ? [{ start: block.range.start, end: { row: Math.min(block.range.end.row, block.range.start.row + 1023), col: block.range.end.col } }] : []
  const ready = useHydrated(wb, blockSheet, ranges, block ? formatRange(block.range) : '')
  if (host && (pending || !ready)) return <Modal title="Chart"><p>Loading…</p></Modal>
  return <ChartDialogBody {...props} initialRange={host && !existing ? region ?? null : undefined} />
}

function ChartDialogBody(props: ChartDialogProps & { initialRange?: RangeAddress | null }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheet = wb.getSheet(props.sheetId) ?? wb.sheets[0]
  const existing = props.chartId ? sheet.props.charts.find((c) => c.id === props.chartId) : undefined
  const editing = !!existing
  const [range] = useState<RangeAddress | null>(() => (editing ? null : props.initialRange !== undefined ? props.initialRange : dataRegion()))
  const recommended = useMemo<ChartType>(() => (range ? recommendType(wb, sheet, range) : 'column'), [wb, sheet, range])
  const [page, setPage] = useState<'type' | 'design' | 'data'>(editing ? props.page ?? 'type' : 'type')
  const [pick, setPick] = useState<ChartType | 'recommended'>(existing ? existing.type : 'recommended')
  const [stacked, setStacked] = useState<ChartDef['stacked']>(existing?.stacked ?? 'none')
  const [draft, setDraft] = useState<ChartDef>(() => existing ?? { id: 'preview', anchor: dummyAnchor, ...(range ? chartFromRange(wb, sheet, range, recommended) : { type: 'column', series: [] }) })
  const [rangeText, setRangeText] = useState(() => (existing ? chartRangeText(existing) : ''))
  const [byCols, setByCols] = useState(() => (existing ? seriesByColumns(existing) : true))
  const [error, setError] = useState<string | null>(null)

  const effType: ChartType = pick === 'recommended' ? recommended : pick
  /** Draft re-typed for the type page (series rebuilt for scatter/bubble/combo when we have a block). */
  const typed = (t: ChartType, st: ChartDef['stacked']): ChartDef => {
    const block = range ?? (existing ? parseSheetRange(chartRangeText(existing).replace(/^=/, ''))?.range ?? null : null)
    const srcSheet = existing ? (parseSheetRange(chartRangeText(existing).replace(/^=/, ''))?.sheet ? wb.getSheetByName(parseSheetRange(chartRangeText(existing).replace(/^=/, ''))!.sheet!) : sheet) : sheet
    const rebuild = block && srcSheet && (!existing || t === 'scatter' || t === 'bubble' || t === 'combo' || draft.type === 'scatter' || draft.type === 'bubble')
    const series = rebuild ? chartFromRange(wb, srcSheet!, block!, t, existing ? { byColumns: byCols } : {}).series : draft.series.map((s) => ({ ...s, chartType: undefined }))
    return { ...draft, type: t, stacked: stackable(t) ? st : 'none', series }
  }
  const current = page === 'type' ? typed(effType, stacked) : draft

  /** `override`: a draft computed in this same event (state updates are not visible yet). */
  const ok = (override?: ChartDef) => {
    if (!editing) {
      // DocumentHost: "Recommended" is decided on the host from the whole block (the replica only
      // holds a sample of it for the previews).
      insertChart({ type: pick === 'recommended' && hostFor(wb) ? undefined : effType, stacked: stackable(effType) ? stacked : 'none', range })
      return
    }
    if (!override && page === 'type' && hostFor(wb)) {
      // Series rebuilt from the whole block on the host, never the previews' sample.
      const t = typed(effType, stacked)
      const block = existing ? parseSheetRange(chartRangeText(existing).replace(/^=/, '')) : null
      const src = block ? (block.sheet ? wb.getSheetByName(block.sheet) : sheet) : undefined
      const rebuild = !!(block && src && (effType === 'scatter' || effType === 'bubble' || effType === 'combo' || draft.type === 'scatter' || draft.type === 'bubble'))
      const commit = (next: ChartDef) => {
        const { id: _id, anchor: _a, z: _z, ...patch } = next
        void _id; void _a; void _z
        if (useDoc.getState().workbook === wb) updateChart(wb, props.sheetId, existing!.id, patch, { label: 'Format chart' })
      }
      if (rebuild) void after(chartDef(wb, src!, block!.range, effType, { byColumns: byCols }), (def) => commit({ ...t, series: def.series }))
      else commit(t)
      return
    }
    const next = override ?? (page === 'type' ? typed(effType, stacked) : draft)
    const { id: _id, anchor: _a, z: _z, ...patch } = next
    void _id
    void _a
    void _z
    updateChart(wb, props.sheetId, existing!.id, patch, { label: 'Format chart' })
  }

  /** Validate the typed range and rebuild the draft's series; returns the new draft (or null). */
  const applyRange = (cols = byCols): Maybe<ChartDef | null> => after(chartWithRange(wb, sheet.id, draft, rangeText, cols), (next) => {
    if (typeof next === 'string') {
      setError(next)
      return null
    }
    setError(null)
    setDraft(next)
    return next
  })

  const typePage = (
    <div className="chart-dialog">
      <div className="chart-types" role="listbox" aria-label="Chart types">
        {TYPES.filter((t) => !editing || t.type !== 'recommended').map(({ type, icon: Icon }) => (
          <button key={type} role="option" aria-selected={pick === type} className={pick === type ? 'active' : ''} onClick={() => setPick(type)}>
            <Icon size={16} /> {type === 'recommended' ? 'Recommended' : CHART_TYPE_LABELS[type]}
          </button>
        ))}
      </div>
      <div className="chart-main">
        <b>{pick === 'recommended' ? `Recommended: ${stackable(effType) ? variantLabel(effType, STACKS.find((s) => s.stacked === stacked) ?? STACKS[0]) : CHART_TYPE_LABELS[effType]}` : stackable(effType) ? variantLabel(effType, STACKS.find((s) => s.stacked === stacked) ?? STACKS[0]) : CHART_TYPE_LABELS[effType]}</b>
        {stackable(effType) && (
          <div className="chart-variants">
            {STACKS.map((v) => (
              <button key={v.label} className={`chart-variant ${stacked === v.stacked ? 'active' : ''}`} title={variantLabel(effType, v)} onClick={() => setStacked(v.stacked)}>
                <Preview chart={typed(effType, v.stacked)} sheetId={props.sheetId} w={128} h={77} className="chart-thumb" />
                <span>{v.label}</span>
              </button>
            ))}
          </div>
        )}
        <Preview chart={current} sheetId={props.sheetId} w={420} h={252} className="chart-preview" />
        {!editing && !range && <div className="chart-error">Select a range of cells with data first, or insert an empty chart and use Select Data.</div>}
      </div>
    </div>
  )

  const set = (patch: Partial<ChartDef>) => setDraft({ ...draft, ...patch })
  const designPage = (
    <div className="chart-dialog" style={{ gridTemplateColumns: '220px 1fr' }}>
      <div className="chart-options">
        <span>Title</span>
        <input aria-label="Chart title" value={draft.title ?? ''} placeholder="(automatic)" onChange={(e) => set({ title: e.target.value === '' ? undefined : e.target.value })} />
        <span />
        <label><input type="checkbox" checked={draft.title !== ''} onChange={(e) => set({ title: e.target.checked ? undefined : '' })} /> Show title</label>
        <span>Legend</span>
        <select aria-label="Legend position" value={draft.legend ?? 'auto'} onChange={(e) => set({ legend: e.target.value === 'auto' ? undefined : (e.target.value as ChartDef['legend']) })}>
          <option value="auto">Automatic</option>
          <option value="none">None</option>
          <option value="right">Right</option>
          <option value="top">Top</option>
          <option value="left">Left</option>
          <option value="bottom">Bottom</option>
        </select>
        <span>Horizontal axis</span>
        <input aria-label="Horizontal axis title" value={draft.xAxisTitle ?? ''} placeholder="No title" onChange={(e) => set({ xAxisTitle: e.target.value || undefined })} />
        <span>Vertical axis</span>
        <input aria-label="Vertical axis title" value={draft.yAxisTitle ?? ''} placeholder="No title" onChange={(e) => set({ yAxisTitle: e.target.value || undefined })} />
        <span>Colors</span>
        <select aria-label="Colors" value={draft.palette ?? 'office'} onChange={(e) => set({ palette: e.target.value, series: draft.series.map((s) => ({ ...s, color: undefined })) })}>
          {PALETTES.map((p) => (
            <option key={p.id} value={p.id}>{p.label}</option>
          ))}
        </select>
        <label className="wide"><input type="checkbox" checked={!!draft.dataLabels} onChange={(e) => set({ dataLabels: e.target.checked })} /> Data labels</label>
        <label className="wide"><input type="checkbox" checked={draft.gridlines !== false} onChange={(e) => set({ gridlines: e.target.checked })} /> Gridlines</label>
        {(draft.type === 'line' || draft.type === 'combo') && (
          <label className="wide"><input type="checkbox" checked={draft.style?.markers === true} onChange={(e) => set({ style: { ...draft.style, markers: e.target.checked } })} /> Line markers</label>
        )}
        {draft.type === 'scatter' && (
          <label className="wide"><input type="checkbox" checked={draft.style?.lines === true} onChange={(e) => set({ style: { ...draft.style, lines: e.target.checked } })} /> Connect points with lines</label>
        )}
      </div>
      <Preview chart={draft} sheetId={props.sheetId} w={380} h={228} className="chart-preview" />
    </div>
  )

  const dataPage = (
    <div className="chart-dialog" style={{ gridTemplateColumns: '240px 1fr' }}>
      <div className="chart-options">
        <span className="wide">Chart data range</span>
        <input className="wide" aria-label="Chart data range" value={rangeText} placeholder="=Sheet1!$A$1:$C$5" onChange={(e) => setRangeText(e.target.value)} onBlur={() => rangeText && applyRange()} />
        <span className="wide">Series in</span>
        <label className="wide"><input type="radio" name="seriesIn" checked={byCols} onChange={() => { setByCols(true); if (rangeText) applyRange(true) }} /> Columns</label>
        <label className="wide"><input type="radio" name="seriesIn" checked={!byCols} onChange={() => { setByCols(false); if (rangeText) applyRange(false) }} /> Rows</label>
        <span className="wide">Series</span>
        <ul className="wide" style={{ margin: 0, paddingLeft: 18, maxHeight: 120, overflow: 'auto' }}>
          {draft.series.map((s, i) => (
            <li key={i} title={s.values}>{s.name ?? `Series${i + 1}`} — {s.values}</li>
          ))}
        </ul>
        {error && <div className="wide chart-error">{error}</div>}
      </div>
      <Preview chart={draft} sheetId={props.sheetId} w={360} h={216} className="chart-preview" />
    </div>
  )

  return (
    <Modal title={editing ? 'Format Chart' : 'Insert Chart'} width={editing ? 680 : 640} okLabel={editing ? 'OK' : 'Insert'} onOk={() => {
      if (page === 'data' && rangeText) {
        // Enter in the range field: commit exactly what was validated now, not the previous draft.
        const next = applyRange()
        if (next instanceof Promise) {
          // DocumentHost: the range is laid out on the host; close once it's applied.
          void next.then((n) => { if (n) { ok(n); closeDialog() } })
          return false
        }
        if (!next) return false
        ok(next)
        return true
      }
      ok()
      return true
    }}>
      {editing && (
        <div className="chart-dialog-tabs" role="tablist">
          {(['type', 'design', 'data'] as const).map((p) => (
            <button key={p} role="tab" aria-selected={page === p} className={page === p ? 'active' : ''} onClick={() => {
              if (page === 'type') setDraft(typed(effType, stacked))
              setPage(p)
            }}>
              {p === 'type' ? 'Chart Type' : p === 'design' ? 'Design' : 'Data'}
            </button>
          ))}
        </div>
      )}
      {page === 'type' ? typePage : page === 'design' ? designPage : dataPage}
    </Modal>
  )
}

const SPARK_LABELS: Record<SparklineType, string> = { line: 'Line', column: 'Column', winLoss: 'Win/Loss' }

export function SparklineDialog({ sparkType }: { sparkType: SparklineType }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  const r = sel.ranges[sel.ranges.length - 1]
  const multi = r.start.row !== r.end.row || r.start.col !== r.end.col
  const [data, setData] = useState(multi ? formatRange(r) : '')
  const [location, setLocation] = useState(() => {
    if (!multi) return formatRange({ start: sel.active, end: sel.active })
    const rows = r.end.row - r.start.row + 1
    // One sparkline per row, in the column right of the data (Excel users' usual layout).
    return rows > 1 || r.start.col !== r.end.col
      ? formatRange({ start: { row: r.start.row, col: r.end.col + 1 }, end: { row: r.end.row, col: r.end.col + 1 } })
      : formatRange({ start: { row: r.start.row, col: r.end.col + 1 }, end: { row: r.start.row, col: r.end.col + 1 } })
  })
  const [type, setType] = useState<SparklineType>(sparkType)
  const [error, setError] = useState<string | null>(null)
  return (
    <Modal
      title="Create Sparklines"
      width={380}
      onOk={() => {
        const loc = parseSheetRange(location.replace(/^=/, ''))
        if (!loc || (loc.sheet && wb.getSheetByName(loc.sheet)?.id !== sheetId)) {
          setError('The location reference is not valid. Choose cells on this sheet.')
          return false
        }
        try {
          addSparklines(wb, sheetId, type, data, loc.range)
          // Like Excel: select the new sparklines and show the Sparkline tab.
          useDoc.getState().setSelection({ active: loc.range.start, ranges: [loc.range] })
          useUi.getState().set({ ribbonTab: 'sparkline' })
        } catch (e) {
          setError(e instanceof Error ? e.message : String(e))
          return false
        }
      }}
    >
      <div className="spark-dialog">
        <Field label="Type">
          <select value={type} onChange={(e) => setType(e.target.value as SparklineType)}>
            {(Object.keys(SPARK_LABELS) as SparklineType[]).map((t) => (
              <option key={t} value={t}>{SPARK_LABELS[t]}</option>
            ))}
          </select>
        </Field>
        <Field label="Data Range">
          <input autoFocus value={data} onChange={(e) => setData(e.target.value)} placeholder="A2:L5" />
        </Field>
        <Field label="Location Range">
          <input value={location} onChange={(e) => setLocation(e.target.value)} placeholder="M2:M5" />
        </Field>
        {error && <div className="chart-error">{error}</div>}
      </div>
    </Modal>
  )
}

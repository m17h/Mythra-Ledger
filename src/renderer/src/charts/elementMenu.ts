/**
 * Add Chart Element: which elements a chart can have, whether they are on, and Excel's choices for
 * each. The + button beside the chart and Chart Design › Add Chart Element are made from this list.
 */
import { abilities, axisName, axisTitleOf, labelPositions, patchAxis, patchSeries, setAxisTitle, type ChartPatch } from '@core/charts/edit'
import { seriesLabels } from '@core/charts/labels'
import { chartTitle, legendPosition } from '@core/charts/scene'
import type { AxisId, DataLabels, ErrorBars, LabelPosition, Trendline } from '@core/charts/types'
import type { ChartDef } from '@core/model/types'
import type { MenuItem } from '../state/ui'
import type { ShownChart } from './state'

export interface ElementGroup {
  id: string
  label: string
  on: boolean
  /** The change the check box makes. */
  toggle(on: boolean): ChartPatch
  items: MenuItem[]
  /** Element whose options "More Options…" shows. */
  open?: string
}

export const POSITION_LABELS: Record<LabelPosition, string> = { center: 'Center', insideEnd: 'Inside End', insideBase: 'Inside Base', outsideEnd: 'Outside End', above: 'Above', below: 'Below', left: 'Left', right: 'Right', bestFit: 'Best Fit' }
const LEGEND = { right: 'Right', top: 'Top', left: 'Left', bottom: 'Bottom' } as const
export const TREND_LABELS: Record<Trendline['type'], string> = { exponential: 'Exponential', linear: 'Linear', logarithmic: 'Logarithmic', polynomial: 'Polynomial', power: 'Power', movingAverage: 'Moving Average' }

const without = <T extends object, K extends keyof T>(o: T, k: K): Omit<T, K> => { const { [k]: _gone, ...rest } = o; void _gone; return rest }

/**
 * `k`: the series that is selected, for elements that belong to one (trendlines, error bars, labels);
 * without one they are added to every series.
 */
export function elementGroups(def: ChartDef, shown: ShownChart | undefined, k: number | undefined, edit: (label: string, patch: ChartPatch) => void, more: (element: string) => void): ElementGroup[] {
  const can = abilities(def), out: ElementGroup[] = []
  const each = (fn: (d: ChartDef, i: number) => ChartPatch): ChartPatch => { let d = def; def.series.forEach((_, i) => { if (k === undefined || i === k) d = { ...d, ...fn(d, i) } }); return { series: d.series } }
  const options = (element: string | undefined, label = 'More Options…'): MenuItem[] => (element ? [{ separator: true }, { label, action: () => more(element) }] : [])
  const item = (what: string, label: string, checked: boolean, patch: () => ChartPatch): MenuItem => ({ label, checked, action: () => edit(what, patch()) })
  const first = k ?? 0

  if (can.axes.length) {
    const on = (a: AxisId) => (a === 'cat2' ? def.axes?.cat2?.hidden === false : def.axes?.[a]?.hidden !== true)
    out.push({
      id: 'axes', label: 'Axes', on: can.axes.some(on), open: `axis:${can.axes[0]}`,
      toggle: (v) => { let d = def; for (const a of can.axes) if (a !== 'cat2' || !v) d = { ...d, ...patchAxis(d, a, { hidden: v ? undefined : a === 'cat2' ? undefined : true }) }; return { axes: d.axes } },
      items: [...can.axes.map((a) => item('Axes', axisName(def, a), on(a), () => patchAxis(def, a, { hidden: a === 'cat2' ? (on(a) ? undefined : false) : on(a) ? true : undefined }))), ...options(`axis:${can.axes[0]}`)]
    })
    if (def.type !== 'radar' && def.type !== 'funnel') {
      const has = (a: AxisId) => !!axisTitleOf(def, a) || !!def.axes?.[a]?.titleRef, list = can.axes.filter((a) => a !== 'cat2' || on(a))
      out.push({
        id: 'axisTitles', label: 'Axis Titles', on: list.some(has), open: list.find(has) ? `axisTitle:${list.find(has)}` : undefined,
        toggle: (v) => { let d = def; for (const a of v ? list.filter((x) => x === 'cat' || x === 'val') : list) d = { ...d, ...setAxisTitle(d, a, v ? axisTitleOf(d, a) || 'Axis Title' : undefined) }; return { axes: d.axes, xAxisTitle: d.xAxisTitle, yAxisTitle: d.yAxisTitle } },
        items: [...list.map((a) => item('Axis titles', axisName(def, a), has(a), () => setAxisTitle(def, a, has(a) ? undefined : 'Axis Title'))), ...options(list.find(has) && `axisTitle:${list.find(has)}`)]
      })
    }
  }
  const title = shown ? !!chartTitle(def, shown.data) : def.title !== ''
  const above = (overlay: boolean): ChartPatch => ({ title: def.title || (def.pivot && !def.title ? 'Chart Title' : undefined), titleLayout: undefined, titleOverlay: overlay || undefined })
  out.push({
    id: 'title', label: 'Chart Title', on: title, open: title ? 'title' : undefined, toggle: (v) => (v ? above(false) : { title: '', titleRef: undefined }),
    items: [item('Chart title', 'None', !title, () => ({ title: '', titleRef: undefined })), item('Chart title', 'Above Chart', title && !def.titleOverlay, () => above(false)), item('Chart title', 'Centered Overlay', title && !!def.titleOverlay, () => above(true)), ...options(title ? 'title' : undefined)]
  })
  if (can.labels) {
    const l = seriesLabels(def, first), any = def.series.some((_, i) => (k === undefined || i === k) && seriesLabels(def, i)), places = labelPositions(def, first)
    const set = (position?: LabelPosition) => (): ChartPatch => each((d, i) => patchSeries(d, i, { labels: { ...(without((d.series[i].labels || {}) as DataLabels, 'position')), ...(position ? { position } : {}) } }))
    const none = (): ChartPatch => (k === undefined ? { dataLabels: undefined, series: def.series.map((s) => without(s, 'labels')) } : patchSeries(def, k, { labels: false }))
    out.push({
      id: 'labels', label: 'Data Labels', on: any, open: any ? `labels:${first}` : undefined, toggle: (v) => (v ? set()() : none()),
      items: [item('Data labels', 'None', !any, none), ...(places.length ? places.map((p) => item('Data labels', POSITION_LABELS[p], any && l?.position === p, set(p))) : [item('Data labels', 'Show', any, set())]), ...options(any ? `labels:${first}` : undefined)]
    })
  }
  if (can.dataTable) out.push({
    id: 'table', label: 'Data Table', on: !!def.dataTable, open: def.dataTable ? 'table' : undefined, toggle: (v) => ({ dataTable: v ? { keys: true } : undefined }),
    items: [item('Data table', 'None', !def.dataTable, () => ({ dataTable: undefined })), item('Data table', 'With Legend Keys', !!def.dataTable?.keys, () => ({ dataTable: { ...def.dataTable, keys: true } })), item('Data table', 'No Legend Keys', !!def.dataTable && !def.dataTable.keys, () => ({ dataTable: { ...def.dataTable, keys: false } })), ...options(def.dataTable ? 'table' : undefined)]
  })
  if (can.errorBars) {
    const now = def.series[first]?.errorBars?.[0], add = (type: ErrorBars['type'], value?: number) => (): ChartPatch => each((d, i) => patchSeries(d, i, { errorBars: [{ ...(def.type === 'scatter' || def.type === 'bubble' ? { axis: 'y' as const } : {}), show: 'both', type, ...(value !== undefined ? { value } : {}) }] }))
    const none = () => each((d, i) => patchSeries(d, i, { errorBars: undefined })), any = def.series.some((s, i) => (k === undefined || i === k) && s.errorBars?.length)
    const at = def.series.findIndex((s, i) => (k === undefined || i === k) && s.errorBars?.length)
    out.push({
      id: 'error', label: 'Error Bars', on: any, open: any ? `error:${at}:0` : undefined, toggle: (v) => (v ? add('stdErr')() : none()),
      items: [item('Error bars', 'None', !any, none), item('Error bars', 'Standard Error', now?.type === 'stdErr', add('stdErr')), item('Error bars', 'Percentage', now?.type === 'percent', add('percent', 5)), item('Error bars', 'Standard Deviation', now?.type === 'stdDev', add('stdDev', 1)), ...options(any ? `error:${at}:0` : undefined)]
    })
  }
  if (can.gridlines) {
    const both = can.axes.includes('cat') && def.type !== 'radar', major = (a: AxisId) => (a === 'val' ? def.gridlines !== false : !!def.axes?.[a]?.majorGrid)
    const setMajor = (a: AxisId, v: boolean): ChartPatch => (a === 'val' ? { gridlines: v ? undefined : false } : patchAxis(def, a, { majorGrid: v || undefined }))
    const list: AxisId[] = both ? ['val', 'cat'] : ['val'], at = list.find(major)
    out.push({
      id: 'grid', label: 'Gridlines', on: major('val') || major('cat'), open: at && `grid:${at}`, toggle: (v) => ({ gridlines: v ? undefined : false, axes: v ? def.axes : { ...patchAxis({ ...def, ...patchAxis(def, 'cat', { majorGrid: undefined, minorGrid: undefined }) }, 'val', { minorGrid: undefined }).axes } }),
      items: [...list.map((a) => item('Gridlines', `${axisName(def, a)}: Major`, major(a), () => setMajor(a, !major(a)))), ...(can.scale && def.type !== 'radar' ? list.map((a) => item('Gridlines', `${axisName(def, a)}: Minor`, !!def.axes?.[a]?.minorGrid, () => patchAxis(def, a, { minorGrid: !def.axes?.[a]?.minorGrid || undefined }))) : []), ...options(at && `grid:${at}`)]
    })
  }
  if (can.legend) {
    const pos = shown ? legendPosition(def, shown.data) : def.legend ?? 'none'
    const set = (p: ChartDef['legend']) => (): ChartPatch => ({ legend: p, legendLayout: undefined, ...(p === 'none' ? {} : { legendOverlay: undefined }) })
    out.push({
      id: 'legend', label: 'Legend', on: pos !== 'none', open: pos !== 'none' ? 'legend' : undefined, toggle: (v) => set(v ? 'bottom' : 'none')(),
      items: [item('Legend', 'None', pos === 'none', set('none')), ...(Object.keys(LEGEND) as (keyof typeof LEGEND)[]).map((p) => item('Legend', LEGEND[p], pos === p, set(p))), ...options(pos !== 'none' ? 'legend' : undefined)]
    })
  }
  if (can.dropLines || can.highLowLines) out.push({
    id: 'lines', label: 'Lines', on: !!def.dropLines || !!def.highLowLines, open: def.dropLines ? 'drop' : def.highLowLines ? 'hilo' : undefined, toggle: (v) => (v ? (can.dropLines ? { dropLines: {} } : { highLowLines: {} }) : { dropLines: undefined, highLowLines: undefined }),
    items: [item('Lines', 'None', !def.dropLines && !def.highLowLines, () => ({ dropLines: undefined, highLowLines: undefined })), ...(can.dropLines ? [item('Drop lines', 'Drop Lines', !!def.dropLines, () => ({ dropLines: def.dropLines ? undefined : {} }))] : []), ...(can.highLowLines ? [item('High-low lines', 'High-Low Lines', !!def.highLowLines, () => ({ highLowLines: def.highLowLines ? undefined : {} }))] : [])]
  })
  if (can.trendlines) {
    const at = def.series.findIndex((s, i) => (k === undefined || i === k) && s.trendlines?.length), any = at >= 0
    const add = (t: Trendline) => (): ChartPatch => each((d, i) => patchSeries(d, i, { trendlines: [...(d.series[i].trendlines ?? []), t] })), none = () => each((d, i) => patchSeries(d, i, { trendlines: undefined }))
    out.push({
      id: 'trend', label: 'Trendline', on: any, open: any ? `trend:${at}:0` : undefined, toggle: (v) => (v ? add({ type: 'linear' })() : none()),
      items: [item('Trendline', 'None', !any, none), item('Trendline', 'Linear', false, add({ type: 'linear' })), item('Trendline', 'Exponential', false, add({ type: 'exponential' })), item('Trendline', 'Linear Forecast', false, add({ type: 'linear', forward: 2 })), item('Trendline', 'Two Period Moving Average', false, add({ type: 'movingAverage', period: 2 })), ...options(any ? `trend:${at}:0` : undefined)]
    })
  }
  if (can.upDownBars) out.push({
    id: 'updown', label: 'Up/Down Bars', on: !!def.upDownBars, open: def.upDownBars ? 'upBars' : undefined, toggle: (v) => ({ upDownBars: v ? {} : undefined }),
    items: [item('Up/down bars', 'None', !def.upDownBars, () => ({ upDownBars: undefined })), item('Up/down bars', 'Up/Down Bars', !!def.upDownBars, () => ({ upDownBars: def.upDownBars ?? {} })), ...options(def.upDownBars ? 'upBars' : undefined)]
  })
  return out
}

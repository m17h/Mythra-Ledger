/** The gallery of chart types: every subtype the app offers, how to make it and how to recognise it. */
import type { ChartDef, ChartSeries, ChartType } from '../model/types'

export type VariantGroup = 'Column' | 'Bar' | 'Line' | 'Area' | 'Pie' | 'X Y (Scatter)' | 'Radar' | 'Stock' | 'Surface' | 'Statistical' | 'Hierarchy' | 'Waterfall & Funnel' | 'Combo'

export interface ChartVariant {
  id: string
  group: VariantGroup
  label: string
  type: ChartType
  stacked?: ChartDef['stacked']
  /** Parts of ChartDef.style this subtype means. */
  style?: { markers?: boolean; lines?: boolean; smooth?: boolean; filled?: boolean }
  wireframe?: boolean
  /** Combo: type and axis of the series at `i` of `n`. */
  series?: (i: number, n: number) => Pick<ChartSeries, 'chartType' | 'secondaryAxis'>
}

const last = (type: ChartType, rest: ChartType, secondary = false) => (i: number, n: number) => (i === n - 1 && n > 1 ? { chartType: type, ...(secondary ? { secondaryAxis: true } : {}) } : { chartType: rest })

export const VARIANTS: ChartVariant[] = [
  { id: 'column', group: 'Column', label: 'Clustered Column', type: 'column', stacked: 'none' },
  { id: 'columnStacked', group: 'Column', label: 'Stacked Column', type: 'column', stacked: 'stacked' },
  { id: 'columnPercent', group: 'Column', label: '100% Stacked Column', type: 'column', stacked: 'percent' },
  { id: 'bar', group: 'Bar', label: 'Clustered Bar', type: 'bar', stacked: 'none' },
  { id: 'barStacked', group: 'Bar', label: 'Stacked Bar', type: 'bar', stacked: 'stacked' },
  { id: 'barPercent', group: 'Bar', label: '100% Stacked Bar', type: 'bar', stacked: 'percent' },
  { id: 'line', group: 'Line', label: 'Line', type: 'line', stacked: 'none' },
  { id: 'lineStacked', group: 'Line', label: 'Stacked Line', type: 'line', stacked: 'stacked' },
  { id: 'linePercent', group: 'Line', label: '100% Stacked Line', type: 'line', stacked: 'percent' },
  { id: 'lineMarkers', group: 'Line', label: 'Line with Markers', type: 'line', stacked: 'none', style: { markers: true } },
  { id: 'lineStackedMarkers', group: 'Line', label: 'Stacked Line with Markers', type: 'line', stacked: 'stacked', style: { markers: true } },
  { id: 'linePercentMarkers', group: 'Line', label: '100% Stacked Line with Markers', type: 'line', stacked: 'percent', style: { markers: true } },
  { id: 'area', group: 'Area', label: 'Area', type: 'area', stacked: 'none' },
  { id: 'areaStacked', group: 'Area', label: 'Stacked Area', type: 'area', stacked: 'stacked' },
  { id: 'areaPercent', group: 'Area', label: '100% Stacked Area', type: 'area', stacked: 'percent' },
  { id: 'pie', group: 'Pie', label: 'Pie', type: 'pie' },
  { id: 'pieOfPie', group: 'Pie', label: 'Pie of Pie', type: 'pieOfPie' },
  { id: 'barOfPie', group: 'Pie', label: 'Bar of Pie', type: 'barOfPie' },
  { id: 'doughnut', group: 'Pie', label: 'Doughnut', type: 'doughnut' },
  { id: 'scatter', group: 'X Y (Scatter)', label: 'Scatter', type: 'scatter' },
  { id: 'scatterSmoothMarkers', group: 'X Y (Scatter)', label: 'Scatter with Smooth Lines and Markers', type: 'scatter', style: { lines: true, smooth: true } },
  { id: 'scatterSmooth', group: 'X Y (Scatter)', label: 'Scatter with Smooth Lines', type: 'scatter', style: { lines: true, smooth: true, markers: false } },
  { id: 'scatterLinesMarkers', group: 'X Y (Scatter)', label: 'Scatter with Straight Lines and Markers', type: 'scatter', style: { lines: true } },
  { id: 'scatterLines', group: 'X Y (Scatter)', label: 'Scatter with Straight Lines', type: 'scatter', style: { lines: true, markers: false } },
  { id: 'bubble', group: 'X Y (Scatter)', label: 'Bubble', type: 'bubble' },
  { id: 'radar', group: 'Radar', label: 'Radar', type: 'radar' },
  { id: 'radarMarkers', group: 'Radar', label: 'Radar with Markers', type: 'radar', style: { markers: true } },
  { id: 'radarFilled', group: 'Radar', label: 'Filled Radar', type: 'radar', style: { filled: true } },
  { id: 'stock', group: 'Stock', label: 'Stock (High-Low-Close or Open-High-Low-Close)', type: 'stock' },
  { id: 'surface', group: 'Surface', label: 'Contour', type: 'surface' },
  { id: 'surfaceWire', group: 'Surface', label: 'Wireframe Contour', type: 'surface', wireframe: true },
  { id: 'histogram', group: 'Statistical', label: 'Histogram', type: 'histogram' },
  { id: 'pareto', group: 'Statistical', label: 'Pareto', type: 'pareto' },
  { id: 'boxWhisker', group: 'Statistical', label: 'Box and Whisker', type: 'boxWhisker' },
  { id: 'treemap', group: 'Hierarchy', label: 'Treemap', type: 'treemap' },
  { id: 'sunburst', group: 'Hierarchy', label: 'Sunburst', type: 'sunburst' },
  { id: 'waterfall', group: 'Waterfall & Funnel', label: 'Waterfall', type: 'waterfall' },
  { id: 'funnel', group: 'Waterfall & Funnel', label: 'Funnel', type: 'funnel' },
  { id: 'combo', group: 'Combo', label: 'Clustered Column – Line', type: 'combo', series: last('line', 'column') },
  { id: 'comboSecondary', group: 'Combo', label: 'Clustered Column – Line on Secondary Axis', type: 'combo', series: last('line', 'column', true) },
  { id: 'comboArea', group: 'Combo', label: 'Area – Clustered Column', type: 'combo', series: last('column', 'area') }
]
export const VARIANT_GROUPS = [...new Set(VARIANTS.map((v) => v.group))]
export const variantById = (id: string): ChartVariant | undefined => VARIANTS.find((v) => v.id === id)
/** The plain subtype of a type. */
export const defaultVariant = (type: ChartType): ChartVariant => VARIANTS.find((v) => v.type === type)!

/** The subtype a chart is (maps have none to choose: the first). */
export function variantOf(def: Pick<ChartDef, 'type' | 'stacked' | 'style' | 'wireframe' | 'series'>): ChartVariant {
  const all = VARIANTS.filter((v) => v.type === def.type), st = def.style ?? {}
  if (def.type === 'combo') {
    const n = def.series.length
    return all.find((v) => def.series.every((s, i) => { const w = v.series!(i, n); return w.chartType === (s.chartType ?? (i ? 'line' : 'column')) && !!w.secondaryAxis === !!s.secondaryAxis })) ?? all[0]
  }
  const same = (v: ChartVariant) => (v.stacked ?? 'none') === (def.stacked ?? 'none') && !!v.wireframe === !!def.wireframe &&
    !!v.style?.filled === (st.filled === true) && !!v.style?.lines === (st.lines === true) && !!v.style?.smooth === (st.smooth === true && def.type === 'scatter') &&
    (def.type === 'scatter' ? (v.style?.markers === false) === (st.markers === false) : !!v.style?.markers === (st.markers === true))
  return all.find(same) ?? all.find((v) => (v.stacked ?? 'none') === (def.stacked ?? 'none')) ?? all[0] ?? VARIANTS[0]
}

/** The fields of a chart that make it this subtype; formatting stays. */
export function variantPatch(v: ChartVariant, def: Pick<ChartDef, 'series' | 'style' | 'type' | 'dataLabels'>): Partial<ChartDef> {
  const { markers: _m, lines: _l, smooth: _s, filled: _f, ...rest } = def.style ?? {}
  void _m; void _l; void _s; void _f
  const style = { ...rest, ...v.style }, n = def.series.length
  const series = def.series.map((s, i): ChartSeries => {
    const { chartType: _t, secondaryAxis, ...own } = s
    void _t
    if (v.series) return { ...own, ...v.series(i, n) }
    // A secondary axis makes no sense in a pie; elsewhere it stays.
    const keep = secondaryAxis && AXES2.has(v.type)
    if (v.type === def.type) return { ...own, ...(keep ? { secondaryAxis } : {}) }
    const { smooth: _sm, ...plain } = own
    void _sm
    return { ...plain, ...(keep ? { secondaryAxis } : {}) }
  })
  return {
    type: v.type, stacked: v.stacked ?? 'none', style: Object.keys(style).length ? style : undefined, wireframe: v.wireframe, series, from3d: undefined, ...typeDefaults(v.type, series, def)
  }
}
const AXES2 = new Set<ChartType>(['column', 'bar', 'line', 'area', 'scatter', 'bubble'])

/** What Excel adds to a new chart of a type: labels where the picture is hard to read without. */
export function typeDefaults(type: ChartType, series: ChartSeries[], was?: { type: ChartType; dataLabels?: boolean }): Partial<ChartDef> {
  if (was?.type === type) return {}
  if (type === 'treemap' || type === 'sunburst') return { series: series.map((s) => ({ ...s, labels: s.labels === undefined ? { category: true } : s.labels })) }
  if (type === 'waterfall' || type === 'funnel') return { dataLabels: true }
  return {}
}
/** Types that plot only their first series. */
export const ONE_SERIES: ReadonlySet<ChartType> = new Set(['histogram', 'pareto', 'waterfall', 'treemap', 'sunburst', 'funnel', 'map'])

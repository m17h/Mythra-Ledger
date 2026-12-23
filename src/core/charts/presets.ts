/** Quick layouts, chart styles and templates: whole looks for a chart, as changes to its definition. */
import type { ChartDef, ChartSeries } from '../model/types'
import { hasAxes, isXY, PIE_TYPES } from './defaults'
import { abilities, axisTitleKey, isLineSeries, resetElement, tidy, type ChartPatch } from './edit'
import type { AxisFormat, AxisId, ShapeFormat, TextFormat } from './types'

const TITLES = { xAxisTitle: 'Axis Title', yAxisTitle: 'Axis Title' }
const NO_TITLES = { xAxisTitle: undefined, yAxisTitle: undefined }

export interface ChartLayout { id: number; label: string }
interface LayoutSpec { title: boolean; legend: ChartDef['legend']; axisTitles?: 'both' | 'value'; labels?: boolean | 'percent' | 'category'; grid?: boolean; minor?: boolean; table?: boolean; hideValues?: boolean; gap?: number }

const AXES_LAYOUTS: LayoutSpec[] = [
  { title: true, legend: 'right' },
  { title: true, legend: 'top', labels: true, grid: false, hideValues: true },
  { title: true, legend: 'bottom' },
  { title: false, legend: 'bottom', labels: true, grid: false },
  { title: true, legend: 'none', axisTitles: 'value', table: true },
  { title: true, legend: 'right', axisTitles: 'value', labels: true },
  { title: false, legend: 'right', axisTitles: 'both', minor: true },
  { title: true, legend: 'none', axisTitles: 'both', grid: false, gap: 0 },
  { title: true, legend: 'right', axisTitles: 'both' },
  { title: true, legend: 'right', labels: true },
  { title: false, legend: 'right' }
]
const PIE_LAYOUTS: LayoutSpec[] = [
  { title: true, legend: 'none', labels: 'category' },
  { title: true, legend: 'top', labels: 'percent' },
  { title: false, legend: 'bottom' },
  { title: false, legend: 'none', labels: 'category' },
  { title: true, legend: 'none', labels: true },
  { title: true, legend: 'right', labels: 'percent' },
  { title: false, legend: 'right' }
]
const PLAIN_LAYOUTS: LayoutSpec[] = [{ title: true, legend: 'none', labels: 'category' }, { title: true, legend: 'top', labels: 'category' }, { title: false, legend: 'bottom', labels: 'category' }, { title: true, legend: 'right' }]

const specs = (def: ChartDef) => (PIE_TYPES.has(def.type) ? PIE_LAYOUTS : hasAxes(def.type) && def.type !== 'funnel' && def.type !== 'surface' && def.type !== 'radar' ? AXES_LAYOUTS : PLAIN_LAYOUTS)
export function chartLayouts(def: ChartDef): ChartLayout[] {
  const can = abilities(def)
  return specs(def).flatMap((s, i) => (s.table && !can.dataTable ? [] : [{ id: i + 1, label: `Layout ${i + 1}` }]))
}
/** Design › Quick Layout: which elements there are. Formatting and typed titles stay. */
export function applyLayout(def: ChartDef, id: number): ChartPatch {
  const l = specs(def)[id - 1]
  if (!l) return {}
  const can = abilities(def), axes: Partial<Record<AxisId, AxisFormat>> = { ...def.axes }
  const set = (a: AxisId, patch: Partial<AxisFormat>) => { const n = tidy({ ...axes[a], ...patch }); if (n) axes[a] = n; else delete axes[a] }
  if (can.axes.includes('val')) { set('val', { minorGrid: l.minor || undefined, hidden: l.hideValues || undefined, titleLayout: undefined }); set('cat', { minorGrid: undefined, majorGrid: l.minor || undefined, titleLayout: undefined }) }
  const value = axisTitleKey(def, 'val')!, cat = axisTitleKey(def, 'cat')!
  const titles: ChartPatch = !can.axes.includes('cat') || !can.axes.includes('val') ? {} : l.axisTitles === 'both' ? { xAxisTitle: def.xAxisTitle || TITLES.xAxisTitle, yAxisTitle: def.yAxisTitle || TITLES.yAxisTitle } : l.axisTitles === 'value' ? { ...NO_TITLES, [value]: def[value] || 'Axis Title', [cat]: undefined } : NO_TITLES
  const content = l.labels === 'percent' ? { percent: true } : l.labels === 'category' ? (PIE_TYPES.has(def.type) ? { category: true, percent: true } : { category: true }) : undefined
  return {
    title: l.title ? def.title || undefined : '', ...(l.title ? {} : { titleRef: undefined }), titleLayout: undefined, legend: l.legend, legendLayout: undefined, plotLayout: undefined, legendHidden: undefined,
    dataLabels: l.labels ? true : undefined, gridlines: l.grid === false ? false : undefined, dataTable: l.table ? { keys: true } : undefined, axes: tidy(axes), ...titles,
    ...(l.gap !== undefined && (def.type === 'column' || def.type === 'bar') ? { gapWidth: l.gap } : {}),
    series: def.series.map((s) => { const { labels: _l, ...rest } = s; void _l; return content ? { ...rest, labels: content } : rest })
  }
}

// --- styles ------------------------------------------------------------------

export interface ChartStyle { id: string; label: string }
interface StyleSpec extends ChartStyle {
  area?: ShapeFormat; plot?: ShapeFormat; text?: TextFormat; title?: TextFormat
  grid?: { color?: string; none?: boolean; dash?: 'dash' | 'sysDash' | 'sysDot' }
  axisLine?: string
  /** Bars and slices. */
  series?: (def: ChartDef, k: number) => Partial<ChartSeries>
  labels?: boolean
  gap?: number; overlap?: number; rounded?: boolean
}
const WHITE_LINE = { color: 'bg1', width: 1.5 }
const STYLES: StyleSpec[] = [
  { id: 'style1', label: 'Style 1: Standard' },
  { id: 'style2', label: 'Style 2: Labels, no grid', grid: { none: true }, labels: true, gap: 80, overlap: 0 },
  { id: 'style3', label: 'Style 3: Grey plot area', plot: { fill: { color: 'bg1 lumMod:95000' } }, grid: { color: 'bg1' }, gap: 100 },
  { id: 'style4', label: 'Style 4: Outlined', series: (_d, k) => ({ fill: { transparency: 0.7 }, line: { color: `accent${(k % 6) + 1}`, width: 1.5 } }), gap: 100, overlap: 0 },
  { id: 'style5', label: 'Style 5: Wide bars, white borders', series: () => ({ line: WHITE_LINE }), gap: 30, overlap: 0, grid: { dash: 'sysDash' }, axisLine: 'tx1 lumMod:50000 lumOff:50000' },
  { id: 'style6', label: 'Style 6: Dark', area: { fill: { color: 'tx1 lumMod:85000 lumOff:15000' }, line: { none: true } }, text: { color: 'bg1 lumMod:85000' }, title: { color: 'bg1', bold: true }, grid: { color: 'tx1 lumMod:65000 lumOff:35000' }, axisLine: 'bg1 lumMod:65000', gap: 100 },
  { id: 'style7', label: 'Style 7: Tinted background', area: { fill: { color: 'accent1 lumMod:20000 lumOff:80000' }, line: { none: true } }, grid: { color: 'bg1' }, title: { color: 'accent1 lumMod:50000', bold: true }, gap: 100 },
  { id: 'style8', label: 'Style 8: Framed', area: { line: { color: 'tx1 lumMod:50000 lumOff:50000', width: 1.5 } }, plot: { line: { color: 'tx1 lumMod:15000 lumOff:85000', width: 0.75 } }, grid: { dash: 'dash' }, title: { bold: true }, rounded: true, gap: 120, overlap: 0 }
]
export const CHART_STYLES: ChartStyle[] = STYLES.map(({ id, label }) => ({ id, label }))

/** Design › Chart Styles: replaces the formatting; colours come from the chosen palette. */
export function applyStyle(def: ChartDef, id: string): ChartPatch {
  const st = STYLES.find((s) => s.id === id)
  if (!st) return {}
  const clean = resetElement(def, 'area'), axes: Partial<Record<AxisId, AxisFormat>> = { ...clean.axes }
  const can = abilities(def), base = { ...def, ...clean } as ChartDef
  for (const a of can.axes) {
    const own: Partial<AxisFormat> = { ...(a === 'val' && st.grid && !st.grid.none ? { majorGridLine: tidy({ color: st.grid.color, dash: st.grid.dash }) } : {}), ...(st.axisLine && a === 'cat' ? { line: { color: st.axisLine } } : {}) }
    const n = tidy({ ...axes[a], ...own })
    if (n) axes[a] = n
  }
  const bars = def.type === 'column' || def.type === 'bar' || def.type === 'combo', stacked = !!def.stacked && def.stacked !== 'none'
  return {
    ...clean, area: tidy({ ...st.area, ...(st.rounded ? { rounded: true } : {}) }) as ChartDef['area'], plotArea: st.plot, text: st.text, titleText: st.title,
    axes: tidy(axes), gridlines: st.grid?.none ? false : undefined, dataLabels: st.labels || (def.type === 'waterfall' || def.type === 'funnel') ? true : undefined,
    gapWidth: bars ? st.gap : undefined, overlap: bars && !stacked ? st.overlap : undefined,
    series: base.series.map((s, k) => (st.series && !isLineSeries(base, k) ? { ...s, ...st.series(base, k) } : s)),
    style: tidy({ ...def.style, look: st.id === 'style1' ? undefined : st.id }) as ChartDef['style']
  }
}
export const styleOf = (def: ChartDef): string => (typeof def.style?.look === 'string' ? def.style.look : 'style1')

// --- templates -----------------------------------------------------------------

/** A saved look: type and formatting of a chart without its data, texts and links. */
export interface ChartTemplate { id: string; name: string; chart: Partial<ChartDef>; series: Partial<ChartSeries>[] }

export function templateOf(def: ChartDef, name: string, id: string): ChartTemplate {
  const { id: _i, anchor: _a, z: _z, series, title, titleRef: _tr, pivot: _p, alt: _al, altTitle: _at, from3d: _f, legendHidden: _lh, axes, ...chart } = def
  void _i; void _a; void _z; void _tr; void _p; void _al; void _at; void _f; void _lh
  // Fixed limits belong to the data, not to the look.
  const looks = Object.fromEntries(Object.entries(axes ?? {}).map(([k, a]) => { const { min: _mi, max: _ma, major: _mj, minor: _mn, titleRef: _t, ...rest } = a!; void _mi; void _ma; void _mj; void _mn; void _t; return [k, rest] }))
  return {
    id, name, chart: JSON.parse(JSON.stringify({ ...chart, axes: tidy(looks), ...(title === '' ? { title: '' } : {}) })),
    series: series.map((s) => {
      const { name: _n, values: _v, categories: _c, xValues: _x, sizes: _s, points: _pt, subtotals: _st, errorBars, labels, ...look } = s
      void _n; void _v; void _c; void _x; void _s; void _pt; void _st
      const bars = errorBars?.filter((e) => e.type !== 'custom'), lab = labels ? tidy({ ...labels, cells: undefined }) ?? {} : labels
      return JSON.parse(JSON.stringify({ ...look, ...(bars?.length ? { errorBars: bars } : {}), ...(lab !== undefined ? { labels: lab } : {}) }))
    })
  }
}
const KEEP = ['name', 'values', 'categories', 'xValues', 'sizes'] as const
/** The chart with the template's look; its data, title text and place stay. */
export function applyTemplate(def: ChartDef, t: ChartTemplate): ChartPatch {
  const gone = Object.fromEntries((Object.keys(def) as (keyof ChartDef)[]).filter((k) => !['id', 'anchor', 'z', 'series', 'title', 'titleRef', 'pivot', 'alt', 'altTitle', 'xAxisTitle', 'yAxisTitle'].includes(k)).map((k) => [k, undefined]))
  const chart = JSON.parse(JSON.stringify(t.chart)) as Partial<ChartDef>
  if (def.xAxisTitle) chart.xAxisTitle = def.xAxisTitle
  if (def.yAxisTitle) chart.yAxisTitle = def.yAxisTitle
  if (chart.type && isXY(chart.type) !== isXY(def.type)) delete chart.type
  return {
    ...gone, ...chart,
    series: def.series.map((s, i) => ({ ...(t.series.length ? JSON.parse(JSON.stringify(t.series[i] ?? (chart.type === 'combo' ? { chartType: t.series[t.series.length - 1].chartType } : {}))) : {}), ...Object.fromEntries(KEEP.filter((k) => s[k] !== undefined).map((k) => [k, s[k]])) }) as ChartSeries)
  }
}

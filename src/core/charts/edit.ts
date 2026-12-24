/**
 * Changing one element of a chart: what it is called, its fill, line and text, deleting and moving
 * it. Elements are named by the ids of the scene ('title', 'axis:val', 'series:0', 'point:0:3' …).
 * Pure functions that return the changed fields of the chart; the Format pane, the keyboard,
 * dragging in the chart and Claude's chart tool all use them.
 */
import type { ChartDef, ChartSeries, ChartType } from '../model/types'
import { effectiveType, SECONDARY_TYPES, type ChartData } from './data'
import { CHARTEX, hasAxes, isXY, PIE_TYPES } from './defaults'
import { seriesLabels } from './labels'
import type { ChartScene } from './scene'
import type { AxisFormat, AxisId, ChartOptions, DataLabels, FillFormat, LabelPosition, LayoutPoint, LineFormat, PointFormat, PointLabel, ShapeFormat, TextFormat } from './types'

export type ChartPatch = Partial<ChartDef>

export interface ElementRef { kind: string; axis?: AxisId; series?: number; index?: number }
export function parseElement(id: string): ElementRef {
  const [kind, a, b] = id.split(':')
  if (kind === 'axis' || kind === 'axisTitle' || kind === 'grid' || kind === 'minorGrid' || kind === 'units') return { kind, axis: a as AxisId }
  if (kind === 'legendEntry') return { kind, index: Number(a) }
  return { kind, ...(a !== undefined ? { series: Number(a) } : {}), ...(b !== undefined ? { index: Number(b) } : {}) }
}

/** `undefined` values and empty objects vanish: "automatic" is the absence of a field. */
export function tidy<T extends object>(o: T): T | undefined {
  const out: Record<string, unknown> = {}
  for (const [k, v] of Object.entries(o)) if (v !== undefined && !(v && typeof v === 'object' && !Array.isArray(v) && !Object.keys(v).length)) out[k] = v
  return Object.keys(out).length ? (out as T) : undefined
}
const merge = <T extends object>(a: T | undefined, b: Partial<T>): T | undefined => tidy({ ...a, ...b } as T)

// --- parts -----------------------------------------------------------------

export function patchSeries(def: ChartDef, k: number, patch: Partial<ChartSeries>): ChartPatch {
  return { series: def.series.map((s, i) => { if (i !== k) return s; const n = { ...s, ...patch } as Record<string, unknown>; for (const f of Object.keys(n)) if (n[f] === undefined) delete n[f]; return n as unknown as ChartSeries }) }
}
export function patchAxis(def: ChartDef, id: AxisId, patch: Partial<AxisFormat>): ChartPatch {
  return { axes: tidy({ ...def.axes, [id]: merge(def.axes?.[id], patch) }) }
}
export const pointOf = (def: ChartDef, k: number, i: number): PointFormat | undefined => def.series[k]?.points?.find((p) => p.index === i)
export function patchPoint(def: ChartDef, k: number, i: number, patch: Partial<PointFormat>): ChartPatch {
  const next = merge({ ...(pointOf(def, k, i) ?? {}), index: i } as PointFormat, patch)
  const rest = (def.series[k]?.points ?? []).filter((p) => p.index !== i)
  const all = next && Object.keys(next).length > 1 ? [...rest, next].sort((a, b) => a.index - b.index) : rest
  return patchSeries(def, k, { points: all.length ? all : undefined })
}
export function patchLabels(def: ChartDef, k: number, patch: Partial<DataLabels>): ChartPatch {
  return patchSeries(def, k, { labels: merge(seriesLabels(def, k), patch) ?? {} })
}
export function patchPointLabel(def: ChartDef, k: number, i: number, patch: Partial<PointLabel>): ChartPatch {
  return patchPoint(def, k, i, { label: tidy({ ...pointOf(def, k, i)?.label, ...patch }) ?? (Object.keys(patch).length ? undefined : {}) })
}
const patchList = <T extends object>(list: readonly T[] | undefined, j: number, patch: Partial<T>): T[] => (list ?? []).map((x, i) => (i === j ? (tidy({ ...x, ...patch }) as T) : x))

/** Text of the title of an axis: horizontal bars store the titles by where they stand. */
export function axisTitleKey(def: Pick<ChartDef, 'type' | 'series'>, id: AxisId): 'xAxisTitle' | 'yAxisTitle' | null {
  if (id !== 'cat' && id !== 'val') return null
  const lying = isHorizontal(def)
  return (id === 'cat') === lying ? 'yAxisTitle' : 'xAxisTitle'
}
/** The value axis runs from left to right. */
export const isHorizontal = (def: Pick<ChartDef, 'type' | 'series'>): boolean => def.type === 'bar' || (def.type === 'combo' && def.series.some((s) => s.chartType === 'bar'))
export function axisTitleOf(def: ChartDef, id: AxisId): string | undefined {
  const key = axisTitleKey(def, id)
  return key ? def[key] : def.axes?.[id]?.title
}
export function setAxisTitle(def: ChartDef, id: AxisId, text: string | undefined): ChartPatch {
  const key = axisTitleKey(def, id), axes = def.axes?.[id]?.titleRef ? patchAxis(def, id, { titleRef: undefined }) : {}
  return key ? { ...axes, [key]: text || undefined } : patchAxis(def, id, { title: text || undefined, titleRef: undefined })
}

// --- names -----------------------------------------------------------------

export function axisName(def: ChartDef, id: AxisId): string {
  if (id === 'cat') return isXY(def.type) ? 'Horizontal (X) Axis' : isHorizontal(def) ? 'Vertical (Category) Axis' : 'Horizontal (Category) Axis'
  if (id === 'val') return isHorizontal(def) ? 'Horizontal (Value) Axis' : isXY(def.type) ? 'Vertical (Y) Axis' : 'Vertical (Value) Axis'
  if (id === 'cat2') return 'Secondary Horizontal Axis'
  return 'Secondary Vertical Axis'
}
const quoted = (data: ChartData | undefined, k: number) => `“${data?.series[k]?.name ?? `Series${k + 1}`}”`
export function elementName(def: ChartDef, id: string, data?: ChartData): string {
  const e = parseElement(id)
  switch (e.kind) {
    case 'title': return 'Chart Title'
    case 'legend': return 'Legend'
    case 'legendEntry': return 'Legend Entry'
    case 'plot': return 'Plot Area'
    case 'axis': return axisName(def, e.axis!)
    case 'axisTitle': return `${axisName(def, e.axis!)} Title`
    case 'units': return `${axisName(def, e.axis!)} Display Units Label`
    case 'grid': return `${axisName(def, e.axis!)} Major Gridlines`
    case 'minorGrid': return `${axisName(def, e.axis!)} Minor Gridlines`
    case 'series': return `Series ${quoted(data, e.series!)}`
    case 'point': return `Series ${quoted(data, e.series!)} Point ${data?.categories[e.index!] ? `“${data.categories[e.index!]}”` : e.index! + 1}`
    case 'labels': return `Series ${quoted(data, e.series!)} Data Labels`
    case 'label': return `Series ${quoted(data, e.series!)} Point ${e.index! + 1} Data Label`
    case 'trend': return `Series ${quoted(data, e.series!)} Trendline ${e.index! + 1}`
    case 'trendLabel': return `Series ${quoted(data, e.series!)} Trendline ${e.index! + 1} Equation`
    case 'error': return `Series ${quoted(data, e.series!)} ${def.series[e.series!]?.errorBars?.[e.index!]?.axis === 'x' ? 'X' : 'Y'} Error Bars`
    case 'drop': return 'Drop Lines'
    case 'hilo': return 'High-Low Lines'
    case 'updown': return 'Up/Down Bars'
    case 'upBars': return 'Up Bars'
    case 'downBars': return 'Down Bars'
    case 'table': return 'Data Table'
  }
  return 'Chart Area'
}

// --- what a chart can have ---------------------------------------------------

const LINES = new Set<ChartType>(['line', 'scatter', 'radar', 'stock'])
/** The series is drawn as a line (its colour is the line's). */
export const isLineSeries = (def: ChartDef, k: number): boolean => { const t = effectiveType(def, k); return LINES.has(t) && !(t === 'radar' && def.style?.filled) }
export interface Abilities {
  axes: AxisId[]
  gridlines: boolean
  trendlines: boolean
  errorBars: boolean
  dataTable: boolean
  dropLines: boolean
  highLowLines: boolean
  upDownBars: boolean
  secondary: boolean
  legend: boolean
  labels: boolean
  /** The value axis has a scale to set. */
  scale: boolean
}
export function abilities(def: ChartDef): Abilities {
  const t = def.type, stacked = !!def.stacked && def.stacked !== 'none', ex = CHARTEX.has(t)
  const has = (x: ChartType) => t === x || (t === 'combo' && def.series.some((_, i) => effectiveType(def, i) === x))
  const second = def.series.some((s) => s.secondaryAxis) && SECONDARY_TYPES.has(t)
  const axes: AxisId[] = !hasAxes(t) || t === 'surface' ? [] : t === 'funnel' ? ['cat'] : t === 'radar' ? ['val'] : ['cat', 'val', ...(second ? (['cat2', 'val2'] as const) : []), ...(t === 'pareto' ? (['val2'] as const) : [])]
  const plain = !stacked && !ex && t !== 'radar' && t !== 'surface' && !PIE_TYPES.has(t)
  return {
    axes, gridlines: axes.includes('val') || t === 'surface', scale: axes.includes('val'),
    trendlines: plain && t !== 'stock', errorBars: !ex && t !== 'radar' && t !== 'surface' && !PIE_TYPES.has(t),
    dataTable: !ex && ['column', 'bar', 'line', 'area', 'stock', 'combo'].includes(t),
    dropLines: has('line') || has('area') || t === 'stock', highLowLines: has('line') || t === 'stock', upDownBars: has('line') || t === 'stock',
    secondary: SECONDARY_TYPES.has(t) && t !== 'stock', legend: t !== 'histogram' && t !== 'funnel' && t !== 'map', labels: t !== 'surface' && t !== 'map'
  }
}

// --- fill, line, text ----------------------------------------------------------

/** The fill of an element; undefined = it cannot have one. */
export function fillOf(def: ChartDef, id: string): FillFormat | undefined {
  const e = parseElement(id), s = def.series[e.series ?? -1]
  switch (e.kind) {
    case 'area': return def.area?.fill ?? {}
    case 'plot': return def.plotArea?.fill ?? {}
    case 'title': return def.titleFormat?.fill ?? {}
    case 'legend': return def.legendFormat?.fill ?? {}
    case 'series': return !s || isLineSeries(def, e.series!) ? undefined : { ...s.fill, ...(s.color ? { color: s.color } : {}) }
    case 'point': return !s || isLineSeries(def, e.series!) ? undefined : pointOf(def, e.series!, e.index!)?.fill ?? {}
    case 'marker': return s?.marker?.fill ?? {}
    case 'labels': { const l = s && seriesLabels(def, e.series!); return l ? l.fill ?? {} : undefined }
    case 'label': return pointOf(def, e.series!, e.index!)?.label?.fill ?? {}
    case 'upBars': return def.upDownBars?.up?.fill ?? {}
    case 'downBars': return def.upDownBars?.down?.fill ?? {}
  }
  return undefined
}
export function lineOf(def: ChartDef, id: string): LineFormat | undefined {
  const e = parseElement(id), s = def.series[e.series ?? -1]
  switch (e.kind) {
    case 'area': return def.area?.line ?? {}
    case 'plot': return def.plotArea?.line ?? {}
    case 'title': return def.titleFormat?.line ?? {}
    case 'legend': return def.legendFormat?.line ?? {}
    case 'axis': return def.axes?.[e.axis!]?.line ?? {}
    case 'grid': return def.axes?.[e.axis!]?.majorGridLine ?? {}
    case 'minorGrid': return def.axes?.[e.axis!]?.minorGridLine ?? {}
    case 'series': return !s ? undefined : isLineSeries(def, e.series!) ? { ...(s.color ? { color: s.color } : {}), ...s.line } : s.line ?? {}
    case 'point': return pointOf(def, e.series!, e.index!)?.line ?? {}
    case 'marker': return s?.marker?.line ?? {}
    case 'labels': { const l = s && seriesLabels(def, e.series!); return l ? l.line ?? {} : undefined }
    case 'label': return pointOf(def, e.series!, e.index!)?.label?.line ?? {}
    case 'trend': return s?.trendlines?.[e.index!]?.line ?? {}
    case 'error': return s?.errorBars?.[e.index!]?.line ?? {}
    case 'drop': return def.dropLines ?? {}
    case 'hilo': return def.highLowLines ?? {}
    case 'upBars': return def.upDownBars?.up?.line ?? {}
    case 'downBars': return def.upDownBars?.down?.line ?? {}
  }
  return undefined
}

const shape = (f: ShapeFormat | undefined, part: 'fill' | 'line', next: FillFormat | LineFormat | undefined): ShapeFormat | undefined => merge(f, { [part]: next } as Partial<ShapeFormat>)
function setShape(def: ChartDef, id: string, part: 'fill' | 'line', next: FillFormat | LineFormat | undefined): ChartPatch {
  const e = parseElement(id), s = def.series[e.series ?? -1]
  switch (e.kind) {
    case 'area': return { area: shape(def.area, part, next) as ChartOptions['area'] }
    case 'plot': return { plotArea: shape(def.plotArea, part, next) }
    case 'title': return { titleFormat: shape(def.titleFormat, part, next) }
    case 'legend': return { legendFormat: shape(def.legendFormat, part, next) }
    case 'marker': return patchSeries(def, e.series!, { marker: shape(s?.marker, part, next) })
    case 'point': return patchPoint(def, e.series!, e.index!, { [part]: next })
    case 'labels': return patchLabels(def, e.series!, { [part]: next })
    case 'label': return patchPointLabel(def, e.series!, e.index!, { [part]: next })
    case 'upBars': return { upDownBars: { ...def.upDownBars, up: shape(def.upDownBars?.up, part, next) } }
    case 'downBars': return { upDownBars: { ...def.upDownBars, down: shape(def.upDownBars?.down, part, next) } }
  }
  return {}
}
export function setFill(def: ChartDef, id: string, patch: Partial<FillFormat> | null): ChartPatch {
  const cur = fillOf(def, id)
  if (!cur) return {}
  const next = patch === null ? undefined : tidy({ ...cur, ...(patch.color !== undefined || patch.gradient ? { none: undefined } : {}), ...(patch.color !== undefined || patch.none ? { gradient: undefined } : {}), ...patch })
  const e = parseElement(id)
  if (e.kind !== 'series') return setShape(def, id, 'fill', next)
  const { color, ...rest } = next ?? {}
  return patchSeries(def, e.series!, { color, fill: tidy(rest) })
}
export function setLine(def: ChartDef, id: string, patch: Partial<LineFormat> | null): ChartPatch {
  const cur = lineOf(def, id)
  if (!cur) return {}
  const next = patch === null ? undefined : tidy({ ...cur, ...(patch.color !== undefined || patch.gradient || patch.width !== undefined || patch.dash !== undefined ? { none: undefined } : {}), ...(patch.color !== undefined || patch.none ? { gradient: undefined } : {}), ...patch })
  const e = parseElement(id), s = def.series[e.series ?? -1]
  switch (e.kind) {
    case 'axis': return patchAxis(def, e.axis!, { line: next })
    case 'grid': return patchAxis(def, e.axis!, { majorGridLine: next })
    case 'minorGrid': return patchAxis(def, e.axis!, { minorGridLine: next })
    case 'drop': return { dropLines: next ?? {} }
    case 'hilo': return { highLowLines: next ?? {} }
    case 'trend': return patchSeries(def, e.series!, { trendlines: patchList(s.trendlines, e.index!, { line: next }) })
    case 'error': return patchSeries(def, e.series!, { errorBars: patchList(s.errorBars, e.index!, { line: next }) })
    case 'series': {
      if (!isLineSeries(def, e.series!)) return patchSeries(def, e.series!, { line: next })
      const { color, ...rest } = next ?? {}
      return patchSeries(def, e.series!, { color, line: tidy(rest) })
    }
  }
  return setShape(def, id, 'line', next)
}

export function textOf(def: ChartDef, id: string): TextFormat | undefined {
  const e = parseElement(id)
  switch (e.kind) {
    case 'area': return def.text ?? {}
    case 'title': return def.titleText ?? {}
    case 'legend': return def.legendText ?? {}
    case 'axis': return def.axes?.[e.axis!]?.text ?? {}
    case 'axisTitle': return def.axes?.[e.axis!]?.titleText ?? {}
    case 'labels': return seriesLabels(def, e.series!)?.text ?? {}
    case 'label': return pointOf(def, e.series!, e.index!)?.label?.text ?? seriesLabels(def, e.series!)?.text ?? {}
    case 'table': return def.dataTable?.text ?? {}
  }
  return undefined
}
export function setText(def: ChartDef, id: string, patch: Partial<TextFormat> | null): ChartPatch {
  const cur = textOf(def, id), e = parseElement(id)
  if (!cur) return {}
  const next = patch === null ? undefined : tidy({ ...cur, ...patch })
  switch (e.kind) {
    case 'area': return { text: next }
    case 'title': return { titleText: next }
    case 'legend': return { legendText: next }
    case 'axis': return patchAxis(def, e.axis!, { text: next })
    case 'axisTitle': return patchAxis(def, e.axis!, { titleText: next })
    case 'labels': return patchLabels(def, e.series!, { text: next })
    case 'label': return patchPointLabel(def, e.series!, e.index!, { text: next })
    case 'table': return { dataTable: { ...def.dataTable, text: next } }
  }
  return {}
}

// --- deleting and moving ---------------------------------------------------------

/** What Delete does to a selected element; null = it cannot be deleted. */
export function deleteElement(def: ChartDef, id: string): ChartPatch | null {
  const e = parseElement(id), s = def.series[e.series ?? -1]
  switch (e.kind) {
    case 'title': return { title: '', titleRef: undefined, titleLayout: undefined }
    case 'legend': return { legend: 'none' }
    case 'legendEntry': return { legendHidden: [...new Set([...(def.legendHidden ?? []), e.index!])].sort((a, b) => a - b) }
    case 'axis': return patchAxis(def, e.axis!, { hidden: true })
    case 'axisTitle': return { ...setAxisTitle(def, e.axis!, undefined) }
    case 'units': return patchAxis(def, e.axis!, { unitsLabel: false })
    case 'grid': return e.axis === 'val' ? { gridlines: false } : patchAxis(def, e.axis!, { majorGrid: undefined })
    case 'minorGrid': return patchAxis(def, e.axis!, { minorGrid: undefined })
    case 'series': return !s || def.pivot || def.series.length < 2 ? null : { series: def.series.filter((_, i) => i !== e.series) }
    case 'labels': return patchSeries(def, e.series!, { labels: false })
    case 'label': return patchPointLabel(def, e.series!, e.index!, { hidden: true })
    case 'trend': return patchSeries(def, e.series!, { trendlines: without(s?.trendlines, e.index!) })
    case 'trendLabel': return patchSeries(def, e.series!, { trendlines: patchList(s?.trendlines, e.index!, { equation: undefined, r2: undefined }) })
    case 'error': return patchSeries(def, e.series!, { errorBars: without(s?.errorBars, e.index!) })
    case 'drop': return { dropLines: undefined }
    case 'hilo': return { highLowLines: undefined }
    case 'updown': case 'upBars': case 'downBars': return { upDownBars: undefined }
    case 'table': return { dataTable: undefined }
  }
  return null
}
function without<T>(list: T[] | undefined, j: number): T[] | undefined {
  const next = (list ?? []).filter((_, i) => i !== j)
  return next.length ? next : undefined
}

/** Elements that can be dragged; the plot area and the legend can also be resized. */
export const canMove = (def: ChartDef, id: string): boolean => {
  const k = parseElement(id).kind
  return k === 'title' || k === 'axisTitle' || k === 'legend' || k === 'label' || (k === 'plot' && !(CHARTEX.has(def.type)))
}
export const canResize = (def: ChartDef, id: string): boolean => id === 'legend' || (id === 'plot' && canMove(def, id))

const share = (v: number, of: number) => Math.round(Math.max(0, Math.min(1, v / of)) * 10000) / 10000
/** An element moved (and resized) to a box in scene pixels. */
export function placeElement(def: ChartDef, scene: Pick<ChartScene, 'width' | 'height' | 'elements'>, id: string, box: { x: number; y: number; w: number; h: number }): ChartPatch {
  const e = parseElement(id), W = scene.width, H = scene.height
  const x = Math.max(0, Math.min(W - box.w, box.x)), y = Math.max(0, Math.min(H - box.h, box.y))
  const at: LayoutPoint = { x: share(x, W), y: share(y, H) }
  switch (e.kind) {
    case 'title': return { titleLayout: at }
    case 'axisTitle': return patchAxis(def, e.axis!, { titleLayout: at })
    case 'legend': return { legendLayout: { ...at, w: share(box.w, W), h: share(box.h, H) } }
    case 'plot': return { plotLayout: { ...at, w: share(box.w, W), h: share(box.h, H) } }
  }
  return {}
}
/** A data label moved by some pixels from where it is. */
export function moveLabel(def: ChartDef, scene: Pick<ChartScene, 'width' | 'height'>, k: number, i: number, dx: number, dy: number): ChartPatch {
  const now = pointOf(def, k, i)?.label?.offset ?? { x: 0, y: 0 }, r = (v: number) => Math.round(v * 10000) / 10000
  return patchPointLabel(def, k, i, { offset: { x: r(now.x + dx / scene.width), y: r(now.y + dy / scene.height) } })
}

/** Back to how the chart type draws it by itself (Format › Reset to Match Style). */
export function resetElement(def: ChartDef, id: string): ChartPatch {
  if (id === 'area') {
    const axes = Object.fromEntries(Object.entries(def.axes ?? {}).map(([k, a]) => { const { line: _l, text: _t, titleText: _tt, majorGridLine: _g, minorGridLine: _m, ...rest } = a!; void _l; void _t; void _tt; void _g; void _m; return [k, rest] }))
    return {
      area: undefined, plotArea: undefined, text: undefined, titleText: undefined, titleFormat: undefined, legendText: undefined, legendFormat: undefined, axes: tidy(axes),
      series: def.series.map((s) => { const { color: _c, fill: _f, line: _l, marker: _m, points, ...rest } = s; void _c; void _f; void _l; void _m; const keep = points?.flatMap((p) => { const n = tidy({ index: p.index, explosion: p.explosion, label: p.label }) as PointFormat; return Object.keys(n).length > 1 ? [n] : [] }); return { ...rest, ...(keep?.length ? { points: keep } : {}) } })
    }
  }
  let next = def
  for (const f of [setFill, setLine, setText]) next = { ...next, ...f(next, id, null) }
  const e = parseElement(id)
  if (e.kind === 'series') next = { ...next, ...patchSeries(next, e.series!, { marker: undefined }) }
  const out: Record<string, unknown> = {}
  for (const k of Object.keys(next) as (keyof ChartDef)[]) if (next[k] !== def[k]) out[k] = next[k]
  return out
}

/** Where labels of a series can stand, in the order of Excel's list; empty = only one place. */
export function labelPositions(def: ChartDef, k: number): LabelPosition[] {
  const t = effectiveType(def, k), stacked = !!def.stacked && def.stacked !== 'none'
  if (t === 'column' || t === 'bar') return stacked ? ['center', 'insideEnd', 'insideBase'] : ['center', 'insideEnd', 'insideBase', 'outsideEnd']
  if (t === 'line' || t === 'scatter' || t === 'bubble' || t === 'stock') return ['above', 'below', 'left', 'right', 'center']
  if (t === 'pie' || t === 'pieOfPie' || t === 'barOfPie') return ['bestFit', 'center', 'insideEnd', 'outsideEnd']
  if (t === 'waterfall') return ['outsideEnd', 'insideEnd', 'center']
  return []
}

/** Every element the chart has now, for the element box of the Format pane and tab. */
export function listElements(def: ChartDef, scene: Pick<ChartScene, 'elements'> | undefined): string[] {
  const has = new Set(scene?.elements.map((e) => e.id)), can = abilities(def), out = ['area', 'plot']
  for (const id of ['title', 'legend']) if (has.has(id)) out.push(id)
  for (const a of can.axes) {
    const f = def.axes?.[a]
    if (has.has(`axis:${a}`)) out.push(`axis:${a}`)
    if (has.has(`axisTitle:${a}`)) out.push(`axisTitle:${a}`)
    if (can.gridlines && !f?.hidden && (a === 'val' ? def.gridlines !== false : f?.majorGrid)) out.push(`grid:${a}`)
    if (f?.minorGrid) out.push(`minorGrid:${a}`)
  }
  if (def.type === 'surface' && def.gridlines !== false) out.push('grid:val')
  def.series.forEach((s, k) => {
    out.push(`series:${k}`)
    if (can.labels && seriesLabels(def, k)) out.push(`labels:${k}`)
    if (can.trendlines) s.trendlines?.forEach((_, j) => out.push(`trend:${k}:${j}`))
    if (can.errorBars) s.errorBars?.forEach((_, j) => out.push(`error:${k}:${j}`))
  })
  if (can.dropLines && def.dropLines) out.push('drop')
  if (can.highLowLines && def.highLowLines) out.push('hilo')
  if (can.upDownBars && def.upDownBars) out.push('upBars', 'downBars')
  if (can.dataTable && def.dataTable) out.push('table')
  return out
}
/** Is this element (still) part of the chart? */
export function elementExists(def: ChartDef, id: string, scene: Pick<ChartScene, 'elements'> | undefined): boolean {
  const e = parseElement(id), s = def.series[e.series ?? -1]
  if (e.kind === 'point') return !!s
  if (e.kind === 'label') return !!s && !pointOf(def, e.series!, e.index!)?.label?.hidden && (!!seriesLabels(def, e.series!) || !!pointOf(def, e.series!, e.index!)?.label)
  if (e.kind === 'legendEntry') return listElements(def, scene).includes('legend') && !def.legendHidden?.includes(e.index!)
  if (e.kind === 'trendLabel') return !!(s?.trendlines?.[e.index!]?.equation || s?.trendlines?.[e.index!]?.r2)
  if (e.kind === 'units') return !!def.axes?.[e.axis!]?.displayUnits && def.axes[e.axis!]!.unitsLabel !== false
  return listElements(def, scene).includes(id)
}

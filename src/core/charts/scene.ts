/**
 * Chart layout: turns a chart definition + resolved data into a flat list of drawing primitives
 * (rects, paths, text, circles) in chart-local pixels at zoom 1. svg.ts writes them as SVG for the
 * screen, print and pictures.
 *
 * Colours are either literal "#rrggbb" or theme tokens ('bg', 'text', 'muted', 'grid', 'axis',
 * 'border') that the renderer maps to CSS variables, so charts follow dark mode.
 * The kinds of charts: cartesian.ts (everything with axes), pie.ts, radar.ts, special.ts.
 * Pure TS (no DOM) — unit tested.
 */
import type { ChartDef } from '../model/types'
import { drawAxesChart, legendKey } from './cartesian'
import { condense } from './condense'
import { chartColor } from './colors'
import type { ChartData } from './data'
import { layered } from './gradient'
import { categoryName, pointFormats } from './labels'
import { autoColor } from './palette'
import { drawMapData } from './mapData'
import { drawPie, sliceColor } from './pie'
import { drawRadar } from './radar'
import type { AxisScale } from './scale'
import { ellipsize, LABEL_SIZE, maxOf, Painter, r1, textWidth, TITLE_SIZE, wrap, type Box, type SceneElement, type SceneMarks, type Shape } from './shapes'
import { categoryTree, drawBox, drawFunnel, drawHistogram, drawSunburst, drawSurface, drawTreemap, drawWaterfall, oneColor, surfaceBands, WATERFALL_NAMES } from './special'
import { trendlineName } from './stats'
import type { FillFormat } from './types'

export { TITLE_SIZE, LABEL_SIZE, textWidth, linePath } from './shapes'
export type { Paint, Shape, SceneElement, SceneMarks } from './shapes'
export { stackSeries } from './cartesian'
export { pieSlices } from './pie'

export interface ChartScene {
  width: number
  height: number
  shapes: Shape[]
  /** Plot-area rectangle (clips shapes marked `clip`). */
  plot: { x: number; y: number; w: number; h: number }
  /** Value axis scale (cartesian charts). */
  valueScale?: AxisScale
  /** Parts that can be selected, with their boxes: 'title', 'legend', 'plot', 'axis:val', 'axisTitle:cat' … */
  elements: SceneElement[]
  /** Points of the series, for tooltips and selection. */
  marks: SceneMarks[]
  /** Corner radius of the chart area. */
  radius?: number
}

const PAD = 10

const PIES = new Set(['pie', 'doughnut', 'pieOfPie', 'barOfPie'])
export const isPie = (def: ChartDef): boolean => PIES.has(def.type)
/** One entry per category instead of per series. */
const perPoint = (def: ChartDef, data: ChartData) => isPie(def) || (!!def.varyColors && data.series.length === 1 && (def.type === 'column' || def.type === 'bar'))

/** The default chart title: the series name for single-series charts, else "Chart Title". */
export function chartTitle(def: ChartDef, data: ChartData): string {
  if (def.titleRef) return data.titles?.chart ?? ''
  if (def.title !== undefined) return def.title
  if (data.pivot) return data.series.length === 1 ? data.series[0].name : ''
  if (data.series.length === 1) return data.series[0].name
  return 'Chart Title'
}

export function legendPosition(def: ChartDef, data: ChartData): NonNullable<ChartDef['legend']> {
  if (def.legend) return def.legend
  if (def.type === 'treemap' || def.type === 'sunburst' || def.type === 'funnel' || def.type === 'histogram' || def.type === 'pareto') return 'none'
  return isPie(def) || def.type === 'waterfall' || def.type === 'surface' || data.series.length > 1 ? 'bottom' : 'none'
}

interface LegendEntry {
  label: string
  /** Position in the file's list of entries (legendHidden). */
  at: number
  draw(x: number, cy: number, w: number): void
  /** Its key is a line, not a square. */
  line?: boolean
}

function legendEntries(p: Painter): LegendEntry[] {
  const { def, data } = p
  const out: LegendEntry[] = []
  const box = (label: string, color: string, fill?: FillFormat) => out.push({ label, at: out.length, draw: (x, cy, w) => p.add({ t: 'rect', x: r1(x + w / 2 - 4.5), y: r1(cy - 4.5), w: 9, h: 9, ...p.fill(fill, color) }) })
  if (perPoint(def, data)) {
    const own = pointFormats(def, 0)
    data.categories.forEach((_, i) => { const { gradient, color } = layered<FillFormat>(def.series[0]?.fill, own.get(i)?.fill); box(categoryName(data, i), color ? chartColor(color, p.theme) : isPie(def) ? sliceColor(p, i) : chartColor(autoColor(i, def.palette), p.theme), gradient && { gradient }) })
  } else if (def.type === 'waterfall') WATERFALL_NAMES.forEach((n, i) => box(n, chartColor(def.series[0]?.color ?? autoColor(i, def.palette), p.theme)))
  else if (def.type === 'surface') surfaceBands(p).bands.forEach((b) => box(b.label, b.color))
  else if (def.type === 'treemap' || def.type === 'sunburst') categoryTree(data).children.forEach((c, i) => box(c.name, chartColor(oneColor(def) ? def.series[0]?.color ?? autoColor(0, def.palette) : autoColor(i, def.palette), p.theme)))
  else {
    data.series.forEach((s, k) => out.push({ label: s.name, at: out.length, line: isLine(def, s.type), draw: (x, cy, w) => legendKey(p, k, x, cy, w) }))
    data.series.forEach((s, k) => def.series[k]?.trendlines?.forEach((t) => out.push({ label: trendlineName(t, s.name), at: out.length, line: true, draw: (x, cy, w) => p.add({ t: 'path', d: `M${r1(x)} ${r1(cy)}h${w}`, ...p.line({ dash: 'sysDot', ...t.line }, s.color, 2) }) })))
  }
  const hidden = new Set(def.legendHidden)
  return out.filter((e) => !hidden.has(e.at) && e.label !== '')
}

const isLine = (def: ChartDef, t: ChartDef['type']): boolean => t === 'line' || t === 'scatter' || (t === 'radar' && !def.style?.filled)

/** Reserve space for and draw the legend; returns the remaining box. */
function layoutLegend(p: Painter, box: Box, pos: string, entries: LegendEntry[]): Box {
  if (pos === 'none' || !entries.length) return box
  const { def } = p, st = p.text(def.legendText, LABEL_SIZE), size = st.size, sw = entries.some((e) => e.line) ? 28 : 9, rowH = size * 1.5
  const itemW = (e: LegendEntry) => sw + 3 + textWidth(e.label, size)
  const drawn = (b: Box, rows: { e: LegendEntry; x: number; y: number }[], maxLabel: number) => p.as('legend', () => {
    p.box(def.legendFormat, b)
    for (const { e, x, y } of rows) p.as(`legendEntry:${e.at}`, () => { e.draw(x, y + size * 0.6, sw); p.write(ellipsize(e.label, size, maxLabel), x + sw + 3, y + size * 0.6, st, 'start') })
    p.element('legend', 'Legend', b)
  })
  const own = def.legendLayout, side = pos === 'right' || pos === 'left'
  // Stacked columns: the legend lists them as they are piled up.
  if (side && def.stacked && def.stacked !== 'none' && (def.type === 'column' || def.type === 'area')) entries = [...entries].reverse()
  // Bars side by side: the first is the lowest of its group, and the last in the legend.
  if (def.type === 'bar' && (def.stacked ?? 'none') === 'none' && !perPoint(def, p.data)) entries = [...entries].reverse()
  const at: Box = own ? { x: own.x * p.width, y: own.y * p.height, w: own.w * p.width || box.w, h: own.h * p.height || box.h } : box
  if (own ? at.w < at.h || side : side) {
    const maxLabel = own ? Math.max(30, at.w - sw - 9) : Math.max(30, box.w * 0.3)
    const w = own ? at.w : Math.min(maxOf(entries.map(itemW)), sw + 4 + maxLabel) + 8
    const shown = entries.slice(0, Math.max(1, Math.floor(at.h / rowH)))
    const total = shown.length * rowH
    const x = own ? at.x : pos === 'right' ? box.x + box.w - w + 4 : box.x
    const y = at.y + Math.max(0, (at.h - total) / 2)
    drawn({ x: x - 2, y: own ? at.y : y - 2, w, h: own ? at.h : total + 2 }, shown.map((e, i) => ({ e, x: x + 2, y: y + i * rowH })), maxLabel)
    if (def.legendOverlay || own) return own && !def.plotLayout && !def.legendOverlay ? around(box, at) : box
    return pos === 'right' ? { ...box, w: box.w - w - 6 } : { ...box, x: box.x + w + 6, w: box.w - w - 6 }
  }
  // top / bottom: wrap into centred rows
  const gap = 9, maxLabel = Math.max(40, at.w * 0.45), most = own ? Math.max(1, Math.floor(at.h / rowH)) : 3
  const rows: LegendEntry[][] = [[]]
  let lineW = 0
  for (const e of entries) {
    const w = Math.min(itemW(e), sw + 4 + maxLabel) + gap
    if (lineW + w > at.w && rows[rows.length - 1].length) {
      if (rows.length >= most) break
      rows.push([])
      lineW = 0
    }
    rows[rows.length - 1].push(e)
    lineW += w
  }
  const h = rows.length * rowH
  let y = own ? at.y + Math.max(0, (at.h - h) / 2) : pos === 'bottom' ? box.y + box.h - h : box.y
  const top = y, places: { e: LegendEntry; x: number; y: number }[] = []
  let left = Infinity, right = 0
  for (const row of rows) {
    const widths = row.map((e) => Math.min(itemW(e), sw + 4 + maxLabel))
    const total = widths.reduce((a, b) => a + b, 0) + gap * (row.length - 1)
    let x = at.x + Math.max(0, (at.w - total) / 2)
    left = Math.min(left, x)
    row.forEach((e, i) => {
      places.push({ e, x, y })
      x += widths[i] + gap
    })
    right = Math.max(right, x - gap)
    y += rowH
  }
  drawn(own ? at : { x: left - 4, y: top - 2, w: right - left + 8, h: h + 2 }, places, maxLabel)
  if (def.legendOverlay || own) return own && !def.plotLayout && !def.legendOverlay ? around(box, at) : box
  return pos === 'bottom' ? { ...box, h: box.h - h - 4 } : { ...box, y: box.y + h + 4, h: box.h - h - 4 }
}

/** The largest part of `box` beside something placed by hand. */
function around(box: Box, taken: Box): Box {
  const parts: Box[] = [
    { ...box, h: Math.min(box.h, taken.y - box.y - 4) }, { ...box, y: Math.max(box.y, taken.y + taken.h + 4), h: Math.min(box.h, box.y + box.h - taken.y - taken.h - 4) },
    { ...box, w: Math.min(box.w, taken.x - box.x - 4) }, { ...box, x: Math.max(box.x, taken.x + taken.w + 4), w: Math.min(box.w, box.x + box.w - taken.x - taken.w - 4) }
  ].filter((b) => b.w > 0 && b.h > 0)
  const best = parts.sort((a, b) => b.w * b.h - a.w * a.h)[0]
  // In the middle of the chart it lies over the plot.
  return best && best.w * best.h > box.w * box.h * 0.4 ? best : box
}

function drawTitle(p: Painter, box: Box): Box {
  const { def, data } = p, title = chartTitle(def, data)
  if (!title || box.h <= TITLE_SIZE * 3) return box
  const st = p.text(def.titleText, TITLE_SIZE, 'muted'), lines = wrap(title, st.size, box.w * 0.94), line = st.size * 1.2
  const w = Math.max(...lines.map((l) => textWidth(l, st.size))) + 8, h = line * lines.length + st.size * 0.1
  const l = def.titleLayout, b = l ? { x: l.x * p.width, y: l.y * p.height, w, h } : { x: p.width / 2 - w / 2, y: box.y - 1, w, h }
  p.as('title', () => {
    p.box(def.titleFormat, b)
    lines.forEach((t, i) => p.write(t, b.x + w / 2, b.y + 1 + i * line, st, 'middle', 'top'))
  })
  p.element('title', 'Chart title', b)
  if (def.titleOverlay) return box
  const used = h + st.size * 0.25
  return l && b.y > box.y + box.h / 3 ? around(box, b) : { ...box, y: box.y + used, h: box.h - used }
}

export function buildScene(def: ChartDef, data: ChartData, width: number, height: number): ChartScene {
  const p = new Painter(def, data, width, height), radius = def.area?.rounded ? 8 : 0
  p.as('area', () => p.box(def.area, { x: 0.5, y: 0.5, w: Math.max(0, width - 1), h: Math.max(0, height - 1) }, 'bg', 'border', radius))
  p.element('area', 'Chart area', { x: 0, y: 0, w: width, h: height })
  let box: Box = { x: PAD, y: PAD, w: width - PAD * 2, h: height - PAD * 2 }
  if (data.pivot?.buttons.length) { box = pivotRoom(data, box); drawButtons(p) }
  box = drawTitle(p, box)
  const plotted = data.series.some((s) => s.values.some((v) => v !== null))
  if (def.type !== 'map' && box.h > 60 && box.w > 80 && (plotted || !isPie(def))) box = layoutLegend(p, box, legendPosition(def, data), legendEntries(p))
  let scene: ChartScene = { width, height, shapes: p.shapes, plot: box, elements: p.elements, marks: p.marks, ...(radius ? { radius } : {}) }
  if (box.w < 20 || box.h < 20) return scene
  if (!plotted) {
    const text = data.pivot?.missing ? 'The PivotTable of this chart no longer exists' : data.pivot ? 'The PivotTable has no data to plot' : data.series.length ? 'No data to plot' : 'Select data to plot'
    p.write(text, box.x + box.w / 2, box.y + box.h / 2, { size: LABEL_SIZE, fill: 'muted' })
    return scene
  }
  const drawn = draw(p, box)
  scene = { ...scene, ...drawn, shapes: condense(p.shapes) }
  return scene
}

function draw(p: Painter, box: Box): { plot: Box; valueScale?: AxisScale } {
  switch (p.def.type) {
    case 'pie':
    case 'doughnut':
    case 'pieOfPie':
    case 'barOfPie':
      return { plot: drawPie(p, box) }
    case 'radar': return drawRadar(p, box)
    case 'surface': return drawSurface(p, box)
    case 'histogram':
    case 'pareto': return drawHistogram(p, box)
    case 'waterfall': return drawWaterfall(p, box)
    case 'boxWhisker': return drawBox(p, box)
    case 'funnel': return drawFunnel(p, box)
    case 'treemap': return drawTreemap(p, box)
    case 'sunburst': return drawSunburst(p, box)
    case 'map': return drawMapData(p, box)
    default: return drawAxesChart(p, box)
  }
}

// ---------------------------------------------------------------------------
// field buttons of PivotCharts
// ---------------------------------------------------------------------------

export interface ButtonBox extends Box { area: 'filters' | 'rows' | 'cols' | 'values'; index: number; label: string; filtered: boolean }
const BUTTON_H = 20

/** Where the field buttons stand: filters and values at the top, rows at the bottom, columns on the right. */
export function pivotButtons(data: ChartData, width: number, height: number): ButtonBox[] {
  const out: ButtonBox[] = [], w = (label: string) => Math.min(150, textWidth(label, 11) + 26)
  let x = PAD, bottom = PAD, right = PAD + BUTTON_H + 8
  for (const b of data.pivot?.buttons ?? []) {
    const bw = w(b.label)
    if (b.area === 'filters' || b.area === 'values') { if (x + bw < width) out.push({ ...b, x, y: 6, w: bw, h: BUTTON_H }); x += bw + 4 } else if (b.area === 'rows') { if (bottom + bw < width) out.push({ ...b, x: bottom, y: height - BUTTON_H - 6, w: bw, h: BUTTON_H }); bottom += bw + 4 } else { if (right + BUTTON_H < height) out.push({ ...b, x: width - bw - 6, y: right, w: bw, h: BUTTON_H }); right += BUTTON_H + 4 }
  }
  return out
}
function drawButtons(p: Painter): void {
  for (const b of pivotButtons(p.data, p.width, p.height)) p.as(`button:${b.area}:${b.index}`, () => {
    const mid = b.y + b.h / 2, x = b.x + b.w - 11
    p.add({ t: 'rect', x: r1(b.x), y: r1(b.y), w: r1(b.w), h: b.h, r: 2, fill: 'bg', stroke: 'axis', sw: 1 })
    p.write(ellipsize(b.label, 11, b.w - 24), b.x + 6, mid, { size: 11, fill: 'muted' }, 'start')
    // A funnel when the field is filtered, else an arrow.
    p.add({ t: 'path', d: b.filtered ? `M${r1(x - 4)} ${r1(mid - 4)}h8l-3 4v4l-2 -1.5v-2.5Z` : `M${r1(x - 3.5)} ${r1(mid - 2)}h7l-3.5 4.5Z`, fill: 'muted' })
  })
}
function pivotRoom(data: ChartData, box: Box): Box {
  const has = (a: string) => data.pivot!.buttons.some((b) => b.area === a), top = has('filters') || has('values') ? BUTTON_H : 0, bottom = has('rows') ? BUTTON_H + 2 : 0
  const cols = data.pivot!.buttons.filter((b) => b.area === 'cols'), right = cols.length ? Math.max(...cols.map((b) => Math.min(150, textWidth(b.label, 11) + 26))) : 0
  return { x: box.x, y: box.y + top, w: box.w - right, h: box.h - top - bottom }
}

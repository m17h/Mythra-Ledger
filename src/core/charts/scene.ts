/**
 * Chart layout: turns a chart definition + resolved data into a flat list of drawing primitives
 * (rects, paths, text, circles) in chart-local pixels at zoom 1. The renderer draws them as SVG.
 *
 * Colours are either literal "#rrggbb" (series colours) or theme tokens ('bg', 'text', 'muted',
 * 'grid', 'axis', 'border') that the renderer maps to CSS variables, so charts follow dark mode.
 * Pure TS (no DOM) — unit tested.
 */
import type { ChartDef, ChartType } from '../model/types'
import { formatCellValue } from '../format'
import type { ChartData, SeriesData } from './data'
import { niceScale, project, type AxisScale } from './scale'
import { seriesColor } from './palette'

/** Math.max over an array without spreading (spread overflows the call stack on huge arrays). -Infinity when empty, like Math.max(). */
function maxOf(xs: readonly number[]): number { let m = -Infinity; for (const x of xs) if (x > m) m = x; return m }

export type Paint = string

export type Shape =
  | { t: 'rect'; x: number; y: number; w: number; h: number; fill?: Paint; stroke?: Paint; sw?: number; tip?: string }
  | { t: 'path'; d: string; fill?: Paint; stroke?: Paint; sw?: number; dash?: string; opacity?: number; tip?: string }
  | { t: 'text'; x: number; y: number; text: string; size: number; fill: Paint; anchor: 'start' | 'middle' | 'end'; baseline: 'top' | 'middle' | 'bottom'; bold?: boolean; rotate?: number }
  | { t: 'circle'; cx: number; cy: number; r: number; fill?: Paint; stroke?: Paint; sw?: number; tip?: string }

export interface ChartScene {
  width: number
  height: number
  shapes: Shape[]
  /** Plot-area rectangle (for tests / hit-testing). */
  plot: { x: number; y: number; w: number; h: number }
  /** Value axis scale (cartesian charts). */
  valueScale?: AxisScale
}

export const TITLE_SIZE = 18.5
export const LABEL_SIZE = 12
const PAD = 10

/** Approximate text width (no DOM): average glyph ≈ 0.55em for Calibri/Segoe-like fonts. */
export function textWidth(text: string, size: number): number {
  let w = 0
  for (const ch of text) w += /[il.,:;'|!1 ]/.test(ch) ? 0.32 : /[MW@%]/.test(ch) ? 0.85 : /[A-Z]/.test(ch) ? 0.64 : 0.54
  return w * size
}

function ellipsize(text: string, size: number, max: number): string {
  if (textWidth(text, size) <= max) return text
  let t = text
  while (t.length > 1 && textWidth(t + '…', size) > max) t = t.slice(0, -1)
  return t + '…'
}

/** Format with binary noise removed relative to the value's own magnitude (1e-12 stays 1e-12). */
const fmtNum = (v: number, fmt: string | undefined) => {
  const f = fmt && fmt !== '@' ? fmt : undefined
  return formatCellValue(Number.isFinite(v) ? Number(v.toPrecision(12)) : v, f).text
}

const r1 = (v: number) => Math.round(v * 10) / 10

interface Box {
  x: number
  y: number
  w: number
  h: number
}

/** The default chart title: the series name for single-series charts, else "Chart Title". */
export function chartTitle(def: ChartDef, data: ChartData): string {
  if (def.title !== undefined) return def.title
  if (data.series.length === 1) return data.series[0].name
  return 'Chart Title'
}

export function legendPosition(def: ChartDef, data: ChartData): NonNullable<ChartDef['legend']> {
  if (def.legend) return def.legend
  const pie = def.type === 'pie' || def.type === 'doughnut'
  return pie || data.series.length > 1 ? 'bottom' : 'none'
}

interface LegendEntry {
  label: string
  color: string
  kind: 'box' | 'line' | 'dot'
}

function legendEntries(def: ChartDef, data: ChartData): LegendEntry[] {
  if (def.type === 'pie' || def.type === 'doughnut') {
    return data.categories.map((c, i) => ({ label: c, color: seriesColor(i, def.palette, data.colors), kind: 'box' as const }))
  }
  return data.series.map((s) => ({
    label: s.name,
    color: s.color,
    kind: s.type === 'line' || s.type === 'radar' ? 'line' : s.type === 'scatter' || s.type === 'bubble' ? 'dot' : 'box'
  }))
}

/** Reserve space for and draw the legend; returns the remaining box. */
function layoutLegend(shapes: Shape[], box: Box, pos: string, entries: LegendEntry[]): Box {
  if (pos === 'none' || !entries.length) return box
  const size = LABEL_SIZE
  const sw = 18
  const itemW = (e: LegendEntry) => sw + 5 + textWidth(e.label, size)
  const drawEntry = (e: LegendEntry, x: number, y: number, maxLabel: number) => {
    const cy = y + size * 0.6
    if (e.kind === 'line') shapes.push({ t: 'path', d: `M${r1(x)} ${r1(cy)}h${sw}`, stroke: e.color, sw: 2.25 })
    else if (e.kind === 'dot') shapes.push({ t: 'circle', cx: x + sw / 2, cy, r: 3.5, fill: e.color })
    else shapes.push({ t: 'rect', x: x + sw / 2 - 4.5, y: cy - 4.5, w: 9, h: 9, fill: e.color })
    shapes.push({ t: 'text', x: x + sw + 5, y: cy, text: ellipsize(e.label, size, maxLabel), size, fill: 'muted', anchor: 'start', baseline: 'middle' })
  }
  const rowH = size * 1.5
  if (pos === 'right' || pos === 'left') {
    const maxLabel = Math.max(30, box.w * 0.3)
    const w = Math.min(maxOf(entries.map(itemW)), sw + 5 + maxLabel) + 8
    const shown = entries.slice(0, Math.max(1, Math.floor(box.h / rowH)))
    const total = shown.length * rowH
    const x = pos === 'right' ? box.x + box.w - w + 4 : box.x
    let y = box.y + Math.max(0, (box.h - total) / 2)
    for (const e of shown) {
      drawEntry(e, x, y, maxLabel)
      y += rowH
    }
    return pos === 'right' ? { ...box, w: box.w - w - 6 } : { ...box, x: box.x + w + 6, w: box.w - w - 6 }
  }
  // top / bottom: wrap into centred rows
  const gap = 14
  const maxLabel = Math.max(40, box.w * 0.45)
  const rows: LegendEntry[][] = [[]]
  let lineW = 0
  for (const e of entries) {
    const w = Math.min(itemW(e), sw + 5 + maxLabel) + gap
    if (lineW + w > box.w && rows[rows.length - 1].length) {
      if (rows.length >= 3) break
      rows.push([])
      lineW = 0
    }
    rows[rows.length - 1].push(e)
    lineW += w
  }
  const h = rows.length * rowH
  let y = pos === 'bottom' ? box.y + box.h - h : box.y
  for (const row of rows) {
    const widths = row.map((e) => Math.min(itemW(e), sw + 5 + maxLabel))
    const total = widths.reduce((a, b) => a + b, 0) + gap * (row.length - 1)
    let x = box.x + Math.max(0, (box.w - total) / 2)
    row.forEach((e, i) => {
      drawEntry(e, x, y, maxLabel)
      x += widths[i] + gap
    })
    y += rowH
  }
  return pos === 'bottom' ? { ...box, h: box.h - h - 4 } : { ...box, y: box.y + h + 4, h: box.h - h - 4 }
}

export function buildScene(def: ChartDef, data: ChartData, width: number, height: number): ChartScene {
  const shapes: Shape[] = []
  shapes.push({ t: 'rect', x: 0.5, y: 0.5, w: Math.max(0, width - 1), h: Math.max(0, height - 1), fill: 'bg', stroke: 'border', sw: 1 })
  let box: Box = { x: PAD, y: PAD, w: width - PAD * 2, h: height - PAD * 2 }
  const title = chartTitle(def, data)
  if (title && box.h > TITLE_SIZE * 3) {
    shapes.push({ t: 'text', x: width / 2, y: box.y, text: ellipsize(title, TITLE_SIZE, box.w), size: TITLE_SIZE, fill: 'muted', anchor: 'middle', baseline: 'top' })
    box = { ...box, y: box.y + TITLE_SIZE * 1.45, h: box.h - TITLE_SIZE * 1.45 }
  }
  if (box.h > 60 && box.w > 80) box = layoutLegend(shapes, box, legendPosition(def, data), legendEntries(def, data))
  const plotted = data.series.some((s) => s.values.some((v) => v !== null))
  let scene: ChartScene = { width, height, shapes, plot: box }
  if (box.w < 20 || box.h < 20) return scene
  if (!plotted) {
    shapes.push({ t: 'text', x: box.x + box.w / 2, y: box.y + box.h / 2, text: data.series.length ? 'No data to plot' : 'Select data to plot', size: LABEL_SIZE, fill: 'muted', anchor: 'middle', baseline: 'middle' })
    return scene
  }
  switch (def.type) {
    case 'pie':
    case 'doughnut':
      drawPie(shapes, def, data, box)
      break
    case 'radar':
      scene = { ...scene, ...drawRadar(shapes, def, data, box) }
      break
    case 'scatter':
    case 'bubble':
      scene = { ...scene, ...drawScatter(shapes, def, data, box) }
      break
    default:
      scene = { ...scene, ...drawCartesian(shapes, def, data, box) }
  }
  return scene
}

// ---------------------------------------------------------------------------
// cartesian (column, bar, line, area, stock, combo)
// ---------------------------------------------------------------------------

interface Stack {
  lo: (number | null)[][]
  hi: (number | null)[][]
}

/** Per-series [lo, hi] extents of each point after stacking (percent => 0..1). */
/**
 * Per-series [lo, hi] extents of each point after stacking (percent => 0..1). Series only stack with
 * series of the same effective plot type on the same axis (combo: columns stack with columns, the
 * line on the secondary axis stands alone). Unstacked lines have lo = hi (no zero baseline).
 */
export function stackSeries(series: SeriesData[], n: number, mode: 'none' | 'stacked' | 'percent'): Stack {
  const lo = series.map(() => new Array<number | null>(n).fill(null))
  const hi = series.map(() => new Array<number | null>(n).fill(null))
  const groups = new Map<string, number[]>()
  series.forEach((s, k) => {
    const key = `${s.type === 'bar' ? 'column' : s.type}|${s.secondary ? 2 : 1}`
    const g = groups.get(key)
    if (g) g.push(k)
    else groups.set(key, [k])
  })
  for (const members of groups.values()) {
    for (let i = 0; i < n; i++) {
      let pos = 0
      let neg = 0
      let total = 0
      if (mode === 'percent') for (const k of members) total += Math.abs(series[k].values[i] ?? 0)
      for (const k of members) {
        const s = series[k]
        const raw = s.values[i]
        if (raw === null || raw === undefined) continue
        if (mode === 'none') {
          lo[k][i] = s.type === 'line' || s.type === 'radar' || s.type === 'scatter' || s.type === 'bubble' || s.type === 'stock' ? raw : 0
          hi[k][i] = raw
          continue
        }
        const v = mode === 'percent' ? (total ? raw / total : 0) : raw
        if (v >= 0) {
          lo[k][i] = pos
          hi[k][i] = pos + v
          pos += v
        } else {
          lo[k][i] = neg
          hi[k][i] = neg + v
          neg += v
        }
      }
    }
  }
  return { lo, hi }
}

function extent(stack: Stack, idx: number[]): { min: number; max: number } {
  let min = Infinity
  let max = -Infinity
  for (const k of idx) {
    for (const arr of [stack.lo[k], stack.hi[k]]) {
      for (const v of arr) {
        if (v === null) continue
        if (v < min) min = v
        if (v > max) max = v
      }
    }
  }
  if (min === Infinity) return { min: 0, max: 1 }
  return { min, max }
}

function categoryLabelStep(labels: string[], slot: number, size: number, rotated: boolean): number {
  if (!labels.length) return 1
  if (rotated) return Math.max(1, Math.ceil((size * 1.35) / Math.max(1e-6, slot)))
  const maxW = maxOf(labels.map((l) => textWidth(l, size)))
  return Math.max(1, Math.ceil((maxW + 6) / Math.max(1e-6, slot)))
}

function drawCartesian(shapes: Shape[], def: ChartDef, data: ChartData, box: Box): Partial<ChartScene> {
  const horizontal = def.type === 'bar' || (def.type === 'combo' && data.series.every((s) => s.type === 'bar'))
  const n = data.categories.length
  const stackMode = def.stacked ?? 'none'
  const primary = data.series.map((_, k) => k).filter((k) => !data.series[k].secondary)
  const secondary = data.series.map((_, k) => k).filter((k) => data.series[k].secondary)
  const isStock = def.type === 'stock' && (data.series.length === 3 || data.series.length === 4)
  // Lines are only stacked in "stacked line" charts; in combos only like-typed series stack.
  const stack = stackSeries(data.series, n, stackMode)
  const fmt = stackMode === 'percent' ? '0%' : data.valueFormat
  const size = LABEL_SIZE
  const anyArea = data.series.some((s) => s.type === 'area' || s.type === 'column' || s.type === 'bar')

  // Axis titles
  let plot = { ...box }
  const yTitle = def.yAxisTitle
  const xTitle = def.xAxisTitle
  if (yTitle) {
    const t = horizontal ? undefined : yTitle
    if (t) {
      shapes.push({ t: 'text', x: plot.x + size * 0.6, y: plot.y + plot.h / 2, text: ellipsize(t, size, plot.h), size, fill: 'muted', anchor: 'middle', baseline: 'middle', rotate: -90, bold: true })
      plot = { ...plot, x: plot.x + size * 1.6, w: plot.w - size * 1.6 }
    }
  }
  if (xTitle) {
    shapes.push({ t: 'text', x: plot.x + plot.w / 2, y: plot.y + plot.h, text: ellipsize(xTitle, size, plot.w), size, fill: 'muted', anchor: 'middle', baseline: 'bottom', bold: true })
    plot = { ...plot, h: plot.h - size * 1.6 }
  }
  if (horizontal && yTitle) {
    shapes.push({ t: 'text', x: plot.x + plot.w / 2, y: plot.y + plot.h, text: ellipsize(yTitle, size, plot.w), size, fill: 'muted', anchor: 'middle', baseline: 'bottom', bold: true })
    plot = { ...plot, h: plot.h - size * 1.6 }
  }

  // Value scale(s)
  const valueLen = horizontal ? plot.w : plot.h
  const ext = isStock ? extent(stack, data.series.map((_, k) => k)) : extent(stack, primary.length ? primary : data.series.map((_, k) => k))
  const maxTicks = Math.max(2, Math.floor(valueLen / (horizontal ? 70 : 36)))
  const pct = stackMode === 'percent'
  const scale = niceScale(ext.min, ext.max, { maxTicks, includeZero: anyArea && !isStock, ...(pct ? { fixedMin: ext.min < 0 ? -1 : 0, fixedMax: ext.max > 0 ? 1 : 0 } : {}) })
  const ext2 = secondary.length ? extent(stack, secondary) : null
  const scale2 = ext2 ? niceScale(ext2.min, ext2.max, { maxTicks: scale.ticks.length - 1, includeZero: anyArea }) : null
  const tickLabels = scale.ticks.map((t) => fmtNum(t, fmt))
  const tick2Labels = scale2 ? scale2.ticks.map((t) => fmtNum(t, data.valueFormat)) : []

  // Category labels
  let catLabels = data.categories
  let rotated = false
  if (horizontal) {
    const maxW = Math.min(plot.w * 0.35, Math.max(0, ...catLabels.map((l) => textWidth(l, size))))
    catLabels = catLabels.map((l) => ellipsize(l, size, maxW))
    plot = { ...plot, x: plot.x + maxW + 8, w: plot.w - maxW - 8 }
    plot = { ...plot, h: plot.h - size * 1.6 }
  } else {
    const valW = maxOf(tickLabels.map((l) => textWidth(l, size))) + 8
    plot = { ...plot, x: plot.x + valW, w: plot.w - valW }
    if (scale2) {
      const w2 = maxOf(tick2Labels.map((l) => textWidth(l, size))) + 8
      plot = { ...plot, w: plot.w - w2 }
    }
    const slot = plot.w / Math.max(1, n)
    const maxW = Math.max(0, ...catLabels.map((l) => textWidth(l, size)))
    if (maxW > slot - 4 && n > 1) {
      rotated = true
      const cap = plot.h * 0.35
      catLabels = catLabels.map((l) => ellipsize(l, size, cap / 0.71))
      const used = Math.min(cap, Math.max(0, ...catLabels.map((l) => textWidth(l, size))) * 0.71 + size)
      plot = { ...plot, h: plot.h - used - 4 }
    } else plot = { ...plot, h: plot.h - size * 1.6 }
  }
  if (plot.w < 10 || plot.h < 10) return { plot, valueScale: scale }

  const vAt = (v: number, s: AxisScale = scale) => (horizontal ? project(v, s, plot.x, plot.x + plot.w) : project(v, s, plot.y + plot.h, plot.y))
  const slot = (horizontal ? plot.h : plot.w) / Math.max(1, n)
  // Excel draws the first bar-chart category at the bottom.
  const catCenter = (i: number) => (horizontal ? plot.y + plot.h - (i + 0.5) * slot : plot.x + (i + 0.5) * slot)

  // Gridlines + value tick labels
  if (def.gridlines !== false) {
    let d = ''
    for (const t of scale.ticks) {
      const p = r1(vAt(t)) + 0.5
      d += horizontal ? `M${p} ${r1(plot.y)}V${r1(plot.y + plot.h)}` : `M${r1(plot.x)} ${p}H${r1(plot.x + plot.w)}`
    }
    shapes.push({ t: 'path', d, stroke: 'grid', sw: 1 })
  }
  scale.ticks.forEach((t, i) => {
    const p = vAt(t)
    if (horizontal) shapes.push({ t: 'text', x: p, y: plot.y + plot.h + 4, text: tickLabels[i], size, fill: 'muted', anchor: 'middle', baseline: 'top' })
    else shapes.push({ t: 'text', x: plot.x - 6, y: p, text: tickLabels[i], size, fill: 'muted', anchor: 'end', baseline: 'middle' })
  })
  if (scale2) {
    scale2.ticks.forEach((t, i) => {
      shapes.push({ t: 'text', x: plot.x + plot.w + 6, y: vAt(t, scale2), text: tick2Labels[i], size, fill: 'muted', anchor: 'start', baseline: 'middle' })
    })
  }

  // Series
  const barSeries = data.series.map((_, k) => k).filter((k) => data.series[k].type === 'column' || data.series[k].type === 'bar')
  const clustered = stackMode === 'none'
  const groups = clustered ? Math.max(1, barSeries.length) : 1
  const gapRatio = clustered ? 1.5 : 1.0
  const barW = slot / (groups + gapRatio)
  const labelShapes: Shape[] = []

  if (isStock) drawStock(shapes, data, n, catCenter, vAt, slot)
  else {
    // areas first (behind), then bars, then lines
    const order = [...data.series.keys()].sort((a, b) => rank(data.series[a].type) - rank(data.series[b].type))
    for (const k of order) {
      const s = data.series[k]
      const sc = s.secondary && scale2 ? scale2 : scale
      const lo = stack.lo[k]
      const hi = stack.hi[k]
      if (s.type === 'column' || s.type === 'bar') {
        const gi = clustered ? barSeries.indexOf(k) : 0
        let d = ''
        const tips = n <= 300
        for (let i = 0; i < n; i++) {
          if (hi[i] === null) continue
          const a = vAt(lo[i] ?? 0, sc)
          const b = vAt(hi[i]!, sc)
          const c0 = catCenter(i) - (groups * barW) / 2 + gi * barW
          const raw = s.values[i]!
          if (horizontal) {
            const y = c0
            const x = Math.min(a, b)
            const w = Math.abs(b - a)
            if (tips) shapes.push({ t: 'rect', x: r1(x), y: r1(y), w: r1(Math.max(w, 0.5)), h: r1(barW), fill: s.color, tip: `${s.name}: ${data.categories[i]}, ${fmtNum(raw, data.valueFormat)}` })
            else d += `M${r1(x)} ${r1(y)}h${r1(Math.max(w, 0.5))}v${r1(barW)}h${-r1(Math.max(w, 0.5))}Z`
            if (def.dataLabels) labelShapes.push({ t: 'text', x: Math.max(a, b) + 3, y: y + barW / 2, text: fmtNum(raw, fmt === '0%' ? data.valueFormat : fmt), size: size - 1, fill: 'muted', anchor: 'start', baseline: 'middle' })
          } else {
            const x = c0
            const y = Math.min(a, b)
            const h = Math.abs(b - a)
            if (tips) shapes.push({ t: 'rect', x: r1(x), y: r1(y), w: r1(barW), h: r1(Math.max(h, 0.5)), fill: s.color, tip: `${s.name}: ${data.categories[i]}, ${fmtNum(raw, data.valueFormat)}` })
            else d += `M${r1(x)} ${r1(y)}h${r1(barW)}v${r1(Math.max(h, 0.5))}h${-r1(barW)}Z`
            if (def.dataLabels) labelShapes.push({ t: 'text', x: x + barW / 2, y: raw >= 0 ? y - 3 : y + h + 3, text: fmtNum(raw, data.valueFormat), size: size - 1, fill: 'muted', anchor: 'middle', baseline: raw >= 0 ? 'bottom' : 'top' })
          }
        }
        if (d) shapes.push({ t: 'path', d, fill: s.color })
      } else if (s.type === 'area') {
        const xs = (i: number) => (n > 1 ? plot.x + (i / (n - 1)) * plot.w : catCenter(i))
        let top = ''
        let bottom = ''
        for (let i = 0; i < n; i++) {
          const yh = vAt(hi[i] ?? lo[i] ?? 0, sc)
          top += `${i ? 'L' : 'M'}${r1(xs(i))} ${r1(yh)}`
        }
        for (let i = n - 1; i >= 0; i--) bottom += `L${r1(xs(i))} ${r1(vAt(clustered ? Math.max(sc.min, Math.min(0, sc.max)) : lo[i] ?? 0, sc))}`
        shapes.push({ t: 'path', d: top + bottom + 'Z', fill: s.color, opacity: clustered && data.series.length > 1 ? 0.85 : 1, tip: s.name })
      } else {
        // line
        const pts: ([number, number] | null)[] = []
        for (let i = 0; i < n; i++) {
          const v = hi[i]
          pts.push(v === null ? null : [catCenter(i), vAt(v, sc)])
        }
        const d = linePath(pts, plot.w)
        if (d) shapes.push({ t: 'path', d, stroke: s.color, sw: 2.25, tip: s.name })
        if (n <= 40 && (def.style?.markers === true || n === 1)) {
          pts.forEach((p, i) => p && shapes.push({ t: 'circle', cx: r1(p[0]), cy: r1(p[1]), r: 3, fill: s.color, tip: `${s.name}: ${data.categories[i]}, ${fmtNum(s.values[i]!, data.valueFormat)}` }))
        }
        if (def.dataLabels && n <= 60) pts.forEach((p, i) => p && labelShapes.push({ t: 'text', x: p[0], y: p[1] - 5, text: fmtNum(s.values[i]!, data.valueFormat), size: size - 1, fill: 'muted', anchor: 'middle', baseline: 'bottom' }))
      }
    }
  }

  // Category axis line (crosses at zero) + labels
  const zero = Math.max(scale.min, Math.min(0, scale.max))
  const axisPos = r1(vAt(zero)) + 0.5
  shapes.push({ t: 'path', d: horizontal ? `M${axisPos} ${r1(plot.y)}V${r1(plot.y + plot.h)}` : `M${r1(plot.x)} ${axisPos}H${r1(plot.x + plot.w)}`, stroke: 'axis', sw: 1 })
  const step = categoryLabelStep(catLabels, slot, size, rotated)
  for (let i = 0; i < n; i += step) {
    const c = catCenter(i)
    if (horizontal) shapes.push({ t: 'text', x: plot.x - 6, y: c, text: catLabels[i], size, fill: 'muted', anchor: 'end', baseline: 'middle' })
    else if (rotated) shapes.push({ t: 'text', x: c, y: plot.y + plot.h + 6, text: catLabels[i], size, fill: 'muted', anchor: 'end', baseline: 'middle', rotate: -45 })
    else shapes.push({ t: 'text', x: c, y: plot.y + plot.h + 5, text: catLabels[i], size, fill: 'muted', anchor: 'middle', baseline: 'top' })
  }
  for (const s of labelShapes) shapes.push(s)
  return { plot, valueScale: scale }
}

function rank(t: ChartType): number {
  return t === 'area' ? 0 : t === 'column' || t === 'bar' ? 1 : 2
}

/**
 * Polyline through points (null = gap). Very long series are decimated to min/max per pixel
 * column so a 100k-point line stays cheap to draw.
 */
export function linePath(pts: ([number, number] | null)[], widthPx: number): string {
  const n = pts.length
  if (n > widthPx * 2 && widthPx > 0) {
    let d = ''
    let bucket = -1
    let lo: [number, number] | null = null
    let hi: [number, number] | null = null
    let pen = false
    const flush = () => {
      if (!lo || !hi) return
      const [a, b] = lo[0] <= hi[0] ? [lo, hi] : [hi, lo]
      d += `${pen ? 'L' : 'M'}${r1(a[0])} ${r1(a[1])}L${r1(b[0])} ${r1(b[1])}`
      pen = true
    }
    for (const p of pts) {
      if (!p) {
        flush()
        lo = hi = null
        pen = false
        continue
      }
      const b = Math.floor(p[0])
      if (b !== bucket) {
        flush()
        bucket = b
        lo = hi = p
      } else {
        if (p[1] < lo![1]) lo = p
        if (p[1] > hi![1]) hi = p
      }
    }
    flush()
    return d
  }
  let d = ''
  let pen = false
  for (const p of pts) {
    if (!p) {
      pen = false
      continue
    }
    d += `${pen ? 'L' : 'M'}${r1(p[0])} ${r1(p[1])}`
    pen = true
  }
  return d
}

function drawStock(shapes: Shape[], data: ChartData, n: number, at: (i: number) => number, vAt: (v: number) => number, slot: number): void {
  const ohlc = data.series.length === 4
  const [open, high, low, close] = ohlc ? data.series : [null, data.series[0], data.series[1], data.series[2]]
  let wick = ''
  let closeTicks = ''
  const w = Math.max(2, Math.min(12, slot * 0.5))
  for (let i = 0; i < n; i++) {
    const c = r1(at(i)) + 0.5
    const h = high.values[i]
    const l = low.values[i]
    if (h !== null && l !== null) wick += `M${c} ${r1(vAt(h))}V${r1(vAt(l))}`
    const cl = close.values[i]
    if (!ohlc && cl !== null) closeTicks += `M${c} ${r1(vAt(cl))}h${r1(w / 2 + 1)}`
    if (ohlc && open && cl !== null && open.values[i] !== null) {
      const o = open.values[i]!
      const y1 = vAt(Math.max(o, cl))
      const y2 = vAt(Math.min(o, cl))
      shapes.push({ t: 'rect', x: r1(c - w / 2), y: r1(y1), w: r1(w), h: r1(Math.max(1, y2 - y1)), fill: cl >= o ? 'bg' : 'text', stroke: 'text', sw: 1, tip: `${data.categories[i]}: O ${o} H ${h} L ${l} C ${cl}` })
    }
  }
  shapes.push({ t: 'path', d: wick, stroke: 'text', sw: 1 })
  if (closeTicks) shapes.push({ t: 'path', d: closeTicks, stroke: 'text', sw: 1.5 })
}

// ---------------------------------------------------------------------------
// pie / doughnut
// ---------------------------------------------------------------------------

function arcPath(cx: number, cy: number, r: number, ri: number, a0: number, a1: number): string {
  const full = a1 - a0 >= Math.PI * 2 - 1e-6
  if (full) {
    // A single 360° arc has identical endpoints (SVG draws nothing): use two half circles.
    const circle = (rad: number, sweep: 0 | 1) => `M${r1(cx - rad)} ${r1(cy)}A${r1(rad)} ${r1(rad)} 0 1 ${sweep} ${r1(cx + rad)} ${r1(cy)}A${r1(rad)} ${r1(rad)} 0 1 ${sweep} ${r1(cx - rad)} ${r1(cy)}Z`
    return ri > 0 ? circle(r, 1) + circle(ri, 0) : circle(r, 1)
  }
  const large = a1 - a0 > Math.PI ? 1 : 0
  const p = (rad: number, a: number) => `${r1(cx + rad * Math.cos(a))} ${r1(cy + rad * Math.sin(a))}`
  if (ri <= 0) return `M${r1(cx)} ${r1(cy)}L${p(r, a0)}A${r1(r)} ${r1(r)} 0 ${large} 1 ${p(r, a1)}Z`
  return `M${p(r, a0)}A${r1(r)} ${r1(r)} 0 ${large} 1 ${p(r, a1)}L${p(ri, a1)}A${r1(ri)} ${r1(ri)} 0 ${large} 0 ${p(ri, a0)}Z`
}

export function pieSlices(values: (number | null)[]): { index: number; value: number; a0: number; a1: number; fraction: number }[] {
  const vals = values.map((v) => Math.abs(v ?? 0))
  const total = vals.reduce((a, b) => a + b, 0)
  const out: { index: number; value: number; a0: number; a1: number; fraction: number }[] = []
  if (!total) return out
  let a = -Math.PI / 2
  vals.forEach((v, i) => {
    if (!v) return
    const da = (v / total) * Math.PI * 2
    out.push({ index: i, value: values[i]!, a0: a, a1: a + da, fraction: v / total })
    a += da
  })
  return out
}

function drawPie(shapes: Shape[], def: ChartDef, data: ChartData, box: Box): void {
  const s = data.series[0]
  if (!s) return
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const r = Math.max(4, Math.min(box.w, box.h) / 2 - 4)
  const ri = def.type === 'doughnut' ? r * 0.5 : 0
  for (const sl of pieSlices(s.values)) {
    const color = def.series[0]?.color && data.categories.length === 1 ? data.series[0].color : seriesColor(sl.index, def.palette, data.colors)
    shapes.push({ t: 'path', d: arcPath(cx, cy, r, ri, sl.a0, sl.a1), fill: color, stroke: 'bg', sw: 1.5, tip: `${data.categories[sl.index]}: ${fmtNum(sl.value, data.valueFormat)} (${Math.round(sl.fraction * 100)}%)` })
    if (def.dataLabels && sl.fraction >= 0.03) {
      const mid = (sl.a0 + sl.a1) / 2
      const lr = ri ? (r + ri) / 2 : r * 0.65
      shapes.push({ t: 'text', x: cx + lr * Math.cos(mid), y: cy + lr * Math.sin(mid), text: `${Math.round(sl.fraction * 100)}%`, size: LABEL_SIZE, fill: '#FFFFFF', anchor: 'middle', baseline: 'middle', bold: true })
    }
  }
}

// ---------------------------------------------------------------------------
// scatter / bubble
// ---------------------------------------------------------------------------

function drawScatter(shapes: Shape[], def: ChartDef, data: ChartData, box: Box): Partial<ChartScene> {
  const size = LABEL_SIZE
  const xsOf = (s: SeriesData) => s.xValues ?? s.values.map((_, i) => i + 1)
  let xmin = Infinity
  let xmax = -Infinity
  let ymin = Infinity
  let ymax = -Infinity
  for (const s of data.series) {
    const xs = xsOf(s)
    s.values.forEach((y, i) => {
      const x = xs[i]
      if (y === null || x === null || x === undefined) return
      xmin = Math.min(xmin, x)
      xmax = Math.max(xmax, x)
      ymin = Math.min(ymin, y)
      ymax = Math.max(ymax, y)
    })
  }
  if (xmin === Infinity) return {}
  let plot = { ...box }
  if (def.yAxisTitle) {
    shapes.push({ t: 'text', x: plot.x + size * 0.6, y: plot.y + plot.h / 2, text: def.yAxisTitle, size, fill: 'muted', anchor: 'middle', baseline: 'middle', rotate: -90, bold: true })
    plot = { ...plot, x: plot.x + size * 1.6, w: plot.w - size * 1.6 }
  }
  if (def.xAxisTitle) {
    shapes.push({ t: 'text', x: plot.x + plot.w / 2, y: plot.y + plot.h, text: def.xAxisTitle, size, fill: 'muted', anchor: 'middle', baseline: 'bottom', bold: true })
    plot = { ...plot, h: plot.h - size * 1.6 }
  }
  const ys = niceScale(ymin, ymax, { maxTicks: Math.max(2, Math.floor(plot.h / 36)) })
  const yLabels = ys.ticks.map((t) => fmtNum(t, data.valueFormat))
  const yw = maxOf(yLabels.map((l) => textWidth(l, size))) + 8
  plot = { ...plot, x: plot.x + yw, w: plot.w - yw, h: plot.h - size * 1.6 }
  const xs = niceScale(xmin, xmax, { maxTicks: Math.max(2, Math.floor(plot.w / 70)) })
  const px = (v: number) => project(v, xs, plot.x, plot.x + plot.w)
  const py = (v: number) => project(v, ys, plot.y + plot.h, plot.y)
  if (def.gridlines !== false) {
    let d = ''
    for (const t of ys.ticks) d += `M${r1(plot.x)} ${r1(py(t)) + 0.5}H${r1(plot.x + plot.w)}`
    for (const t of xs.ticks) d += `M${r1(px(t)) + 0.5} ${r1(plot.y)}V${r1(plot.y + plot.h)}`
    shapes.push({ t: 'path', d, stroke: 'grid', sw: 1 })
  }
  ys.ticks.forEach((t, i) => shapes.push({ t: 'text', x: plot.x - 6, y: py(t), text: yLabels[i], size, fill: 'muted', anchor: 'end', baseline: 'middle' }))
  xs.ticks.forEach((t) => shapes.push({ t: 'text', x: px(t), y: plot.y + plot.h + 5, text: fmtNum(t, data.xFormat), size, fill: 'muted', anchor: 'middle', baseline: 'top' }))
  const bubble = def.type === 'bubble'
  let maxSize = 0
  if (bubble) for (const s of data.series) for (const z of s.sizes ?? []) if (z && Math.abs(z) > maxSize) maxSize = Math.abs(z)
  const maxR = Math.min(plot.w, plot.h) * 0.12
  for (const s of data.series) {
    const xv = xsOf(s)
    const lines = def.style?.lines === true
    if (lines) {
      const pts = s.values.map((y, i) => {
        const x = xv[i]
        return y === null || x === null || x === undefined || !Number.isFinite(x) || !Number.isFinite(y) ? null : ([px(x), py(y)] as [number, number])
      })
      shapes.push({ t: 'path', d: linePath(pts, plot.w), stroke: s.color, sw: 2 })
    }
    const many = s.values.length > 3000
    let dots = ''
    s.values.forEach((y, i) => {
      const x = xv[i]
      if (y === null || x === null || x === undefined) return
      const cx = r1(px(x))
      const cy = r1(py(y))
      if (bubble) {
        const z = Math.abs(s.sizes?.[i] ?? 0)
        const r = maxSize ? Math.max(2, Math.sqrt(z / maxSize) * maxR) : 4
        shapes.push({ t: 'circle', cx, cy, r: r1(r), fill: s.color, stroke: 'bg', sw: 1, tip: `${s.name}: (${fmtNum(x, data.xFormat)}, ${fmtNum(y, data.valueFormat)}) size ${z}` })
      } else if (many) dots += `M${cx - 1.5} ${cy}h3`
      else shapes.push({ t: 'circle', cx, cy, r: 3.5, fill: s.color, tip: `${s.name}: (${fmtNum(x, data.xFormat)}, ${fmtNum(y, data.valueFormat)})` })
    })
    if (dots) shapes.push({ t: 'path', d: dots, stroke: s.color, sw: 3 })
  }
  return { plot, valueScale: ys }
}

// ---------------------------------------------------------------------------
// radar
// ---------------------------------------------------------------------------

function drawRadar(shapes: Shape[], def: ChartDef, data: ChartData, box: Box): Partial<ChartScene> {
  const n = data.categories.length
  const size = LABEL_SIZE
  const labelW = Math.min(box.w * 0.2, Math.max(0, ...data.categories.map((c) => textWidth(c, size))))
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const r = Math.max(10, Math.min(box.w / 2 - labelW - 8, box.h / 2 - size * 1.5))
  let lo = Infinity
  let hi = -Infinity
  for (const s of data.series) for (const v of s.values) if (v !== null) { lo = Math.min(lo, v); hi = Math.max(hi, v) }
  const scale = niceScale(Math.min(0, lo), hi, { maxTicks: Math.max(2, Math.floor(r / 28)), includeZero: true })
  const ang = (i: number) => -Math.PI / 2 + (i / Math.max(1, n)) * Math.PI * 2
  const rad = (v: number) => ((v - scale.min) / (scale.max - scale.min || 1)) * r
  let grid = ''
  for (const t of scale.ticks) {
    const rr = rad(t)
    for (let i = 0; i <= n; i++) grid += `${i ? 'L' : 'M'}${r1(cx + rr * Math.cos(ang(i % n)))} ${r1(cy + rr * Math.sin(ang(i % n)))}`
  }
  for (let i = 0; i < n; i++) grid += `M${r1(cx)} ${r1(cy)}L${r1(cx + r * Math.cos(ang(i)))} ${r1(cy + r * Math.sin(ang(i)))}`
  shapes.push({ t: 'path', d: grid, stroke: 'grid', sw: 1 })
  scale.ticks.forEach((t) => shapes.push({ t: 'text', x: cx + 4, y: cy - rad(t), text: fmtNum(t, data.valueFormat), size: size - 1, fill: 'muted', anchor: 'start', baseline: 'middle' }))
  data.categories.forEach((c, i) => {
    const a = ang(i)
    const x = cx + (r + 6) * Math.cos(a)
    const y = cy + (r + 6) * Math.sin(a)
    const anchor = Math.abs(Math.cos(a)) < 0.2 ? 'middle' : Math.cos(a) > 0 ? 'start' : 'end'
    shapes.push({ t: 'text', x, y, text: ellipsize(c, size, labelW + 4), size, fill: 'muted', anchor, baseline: Math.sin(a) < -0.9 ? 'bottom' : Math.sin(a) > 0.9 ? 'top' : 'middle' })
  })
  for (const s of data.series) {
    let d = ''
    let pen = false
    s.values.forEach((v, i) => {
      if (v === null) return
      d += `${pen ? 'L' : 'M'}${r1(cx + rad(v) * Math.cos(ang(i)))} ${r1(cy + rad(v) * Math.sin(ang(i)))}`
      pen = true
    })
    if (d) shapes.push({ t: 'path', d: d + 'Z', stroke: s.color, sw: 2.25, fill: def.style?.filled ? s.color : undefined, opacity: def.style?.filled ? 0.5 : undefined, tip: s.name })
  }
  return { plot: { x: cx - r, y: cy - r, w: r * 2, h: r * 2 }, valueScale: scale }
}

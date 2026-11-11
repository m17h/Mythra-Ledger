/**
 * Sparkline geometry: values -> points/bars inside a cell rectangle, plus marker colours.
 * Pure TS (no DOM) — unit tested; the canvas renderer only strokes/fills the result.
 */
import type { SparklineGroup } from '../model/types'
import { isError } from '../model/types'
import type { Workbook } from '../model/workbook'
import { readRef } from './data'

/** Sparkline data: numbers, null for blanks/text/errors (shown as gaps, or zero/span by setting). */
export function sparklineValues(wb: Workbook, hostSheetId: string, source: string): (number | null)[] {
  const cells = readRef(wb, hostSheetId, source)
  if (!cells) return []
  return cells.values.slice(0, 5000).map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : v === null || v === '' || isError(v) || typeof v === 'string' ? null : v ? 1 : 0))
}

export interface SparkRange {
  min: number
  max: number
}

/** Apply the group's "show empty cells as" setting (zero) — before bounds are computed. */
export function effectiveSparkValues(group: SparklineGroup, values: (number | null)[]): (number | null)[] {
  return group.displayEmptyCellsAs === 'zero' ? values.map((v) => v ?? 0) : values
}

/** Values of one sparkline of a group, ready for bounds and geometry. */
export function groupSparkValues(wb: Workbook, hostSheetId: string, group: SparklineGroup, index: number): (number | null)[] {
  return effectiveSparkValues(group, sparklineValues(wb, hostSheetId, group.sparklines[index].source))
}

export function valueRange(values: (number | null)[]): SparkRange | null {
  let min = Infinity
  let max = -Infinity
  for (const v of values) {
    if (v === null) continue
    if (v < min) min = v
    if (v > max) max = v
  }
  return min === Infinity ? null : { min, max }
}

/** Axis bounds for one sparkline given the group's settings and the group's combined range. */
export function sparkBounds(group: SparklineGroup, own: SparkRange | null, groupRange: SparkRange | null): SparkRange | null {
  if (!own) return null
  const pick = (setting: SparklineGroup['minAxis'], ownV: number, grpV: number) => (typeof setting === 'number' ? setting : setting === 'group' ? grpV : ownV)
  let min = pick(group.minAxis, own.min, groupRange?.min ?? own.min)
  let max = pick(group.maxAxis, own.max, groupRange?.max ?? own.max)
  if (group.type === 'column') {
    // Like Excel the automatic axis hugs the data, but keep the smallest column visible.
    const span = max - min || Math.abs(max) || 1
    if (typeof group.minAxis !== 'number' && group.minAxis !== 'group' && min > 0) min = Math.max(0, min - span * 0.15)
    if (typeof group.maxAxis !== 'number' && group.maxAxis !== 'group' && max < 0) max = Math.min(0, max + span * 0.15)
  }
  if (min > max) [min, max] = [max, min]
  return { min, max }
}

export type SparkMark = 'high' | 'low' | 'first' | 'last' | 'negative' | 'marker'

export interface SparkPoint {
  index: number
  value: number
  x: number
  y: number
  /** Column/win-loss bar extent (top y and height). */
  barY: number
  barH: number
  color: string
}

export interface SparkGeometry {
  points: SparkPoint[]
  /** Line segments (each a polyline) for line sparklines. */
  lines: { x: number; y: number }[][]
  barW: number
  axisY: number | null
  /** Points that get a marker dot (line) — with their colour. */
  marks: SparkPoint[]
}

/**
 * Lay out a sparkline inside a w×h box (origin top-left, y down). `pad` keeps marks off the edges.
 */
export function sparkGeometry(group: SparklineGroup, values: (number | null)[], bounds: SparkRange | null, w: number, h: number, pad = 2): SparkGeometry {
  const color = group.color ?? '#376092'
  const negColor = group.negativeColor ?? '#D00000'
  const n = values.length
  const out: SparkGeometry = { points: [], lines: [], barW: 0, axisY: null, marks: [] }
  if (!n || !bounds || w <= pad * 2 || h <= pad * 2) return out
  const empty = group.displayEmptyCellsAs ?? 'gap'
  const vals = values.map((v) => (v === null && empty === 'zero' ? 0 : v))
  const innerW = w - pad * 2
  const innerH = h - pad * 2
  const slot = innerW / n
  const rtl = !!group.rightToLeft
  const xAt = (i: number) => {
    const k = rtl ? n - 1 - i : i
    return group.type === 'line' ? pad + (n === 1 ? innerW / 2 : (k / (n - 1)) * innerW) : pad + (k + 0.5) * slot
  }
  const span = bounds.max - bounds.min
  const yAt = (v: number) => (span === 0 ? pad + innerH / 2 : pad + innerH - ((v - bounds.min) / span) * innerH)
  let hiI = -1
  let loI = -1
  let firstI = -1
  let lastI = -1
  vals.forEach((v, i) => {
    if (v === null) return
    if (firstI < 0) firstI = i
    lastI = i
    if (hiI < 0 || v > vals[hiI]!) hiI = i
    if (loI < 0 || v < vals[loI]!) loI = i
  })
  const markColor = (i: number, v: number): string | null => {
    if (group.highPoint && i === hiI) return group.highColor ?? negColor
    if (group.lowPoint && i === loI) return group.lowColor ?? negColor
    if (group.firstPoint && i === firstI) return group.firstColor ?? negColor
    if (group.lastPoint && i === lastI) return group.lastColor ?? negColor
    if (group.negativePoints && v < 0) return negColor
    return null
  }
  if (group.type === 'winLoss') {
    out.barW = Math.max(1, slot * 0.8)
    const mid = pad + innerH / 2
    out.axisY = mid
    vals.forEach((v, i) => {
      if (v === null || v === 0) return
      const up = v > 0
      const special = markColor(i, v)
      out.points.push({ index: i, value: v, x: xAt(i), y: up ? pad : mid, barY: up ? pad : mid, barH: innerH / 2, color: special ?? color })
    })
    return out
  }
  const zeroY = bounds.min <= 0 && bounds.max >= 0 ? yAt(0) : bounds.min > 0 ? pad + innerH : pad
  if (group.showAxis && bounds.min < 0 && bounds.max > 0) out.axisY = yAt(0)
  if (group.type === 'column') {
    out.barW = Math.max(1, slot * 0.8)
    vals.forEach((v, i) => {
      if (v === null) return
      const y = yAt(v)
      const top = Math.min(y, zeroY)
      const hgt = Math.max(1, Math.abs(zeroY - y))
      const special = markColor(i, v)
      out.points.push({ index: i, value: v, x: xAt(i), y, barY: top, barH: hgt, color: special ?? color })
    })
    return out
  }
  // line
  let seg: { x: number; y: number }[] = []
  vals.forEach((v, i) => {
    if (v === null) {
      if (empty === 'span') return
      if (seg.length) out.lines.push(seg)
      seg = []
      return
    }
    const p = { x: xAt(i), y: yAt(v) }
    seg.push(p)
    const pt: SparkPoint = { index: i, value: v, x: p.x, y: p.y, barY: 0, barH: 0, color }
    out.points.push(pt)
    const special = markColor(i, v)
    if (special) out.marks.push({ ...pt, color: special })
    else if (group.markers) out.marks.push({ ...pt, color: group.markerColor ?? color })
  })
  if (seg.length) out.lines.push(seg)
  return out
}

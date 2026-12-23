/**
 * Draws in-cell sparklines (Insert › Sparklines) on the grid canvas. Geometry comes from
 * core/charts/sparkline.ts; this file only strokes/fills it.
 */
import { cellKey } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { SparklineGroup } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { resolveColor, type ThemeColors } from '@core/model/theme'
import { groupSparkValues, sparkBounds, sparkGeometry, valueRange, type SparkRange } from '@core/charts/sparkline'

interface Entry {
  group: SparklineGroup
  index: number
}

const indexCache = new WeakMap<SparklineGroup[], Map<number, Entry>>()

const shownGroups = new WeakMap<ThemeColors, WeakMap<SparklineGroup, SparklineGroup>>()
/** The group with real colours. */
function shownGroup(g: SparklineGroup, theme: ThemeColors): SparklineGroup {
  let cache = shownGroups.get(theme)
  if (!cache) shownGroups.set(theme, (cache = new WeakMap()))
  let out = cache.get(g)
  if (!out) {
    out = { ...g }
    for (const k of ['color', 'negativeColor', 'markerColor', 'highColor', 'lowColor', 'firstColor', 'lastColor'] as const) if (g[k]) out[k] = resolveColor(g[k], theme)
    cache.set(g, out)
  }
  return out
}

/** Precomputed sparkline data (the DocumentHost computes it per tile against the whole sheet). */
export interface SparkSource {
  values(sheetId: string, row: number, col: number): (number | null)[] | null
  groupRange(sheetId: string, row: number, col: number): SparkRange | null
}
let sourceFor: ((wb: Workbook) => SparkSource | null) | null = null
/** Install the resolver for precomputed sparkline data (host/client.ts). */
export function setSparkSourceResolver(fn: ((wb: Workbook) => SparkSource | null) | null): void {
  sourceFor = fn
}

/** cellKey -> sparkline, cached per (immutable) sparklines array. */
export function sparklineIndex(sheet: Sheet): Map<number, Entry> | null {
  const groups = sheet.props.sparklines
  if (!groups || !groups.length) return null
  let m = indexCache.get(groups)
  if (!m) {
    m = new Map()
    for (const group of groups) group.sparklines.forEach((s, index) => m!.set(cellKey(s.location.row, s.location.col), { group, index }))
    indexCache.set(groups, m)
  }
  return m
}

/**
 * Draw the sparklines of the visible cells of one pane. `rows`/`cols` are the visible indices and
 * `ys`/`xs` their screen positions (as computed by drawPane).
 */
export function drawSparklines(
  ctx: CanvasRenderingContext2D,
  wb: Workbook,
  sheet: Sheet,
  rows: number[],
  cols: number[],
  ys: Map<number, number>,
  xs: Map<number, number>,
  rowSize: (r: number) => number,
  colSize: (c: number) => number,
  zoom: number,
  /** Theme text colour (axis line), so it stays visible in dark mode. */
  axisColor = '#000000'
): void {
  const index = sparklineIndex(sheet)
  if (!index) return
  const ext = sourceFor?.(wb) ?? null
  const groupRanges = new Map<SparklineGroup, SparkRange | null>()
  const groupRange = (g: SparklineGroup) => {
    if (g.minAxis !== 'group' && g.maxAxis !== 'group') return null
    if (!groupRanges.has(g)) {
      let all: SparkRange | null = null
      for (let k = 0; k < g.sparklines.length; k++) {
        const r = valueRange(groupSparkValues(wb, sheet.id, g, k))
        if (r) all = all ? { min: Math.min(all.min, r.min), max: Math.max(all.max, r.max) } : r
      }
      groupRanges.set(g, all)
    }
    return groupRanges.get(g)!
  }
  // Only walk the visible block when it is smaller than the number of sparklines.
  const visible: [number, number, Entry][] = []
  if (rows.length * cols.length <= index.size * 2) {
    for (const r of rows) for (const c of cols) {
      const e = index.get(cellKey(r, c))
      if (e) visible.push([r, c, e])
    }
  } else {
    const rset = new Set(rows)
    const cset = new Set(cols)
    for (const e of index.values()) {
      const l = e.group.sparklines[e.index].location
      if (rset.has(l.row) && cset.has(l.col)) visible.push([l.row, l.col, e])
    }
  }
  for (const [r, c, { group: own, index: i }] of visible) {
    const group = shownGroup(own, wb.theme.colors)
    const x = xs.get(c)!
    const y = ys.get(r)!
    const w = colSize(c) - 1
    const h = rowSize(r) - 1
    if (w < 4 || h < 4) continue
    const values = ext ? ext.values(sheet.id, r, c) ?? [] : groupSparkValues(wb, sheet.id, group, i)
    const bounds = sparkBounds(group, valueRange(values), ext ? ext.groupRange(sheet.id, r, c) : groupRange(own))
    const pad = Math.max(2, Math.round(2 * zoom))
    const geo = sparkGeometry(group, values, bounds, w, h, pad)
    ctx.save()
    ctx.beginPath()
    ctx.rect(x, y, w, h)
    ctx.clip()
    ctx.translate(x, y)
    if (geo.axisY !== null && group.showAxis) {
      ctx.fillStyle = axisColor
      ctx.fillRect(pad, Math.round(geo.axisY), w - pad * 2, 1)
    }
    if (group.type === 'line') {
      ctx.strokeStyle = group.color ?? '#376092'
      ctx.lineWidth = Math.max(1, ((group.lineWeight ?? 0.75) * 96) / 72 * zoom)
      ctx.lineJoin = 'round'
      ctx.lineCap = 'round'
      for (const seg of geo.lines) {
        ctx.beginPath()
        seg.forEach((p, k) => (k ? ctx.lineTo(p.x, p.y) : ctx.moveTo(p.x, p.y)))
        if (seg.length === 1) ctx.lineTo(seg[0].x + 0.5, seg[0].y)
        ctx.stroke()
      }
      const mr = Math.max(1.5, 2 * zoom)
      for (const m of geo.marks) {
        ctx.fillStyle = m.color
        ctx.beginPath()
        ctx.arc(m.x, m.y, mr, 0, Math.PI * 2)
        ctx.fill()
      }
    } else {
      for (const pt of geo.points) {
        ctx.fillStyle = pt.color
        ctx.fillRect(Math.round(pt.x - geo.barW / 2), Math.round(pt.barY), Math.max(1, Math.round(geo.barW)), Math.max(1, Math.round(pt.barH)))
      }
    }
    ctx.restore()
  }
}

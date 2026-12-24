/** Tracer arrows and error triangles on the grid's overlay canvas, and hit tests for the arrows. */
import type { CellAddress, RangeAddress } from '@core/model/address'
import type { CellCheck, TraceArrow } from '@core/commands'
import { cellInPane, cellRect, panes, paneRangeRect, rangeRect, type Rect, type Viewport } from '../grid/layout'

export interface AuditColors { blue: string; red: string; other: string; mark: string }
export const LIGHT_COLORS: AuditColors = { blue: '#2563eb', red: '#dc2626', other: '#1f2937', mark: '#107c41' }
export const DARK_COLORS: AuditColors = { blue: '#6ea8ff', red: '#ff7b72', other: '#e5e7eb', mark: '#4cc38a' }

interface Point { x: number; y: number }
/** One arrow as drawn: arrows to or from other sheets are bundled per cell, with a sheet icon at the far end. */
export interface DrawnArrow {
  from: Point
  to: Point
  color: 'blue' | 'red' | 'other'
  /** The precedent range when it is more than a cell. */
  box?: Rect
  icon?: Rect
  /** What the ends stand for: several places only for other sheets. */
  fromAt: { sheetId: string; range: RangeAddress }[]
  toAt: { sheetId: string; range: RangeAddress }[]
  clip: Rect
}

const at = (r: Rect): Point => ({ x: r.x + Math.min(r.w / 3, 24), y: r.y + r.h / 2 })
const cell = (c: CellAddress): RangeAddress => ({ start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } })
const ICON = 14

function placed(vp: Viewport, r: RangeAddress): Rect {
  const g = vp.geom
  if (g.pages) return rangeRect(vp, r)
  const pane = { frozenRows: r.start.row < g.frozenRows, frozenCols: r.start.col < g.frozenCols } as Parameters<typeof paneRangeRect>[2]
  return paneRangeRect(vp, r, pane)
}

/** The cell area without the frozen panes, unless one of the cells is in them. */
function clipFor(vp: Viewport, cells: CellAddress[]): Rect {
  const g = vp.geom
  if (g.pages) return { x: g.headerW, y: g.headerH, w: vp.width - g.headerW, h: vp.height - g.headerH }
  const all = panes(vp)
  const main = all[all.length - 1]
  if (!main) return { x: g.headerW, y: g.headerH, w: 0, h: 0 }
  const x = cells.some((c) => c.col < g.frozenCols) ? g.headerW : main.clip.x
  const y = cells.some((c) => c.row < g.frozenRows) ? g.headerH : main.clip.y
  return { x, y, w: vp.width - x, h: vp.height - y }
}

export function layoutArrows(vp: Viewport, sheetId: string, arrows: TraceArrow[]): DrawnArrow[] {
  const out: DrawnArrow[] = []
  const bundles = new Map<string, DrawnArrow>()
  for (const a of arrows) {
    const inFrom = a.from.sheetId === sheetId, inTo = a.to.sheetId === sheetId
    if (!inFrom && !inTo) continue
    const here = { sheetId: a.to.sheetId, range: cell(a.to) }
    if (inFrom && inTo) {
      const box = placed(vp, a.from.range)
      const single = a.from.range.start.row === a.from.range.end.row && a.from.range.start.col === a.from.range.end.col
      const from = at(placed(vp, cell(a.from.range.start))), to = at(placed(vp, cell(a.to)))
      if (Math.abs(from.x - to.x) + Math.abs(from.y - to.y) < 1 && single) continue
      out.push({ from, to, color: a.error ? 'red' : 'blue', ...(single ? {} : { box }), fromAt: [a.from], toAt: [here], clip: clipFor(vp, [a.from.range.start, a.to]) })
      continue
    }
    const near = inTo ? a.to : a.from.range.start
    const key = `${inTo ? 'to' : 'from'}:${near.row}:${near.col}`
    const had = bundles.get(key)
    if (had) { (inTo ? had.fromAt : had.toAt).push(inTo ? a.from : here); continue }
    const p = at(placed(vp, cell(near)))
    // The icon stands up and to the left; near the edge of the sheet it goes to the other side.
    const left = p.x - 46 > vp.geom.headerW, up = p.y - 34 > vp.geom.headerH
    const icon = { x: p.x + (left ? -46 : 34), y: p.y + (up ? -34 : 22), w: ICON, h: ICON }
    const far = { x: icon.x + ICON / 2, y: icon.y + (up ? ICON : 0) }
    const d: DrawnArrow = { from: inTo ? far : p, to: inTo ? p : far, color: a.error ? 'red' : 'other', icon, fromAt: [a.from], toAt: [here], clip: clipFor(vp, [near]) }
    bundles.set(key, d)
    out.push(d)
  }
  return out
}

/** The arrow under a point, the last drawn first. */
export function arrowAt(list: DrawnArrow[], x: number, y: number, slop = 4): DrawnArrow | null {
  for (let i = list.length - 1; i >= 0; i--) {
    const d = list[i], c = d.clip
    if (x < c.x || y < c.y || x > c.x + c.w || y > c.y + c.h) continue
    if (d.icon && x >= d.icon.x - 2 && x <= d.icon.x + d.icon.w + 2 && y >= d.icon.y - 2 && y <= d.icon.y + d.icon.h + 2) return d
    const dx = d.to.x - d.from.x, dy = d.to.y - d.from.y
    const len = dx * dx + dy * dy
    const t = len ? Math.max(0, Math.min(1, ((x - d.from.x) * dx + (y - d.from.y) * dy) / len)) : 0
    if (Math.hypot(x - d.from.x - t * dx, y - d.from.y - t * dy) <= slop) return d
  }
  return null
}

/** The end to jump to: the one on another sheet, else the one farther from the click. */
export function otherEnd(d: DrawnArrow, x: number, y: number, sheetId: string): { sheetId: string; range: RangeAddress }[] {
  if (d.fromAt[0].sheetId !== sheetId) return d.fromAt
  if (d.toAt[0].sheetId !== sheetId) return d.toAt
  return Math.hypot(x - d.from.x, y - d.from.y) > Math.hypot(x - d.to.x, y - d.to.y) ? d.fromAt : d.toAt
}

function drawArrow(ctx: CanvasRenderingContext2D, d: DrawnArrow, colors: AuditColors): void {
  const color = colors[d.color]
  ctx.save()
  ctx.beginPath()
  ctx.rect(d.clip.x, d.clip.y, d.clip.w, d.clip.h)
  ctx.clip()
  ctx.strokeStyle = color
  ctx.fillStyle = color
  ctx.lineWidth = 1.5
  if (d.box) ctx.strokeRect(d.box.x - 0.5, d.box.y - 0.5, d.box.w, d.box.h)
  const { from, to } = d
  const angle = Math.atan2(to.y - from.y, to.x - from.x)
  const head = 9
  if (d.icon) ctx.setLineDash([4, 3])
  ctx.beginPath()
  ctx.moveTo(from.x, from.y)
  ctx.lineTo(to.x - Math.cos(angle) * head * 0.8, to.y - Math.sin(angle) * head * 0.8)
  ctx.stroke()
  ctx.setLineDash([])
  ctx.beginPath()
  ctx.moveTo(to.x, to.y)
  for (const s of [-1, 1]) ctx.lineTo(to.x - Math.cos(angle + s * 0.42) * head, to.y - Math.sin(angle + s * 0.42) * head)
  ctx.closePath()
  ctx.fill()
  ctx.beginPath()
  ctx.arc(from.x, from.y, 3, 0, Math.PI * 2)
  ctx.fill()
  if (d.icon) {
    const { x, y, w, h } = d.icon
    ctx.lineWidth = 1
    ctx.clearRect(x, y, w, h)
    ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1)
    ctx.fillRect(x, y, w, 4)
    ctx.beginPath()
    for (const f of [1 / 3, 2 / 3]) {
      ctx.moveTo(Math.round(x + w * f) + 0.5, y + 4); ctx.lineTo(Math.round(x + w * f) + 0.5, y + h)
      ctx.moveTo(x, Math.round(y + 4 + (h - 4) * f) + 0.5); ctx.lineTo(x + w, Math.round(y + 4 + (h - 4) * f) + 0.5)
    }
    ctx.stroke()
  }
  ctx.restore()
}

export function drawAudit(ctx: CanvasRenderingContext2D, vp: Viewport, marks: CellCheck[], arrows: DrawnArrow[], colors: AuditColors): void {
  if (marks.length) {
    const size = Math.max(4, Math.min(9, 6 * vp.geom.zoom))
    ctx.fillStyle = colors.mark
    for (const pane of panes(vp)) {
      ctx.save()
      ctx.beginPath()
      ctx.rect(pane.clip.x, pane.clip.y, pane.clip.w, pane.clip.h)
      ctx.clip()
      for (const m of marks) {
        if (!cellInPane(vp, pane, m.row, m.col)) continue
        const r = cellRect(vp, m.row, m.col)
        if (r.w < 3 || r.h < 3 || r.x > vp.width || r.y > vp.height || r.x + r.w < 0 || r.y + r.h < 0) continue
        ctx.beginPath()
        ctx.moveTo(r.x, r.y)
        ctx.lineTo(r.x + size, r.y)
        ctx.lineTo(r.x, r.y + size)
        ctx.closePath()
        ctx.fill()
      }
      ctx.restore()
    }
  }
  for (const d of arrows) drawArrow(ctx, d, colors)
}

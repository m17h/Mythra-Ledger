/**
 * Anchor math for drawing objects (charts, pictures): cell anchors <-> pixel rectangles.
 * An anchor is a top-left and bottom-right cell plus pixel offsets (at zoom 1) inside those cells,
 * like Excel's twoCellAnchor, so objects move and resize with the cells under them.
 * Pure TS (no DOM) — unit tested.
 */
import type { ChartDef } from '../model/types'

export type Anchor = ChartDef['anchor']
export type AnchorPoint = Anchor['from']

/** Pixel geometry along one axis at some zoom (renderer's Axis satisfies this). */
export interface AxisLike {
  offset(i: number): number
  size(i: number): number
  indexAt(px: number): number
  readonly count: number
}

export interface PxRect {
  x: number
  y: number
  w: number
  h: number
}

function pointPx(a: AnchorPoint, cols: AxisLike, rows: AxisLike, zoom: number): { x: number; y: number } {
  const dx = Math.max(0, (a.dx ?? 0) * zoom)
  const dy = Math.max(0, (a.dy ?? 0) * zoom)
  return {
    x: cols.offset(a.col) + Math.min(dx, cols.size(a.col)),
    y: rows.offset(a.row) + Math.min(dy, rows.size(a.row))
  }
}

/** Sheet-space rectangle (px at `zoom`, origin = top-left of A1, no headers) of an anchor. */
export function anchorRect(anchor: Anchor, cols: AxisLike, rows: AxisLike, zoom: number): PxRect {
  if (anchor.at && anchor.ext) return { x: anchor.at.x * zoom, y: anchor.at.y * zoom, w: anchor.ext.w * zoom, h: anchor.ext.h * zoom }
  if (anchor.ext) { const p = pointPx(anchor.from, cols, rows, zoom); return { ...p, w: anchor.ext.w * zoom, h: anchor.ext.h * zoom } }
  const a = pointPx(anchor.from, cols, rows, zoom)
  const b = pointPx(anchor.to, cols, rows, zoom)
  return { x: a.x, y: a.y, w: Math.max(0, b.x - a.x), h: Math.max(0, b.y - a.y) }
}

function pxToPoint(x: number, y: number, cols: AxisLike, rows: AxisLike, zoom: number): AnchorPoint {
  const cx = Math.max(0, x)
  const cy = Math.max(0, y)
  const col = cols.indexAt(cx)
  const row = rows.indexAt(cy)
  const round = (v: number) => Math.round(v * 100) / 100
  return {
    col,
    row,
    dx: round(Math.max(0, cx - cols.offset(col)) / zoom),
    dy: round(Math.max(0, cy - rows.offset(row)) / zoom)
  }
}

/** Anchor for a sheet-space rectangle (px at `zoom`): it moves and sizes with the cells. */
export function rectToAnchor(r: PxRect, cols: AxisLike, rows: AxisLike, zoom: number): Anchor {
  return { from: pxToPoint(r.x, r.y, cols, rows, zoom), to: pxToPoint(r.x + r.w, r.y + r.h, cols, rows, zoom) }
}

/** Anchor of a `w`×`h` (zoom-1 px) object whose top-left corner is the top-left of cell (row, col). */
export function anchorAt(row: number, col: number, w: number, h: number, cols: AxisLike, rows: AxisLike, zoom: number): Anchor {
  const x = cols.offset(col)
  const y = rows.offset(row)
  return rectToAnchor({ x, y, w: w * zoom, h: h * zoom }, cols, rows, zoom)
}

export type HandleId = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'

/** Apply a resize-handle drag of (dx, dy) to a rect. `keepAspect` locks the ratio on corner handles. */
export function resizeRect(r: PxRect, handle: HandleId, dx: number, dy: number, keepAspect = false, min = 8): PxRect {
  let { x, y, w, h } = r
  const left = handle.includes('w')
  const right = handle.includes('e')
  const top = handle.startsWith('n')
  const bottom = handle.startsWith('s')
  if (left) { x += dx; w -= dx }
  if (right) w += dx
  if (top) { y += dy; h -= dy }
  if (bottom) h += dy
  if (keepAspect && (left || right) && (top || bottom) && r.w > 0 && r.h > 0) {
    // Follow whichever delta changes the size more, so pure vertical drags also scale.
    const ratio = r.w / r.h
    const sx = w / r.w
    const sy = h / r.h
    const k = Math.max(min / r.w, min / r.h, Math.abs(sx - 1) >= Math.abs(sy - 1) ? sx : sy)
    const nw = r.w * k
    const nh = nw / ratio
    if (left) x = r.x + r.w - nw
    if (top) y = r.y + r.h - nh
    w = nw
    h = nh
  }
  if (w < min) {
    if (left) x -= min - w
    w = min
  }
  if (h < min) {
    if (top) y -= min - h
    h = min
  }
  return { x: Math.max(0, x), y: Math.max(0, y), w, h }
}

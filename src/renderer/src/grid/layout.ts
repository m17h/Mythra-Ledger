/**
 * Viewport math: frozen panes, scrolling, cell rectangles and hit-testing.
 * Pure TS (no DOM) — unit tested.
 */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import { Axis } from '@core/model/axis'

export interface Rect {
  x: number
  y: number
  w: number
  h: number
}

export interface SheetGeometry {
  rows: Axis
  cols: Axis
  zoom: number
  /** Header sizes in screen px (0 when headers hidden). */
  headerW: number
  headerH: number
  frozenRows: number
  frozenCols: number
}

const zoomed = (px: number, zoom: number) => Math.max(0, Math.round(px * zoom))

/** Width of the row-header column; grows with the number of digits shown. */
export function rowHeaderWidth(maxRowShown: number, zoom: number): number {
  const digits = String(maxRowShown + 1).length
  return Math.round(Math.max(36, 10 + digits * 8) * zoom)
}

const cache = new WeakMap<Sheet, { key: string; geom: { rows: Axis; cols: Axis } }>()

/** Build (cached) axes for a sheet at a zoom level. `layoutVersion` must change when sizes/hidden change. */
export function buildAxes(sheet: Sheet, zoom: number, layoutVersion: number): { rows: Axis; cols: Axis } {
  const key = `${zoom}|${layoutVersion}|${sheet.props.defaultRowHeight}|${sheet.props.defaultColWidth}|${sheet.props.hiddenFrom ?? ''}`
  const hit = cache.get(sheet)
  if (hit && hit.key === key) return hit.geom
  const rowOv: [number, number][] = []
  for (const [r, h] of sheet.rowHeights) rowOv.push([r, zoomed(h, zoom)])
  for (const r of sheet.hiddenRows) rowOv.push([r, 0])
  const colOv: [number, number][] = []
  for (const [c, w] of sheet.colWidths) colOv.push([c, zoomed(w, zoom)])
  for (const c of sheet.hiddenCols) colOv.push([c, 0])
  const geom = {
    rows: new Axis(MAX_ROWS, zoomed(sheet.props.defaultRowHeight, zoom), rowOv, sheet.props.hiddenFrom),
    cols: new Axis(MAX_COLS, zoomed(sheet.props.defaultColWidth, zoom), colOv)
  }
  cache.set(sheet, { key, geom })
  return geom
}

export interface Viewport {
  geom: SheetGeometry
  /** Canvas size in CSS px. */
  width: number
  height: number
  /** Scroll offset (px) within the unfrozen area. */
  scrollX: number
  scrollY: number
}

export function frozenSize(g: SheetGeometry): { w: number; h: number } {
  return { w: g.cols.offset(g.frozenCols), h: g.rows.offset(g.frozenRows) }
}

/** Screen x of the left edge of column c. */
export function colX(vp: Viewport, c: number): number {
  const g = vp.geom
  if (c < g.frozenCols) return g.headerW + g.cols.offset(c)
  return g.headerW + frozenSize(g).w + g.cols.offset(c) - g.cols.offset(g.frozenCols) - vp.scrollX
}

export function rowY(vp: Viewport, r: number): number {
  const g = vp.geom
  if (r < g.frozenRows) return g.headerH + g.rows.offset(r)
  return g.headerH + frozenSize(g).h + g.rows.offset(r) - g.rows.offset(g.frozenRows) - vp.scrollY
}

export function cellRect(vp: Viewport, row: number, col: number): Rect {
  return { x: colX(vp, col), y: rowY(vp, row), w: vp.geom.cols.size(col), h: vp.geom.rows.size(row) }
}

/** Endpoint geometry. For ranges crossing a frozen boundary, paint with paneRangeRect instead. */
export function rangeRect(vp: Viewport, r: RangeAddress): Rect {
  const x1 = colX(vp, r.start.col)
  const y1 = rowY(vp, r.start.row)
  const x2 = colX(vp, r.end.col) + vp.geom.cols.size(r.end.col)
  const y2 = rowY(vp, r.end.row) + vp.geom.rows.size(r.end.row)
  return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 }
}

export type HitZone = 'corner' | 'colHeader' | 'rowHeader' | 'cell'

export interface Hit {
  zone: HitZone
  row: number
  col: number
  /** For headers: distance to the nearest boundary resize handle, which index to resize (or -1). */
  resizeCol: number
  resizeRow: number
}

function colAtX(vp: Viewport, x: number): number {
  const g = vp.geom
  const fw = frozenSize(g).w
  const lx = x - g.headerW
  if (lx < fw) return g.cols.indexAt(lx)
  return g.cols.indexAt(lx - fw + g.cols.offset(g.frozenCols) + vp.scrollX)
}

function rowAtY(vp: Viewport, y: number): number {
  const g = vp.geom
  const fh = frozenSize(g).h
  const ly = y - g.headerH
  if (ly < fh) return g.rows.indexAt(ly)
  return g.rows.indexAt(ly - fh + g.rows.offset(g.frozenRows) + vp.scrollY)
}

const RESIZE_SLOP = 4

/** Hit-test a point in canvas CSS px. */
export function hitTest(vp: Viewport, x: number, y: number): Hit {
  const g = vp.geom
  const col = colAtX(vp, Math.max(x, g.headerW))
  const row = rowAtY(vp, Math.max(y, g.headerH))
  let resizeCol = -1
  let resizeRow = -1
  let zone: HitZone = 'cell'
  if (x < g.headerW && y < g.headerH) zone = 'corner'
  else if (y < g.headerH) {
    zone = 'colHeader'
    // nearest boundary: right edge of col, or left edge (=> previous visible col)
    const left = colX(vp, col)
    const right = left + g.cols.size(col)
    if (Math.abs(x - right) <= RESIZE_SLOP) resizeCol = col
    else if (Math.abs(x - left) <= RESIZE_SLOP && col > 0) {
      // the boundary belongs to the previous column; if hidden cols in between, resize the hidden one (Excel unhides by dragging)
      resizeCol = col - 1
    }
  } else if (x < g.headerW) {
    zone = 'rowHeader'
    const top = rowY(vp, row)
    const bottom = top + g.rows.size(row)
    if (Math.abs(y - bottom) <= RESIZE_SLOP) resizeRow = row
    else if (Math.abs(y - top) <= RESIZE_SLOP && row > 0) resizeRow = row - 1
  }
  return { zone, row, col, resizeCol, resizeRow }
}

/** Visible index spans for the scrollable pane (excluding frozen). */
export function visibleSpan(vp: Viewport): { rows: { first: number; last: number }; cols: { first: number; last: number } } {
  const g = vp.geom
  const f = frozenSize(g)
  const y0 = g.rows.offset(g.frozenRows) + vp.scrollY
  const x0 = g.cols.offset(g.frozenCols) + vp.scrollX
  const rows = g.rows.range(y0, y0 + Math.max(1, vp.height - g.headerH - f.h))
  const cols = g.cols.range(x0, x0 + Math.max(1, vp.width - g.headerW - f.w))
  return { rows, cols }
}

/**
 * Scroll offsets needed to bring a cell fully into view (frozen cells never scroll).
 * Returns the (possibly unchanged) scroll position.
 */
export function scrollToReveal(vp: Viewport, row: number, col: number): { scrollX: number; scrollY: number } {
  const g = vp.geom
  const f = frozenSize(g)
  let { scrollX, scrollY } = vp
  const paneW = vp.width - g.headerW - f.w
  const paneH = vp.height - g.headerH - f.h
  if (col >= g.frozenCols && paneW > 0) {
    const x = g.cols.offset(col) - g.cols.offset(g.frozenCols)
    const w = g.cols.size(col)
    if (x < scrollX) scrollX = x
    else if (x + w > scrollX + paneW) scrollX = Math.min(x, x + w - paneW)
  }
  if (row >= g.frozenRows && paneH > 0) {
    const y = g.rows.offset(row) - g.rows.offset(g.frozenRows)
    const h = g.rows.size(row)
    if (y < scrollY) scrollY = y
    else if (y + h > scrollY + paneH) scrollY = Math.min(y, y + h - paneH)
  }
  return { scrollX: Math.max(0, scrollX), scrollY: Math.max(0, scrollY) }
}

/** Max scroll extents (scroll range grows to the used range + one screen, like Excel). */
export function scrollExtent(vp: Viewport, used: CellAddress | null): { maxX: number; maxY: number } {
  const g = vp.geom
  const f = frozenSize(g)
  const paneW = Math.max(1, vp.width - g.headerW - f.w)
  const paneH = Math.max(1, vp.height - g.headerH - f.h)
  const usedX = used ? g.cols.offset(used.col + 1) - g.cols.offset(g.frozenCols) : 0
  const usedY = used ? g.rows.offset(used.row + 1) - g.rows.offset(g.frozenRows) : 0
  const totalX = g.cols.total - g.cols.offset(g.frozenCols) - paneW
  const totalY = g.rows.total - g.rows.offset(g.frozenRows) - paneH
  return {
    maxX: Math.max(0, Math.min(totalX, Math.max(usedX, vp.scrollX) + paneW)),
    maxY: Math.max(0, Math.min(totalY, Math.max(usedY, vp.scrollY) + paneH))
  }
}

export interface Pane {
  rows: { first: number; last: number }
  cols: { first: number; last: number }
  clip: Rect
  frozenRows: boolean
  frozenCols: boolean
}

/** Project both ends into ONE pane's coordinate system; widths never subtract a scroll offset. */
export function paneRangeRect(vp: Viewport, range: RangeAddress, pane: Pane): Rect {
  const g = vp.geom
  return {
    x: g.headerW + g.cols.offset(range.start.col) - (pane.frozenCols ? 0 : vp.scrollX),
    y: g.headerH + g.rows.offset(range.start.row) - (pane.frozenRows ? 0 : vp.scrollY),
    w: g.cols.offset(range.end.col + 1) - g.cols.offset(range.start.col),
    h: g.rows.offset(range.end.row + 1) - g.rows.offset(range.start.row)
  }
}
export function cellInPane(vp: Viewport, pane: Pane, row: number, col: number): boolean {
  return (row < vp.geom.frozenRows) === pane.frozenRows && (col < vp.geom.frozenCols) === pane.frozenCols
}
export function visibleRangeBounds(vp: Viewport, range: RangeAddress): Rect | null {
  let result: Rect | null = null
  for (const pane of panes(vp)) {
    if (!clipRangeToPane(range, pane, vp.geom)) continue
    const r = paneRangeRect(vp, range, pane), c = pane.clip
    const x = Math.max(r.x, c.x), y = Math.max(r.y, c.y)
    const right = Math.min(r.x + r.w, c.x + c.w), bottom = Math.min(r.y + r.h, c.y + c.h)
    if (right <= x || bottom <= y) continue
    if (!result) result = { x, y, w: right - x, h: bottom - y }
    else {
      const rr = Math.max(result.x + result.w, right), bb = Math.max(result.y + result.h, bottom)
      result.x = Math.min(result.x, x); result.y = Math.min(result.y, y)
      result.w = rr - result.x; result.h = bb - result.y
    }
  }
  return result
}
export function onRangeBorder(vp: Viewport, range: RangeAddress, x: number, y: number, slop = 3): boolean {
  return panes(vp).some(pane => {
    const c = pane.clip
    if (x < c.x || y < c.y || x > c.x + c.w || y > c.y + c.h) return false
    const r = paneRangeRect(vp, range, pane)
    if (x < r.x - slop || y < r.y - slop || x > r.x + r.w + slop || y > r.y + r.h + slop) return false
    return Math.abs(x - r.x) <= slop || Math.abs(x - (r.x + r.w - 1)) <= slop ||
      Math.abs(y - r.y) <= slop || Math.abs(y - (r.y + r.h - 1)) <= slop
  })
}

/** The (up to four) panes that make up the cell area. Empty spans are omitted. */
export function panes(vp: Viewport): Pane[] {
  const g = vp.geom
  const f = frozenSize(g)
  const span = visibleSpan(vp)
  const out: Pane[] = []
  const x0 = g.headerW
  const y0 = g.headerH
  const mainW = Math.max(0, vp.width - x0 - f.w)
  const mainH = Math.max(0, vp.height - y0 - f.h)
  // Frozen counts can extend far beyond the screen; never enumerate offscreen cells.
  const frozenH = Math.min(f.h, Math.max(0, vp.height - y0))
  const frozenW = Math.min(f.w, Math.max(0, vp.width - x0))
  const frRows = { first: g.rows.nextVisible(0), last: Math.min(g.frozenRows - 1, g.rows.indexAt(Math.max(0, frozenH - 0.01))) }
  const frCols = { first: g.cols.nextVisible(0), last: Math.min(g.frozenCols - 1, g.cols.indexAt(Math.max(0, frozenW - 0.01))) }
  if (g.frozenRows > 0 && g.frozenCols > 0 && f.w > 0 && f.h > 0)
    out.push({ rows: frRows, cols: frCols, clip: { x: x0, y: y0, w: frozenW, h: frozenH }, frozenRows: true, frozenCols: true })
  if (g.frozenRows > 0 && f.h > 0 && mainW > 0)
    out.push({ rows: frRows, cols: span.cols, clip: { x: x0 + f.w, y: y0, w: mainW, h: frozenH }, frozenRows: true, frozenCols: false })
  if (g.frozenCols > 0 && f.w > 0 && mainH > 0)
    out.push({ rows: span.rows, cols: frCols, clip: { x: x0, y: y0 + f.h, w: frozenW, h: mainH }, frozenRows: false, frozenCols: true })
  if (mainW > 0 && mainH > 0)
    out.push({ rows: span.rows, cols: span.cols, clip: { x: x0 + f.w, y: y0 + f.h, w: mainW, h: mainH }, frozenRows: false, frozenCols: false })
  return out
}

/** Portion of `range` inside a pane's index spans (null when disjoint). */
export function clipRangeToPane(range: RangeAddress, pane: Pane, g: SheetGeometry): RangeAddress | null {
  const rLo = pane.frozenRows ? 0 : g.frozenRows
  const rHi = pane.frozenRows ? g.frozenRows - 1 : MAX_ROWS - 1
  const cLo = pane.frozenCols ? 0 : g.frozenCols
  const cHi = pane.frozenCols ? g.frozenCols - 1 : MAX_COLS - 1
  const r = {
    start: { row: Math.max(range.start.row, rLo), col: Math.max(range.start.col, cLo) },
    end: { row: Math.min(range.end.row, rHi), col: Math.min(range.end.col, cHi) }
  }
  return r.start.row <= r.end.row && r.start.col <= r.end.col ? r : null
}

/** Rect of the filter dropdown button inside a header cell rect. */
export function filterButtonRect(cell: Rect, zoom: number): Rect {
  const s = Math.max(10, Math.min(cell.h - 4, Math.round(17 * zoom)))
  return { x: cell.x + cell.w - s - 2, y: cell.y + cell.h - s - 2, w: s, h: s }
}

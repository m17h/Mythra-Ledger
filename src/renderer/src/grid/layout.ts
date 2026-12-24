/**
 * Viewport math: frozen panes, scrolling, cell rectangles and hit-testing.
 * Pure TS (no DOM) — unit tested.
 */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { Axis } from '@core/model/axis'
import type { PageAxis } from '@core/print/pageGrid'
import { rowHeaderWidth, viewAxes } from '@core/commands/view'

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
  /** Page Layout view: the lines stand on pages (nothing is frozen then); `zoom` includes the print scale. */
  pages?: SheetPages
}
/** The part of it scroll positions count in. */
export type SheetLines = Pick<SheetGeometry, 'rows' | 'cols' | 'frozenRows' | 'frozenCols' | 'pages'>
export interface SheetPages {
  rows: PageAxis
  cols: PageAxis
  /** Zoom of the paper: the view's, without the print scale. */
  zoom: number
}

export { rowHeaderWidth }

const cache = new WeakMap<Sheet, { key: string; geom: { rows: Axis; cols: Axis } }>()

/** Build (cached) axes for a sheet at a zoom level. `layoutVersion` must change when sizes/hidden change. */
export function buildAxes(sheet: Sheet, zoom: number, layoutVersion: number): { rows: Axis; cols: Axis } {
  const key = `${zoom}|${layoutVersion}|${sheet.props.defaultRowHeight}|${sheet.props.defaultColWidth}|${sheet.props.hiddenFrom ?? ''}`
  const hit = cache.get(sheet)
  if (hit && hit.key === key) return hit.geom
  const geom = viewAxes(sheet, zoom)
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
  if (g.pages) return g.headerW + g.pages.cols.at(c) - vp.scrollX
  if (c < g.frozenCols) return g.headerW + g.cols.offset(c)
  return g.headerW + frozenSize(g).w + g.cols.offset(c) - g.cols.offset(g.frozenCols) - vp.scrollX
}

export function rowY(vp: Viewport, r: number): number {
  const g = vp.geom
  if (g.pages) return g.headerH + g.pages.rows.at(r) - vp.scrollY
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

/** `outside`: a margin of a page or the space between two; row and col are the nearest ones. */
export type HitZone = 'corner' | 'colHeader' | 'rowHeader' | 'cell' | 'outside'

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
  if (g.pages) return g.pages.cols.lineAt(x - g.headerW + vp.scrollX)
  const fw = frozenSize(g).w
  const lx = x - g.headerW
  if (lx < fw) return g.cols.indexAt(lx)
  return g.cols.indexAt(lx - fw + g.cols.offset(g.frozenCols) + vp.scrollX)
}

function rowAtY(vp: Viewport, y: number): number {
  const g = vp.geom
  if (g.pages) return g.pages.rows.lineAt(y - g.headerH + vp.scrollY)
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
  if (g.pages) {
    const inX = g.pages.cols.inside(x - g.headerW + vp.scrollX, zone === 'colHeader' ? RESIZE_SLOP : 0), inY = g.pages.rows.inside(y - g.headerH + vp.scrollY, zone === 'rowHeader' ? RESIZE_SLOP : 0)
    if ((zone === 'cell' && !(inX && inY)) || (zone === 'colHeader' && !inX) || (zone === 'rowHeader' && !inY)) zone = 'outside'
  }
  return { zone, row, col, resizeCol, resizeRow }
}

/** Visible index spans for the scrollable pane (excluding frozen). */
export function visibleSpan(vp: Viewport): { rows: { first: number; last: number }; cols: { first: number; last: number } } {
  const g = vp.geom
  if (g.pages) {
    const { rows, cols } = g.pages
    return { rows: { first: rows.lineAt(vp.scrollY), last: rows.lineAt(vp.scrollY + Math.max(1, vp.height - g.headerH)) }, cols: { first: cols.lineAt(vp.scrollX), last: cols.lineAt(vp.scrollX + Math.max(1, vp.width - g.headerW)) } }
  }
  const f = frozenSize(g)
  const y0 = g.rows.offset(g.frozenRows) + vp.scrollY
  const x0 = g.cols.offset(g.frozenCols) + vp.scrollX
  const rows = g.rows.range(y0, y0 + Math.max(1, vp.height - g.headerH - f.h))
  const cols = g.cols.range(x0, x0 + Math.max(1, vp.width - g.headerW - f.w))
  return { rows, cols }
}

/**
 * The scroll position that keeps the first line shown where it is after sizes changed: rows above it
 * that grew by themselves, in another pane or window or by Claude, must not push the sheet away.
 */
export function keepFirst(was: Axis, now: Axis, frozen: number, px: number): number {
  if (px <= 0 || was === now) return px
  const at = was.offset(frozen) + px, first = was.indexAt(at), into = Math.max(0, at - was.offset(first))
  return Math.max(0, now.offset(first) + Math.min(into, Math.max(0, now.size(first) - 1)) - now.offset(frozen))
}

/**
 * Scroll offsets needed to bring a cell fully into view (frozen cells never scroll).
 * Returns the (possibly unchanged) scroll position.
 */
export function scrollToReveal(vp: Viewport, row: number, col: number): { scrollX: number; scrollY: number } {
  const g = vp.geom
  if (g.pages) {
    // The first line of a page shows with the margin above it.
    const to = (axis: PageAxis, line: number, now: number, room: number) => {
      const k = axis.pageOf(line), at = axis.at(line), size = axis.lines.size(line), from = axis.starts[k] === line && at + size - axis.page(k) <= room ? axis.page(k) : at
      return Math.max(0, from < now ? from : at + size > now + room ? Math.min(at, at + size - room) : now)
    }
    return { scrollX: to(g.pages.cols, col, vp.scrollX, vp.width - g.headerW), scrollY: to(g.pages.rows, row, vp.scrollY, vp.height - g.headerH) }
  }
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
  if (g.pages) {
    // To the page after the last one used, and on from there.
    const max = (axis: PageAxis, last: number, now: number, room: number) => Math.max(0, Math.min(axis.total - room, Math.max(axis.page(Math.min(axis.count, axis.pageOf(last) + 2)) - room, now + room)))
    return { maxX: max(g.pages.cols, used?.col ?? 0, vp.scrollX, paneW), maxY: max(g.pages.rows, used?.row ?? 0, vp.scrollY, paneH) }
  }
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
  /** Page Layout view: a pane is a page. Its cells, and the viewport in which the sheet stands as on this page. */
  page?: { row: number; col: number; cells: RangeAddress; vp: Viewport }
}

/** Project both ends into ONE pane's coordinate system; widths never subtract a scroll offset. */
export function paneRangeRect(of: Viewport, range: RangeAddress, pane: Pane): Rect {
  const vp = pane.page?.vp ?? of, g = vp.geom
  return {
    x: g.headerW + g.cols.offset(range.start.col) - (pane.frozenCols ? 0 : vp.scrollX),
    y: g.headerH + g.rows.offset(range.start.row) - (pane.frozenRows ? 0 : vp.scrollY),
    w: g.cols.offset(range.end.col + 1) - g.cols.offset(range.start.col),
    h: g.rows.offset(range.end.row + 1) - g.rows.offset(range.start.row)
  }
}
export function cellInPane(vp: Viewport, pane: Pane, row: number, col: number): boolean {
  if (pane.page) { const { start: s, end: e } = pane.page.cells; return row >= s.row && row <= e.row && col >= s.col && col <= e.col }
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

interface PagePart { at: number; size: number; scroll: number; lines: { first: number; last: number }; first: number; last: number }
/** The pages on screen, along each direction: page number, its cells and repeated titles as far as they show, and where the sheet would be scrolled to for them to stand there. */
export function pageParts(vp: Viewport): { geom: SheetGeometry; rows: { k: number; body: PagePart | null; titles: PagePart | null }[]; cols: { k: number; body: PagePart | null; titles: PagePart | null }[] } {
  const g = vp.geom, p = g.pages
  const along = (axis: PageAxis, header: number, scroll: number, end: number) => {
    const out: { k: number; body: PagePart | null; titles: PagePart | null }[] = []
    const part = (first: number, last: number, pos: number): PagePart | null => {
      const from = axis.lines.offset(first), size = axis.lines.offset(last + 1) - from, at = header + pos - scroll, a = Math.max(header, at), b = Math.min(end, at + size)
      return b <= a ? null : { at: a, size: b - a, scroll: from - (at - header), lines: axis.lines.range(from + a - at, from + b - at), first, last }
    }
    for (let k = axis.pageAt(scroll); k < axis.count && header + axis.page(k) - scroll < end; k++) {
      if (axis.page(k) + axis.paper <= scroll) continue
      const t = axis.titleSize(k)
      out.push({ k, body: part(axis.starts[k], axis.last(k), axis.body(k)), titles: t ? part(axis.titles![0], axis.titles![1], axis.body(k) - t) : null })
    }
    return out
  }
  return { geom: { ...g, pages: undefined }, rows: p ? along(p.rows, g.headerH, vp.scrollY, vp.height) : [], cols: p ? along(p.cols, g.headerW, vp.scrollX, vp.width) : [] }
}

function pagePanes(vp: Viewport): Pane[] {
  const { geom, rows, cols } = pageParts(vp), out: Pane[] = []
  for (const { k: row, body: r } of rows) for (const { k: col, body: c } of cols) if (r && c) out.push({
    rows: r.lines, cols: c.lines, clip: { x: c.at, y: r.at, w: c.size, h: r.size }, frozenRows: false, frozenCols: false,
    page: { row, col, cells: { start: { row: r.first, col: c.first }, end: { row: r.last, col: c.last } }, vp: { geom, width: vp.width, height: vp.height, scrollX: c.scroll, scrollY: r.scroll } }
  })
  return out
}

/** The (up to four) panes that make up the cell area, in Page Layout view the pages. Empty spans are omitted. */
export function panes(vp: Viewport): Pane[] {
  const g = vp.geom
  if (g.pages) return pagePanes(vp)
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
  const on = pane.page?.cells
  const rLo = on ? on.start.row : pane.frozenRows ? 0 : g.frozenRows
  const rHi = on ? on.end.row : pane.frozenRows ? g.frozenRows - 1 : MAX_ROWS - 1
  const cLo = on ? on.start.col : pane.frozenCols ? 0 : g.frozenCols
  const cHi = on ? on.end.col : pane.frozenCols ? g.frozenCols - 1 : MAX_COLS - 1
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

/** A scroll position in lines: 3.5 is the middle of the fourth line below (or right of) the frozen ones. */
export function toLines(axis: Axis, frozen: number, px: number): number {
  const from = axis.offset(frozen), i = axis.indexAt(from + px), size = axis.size(i)
  return i - frozen + (size > 0 ? Math.min(1, (from + px - axis.offset(i)) / size) : 0)
}
export function toPx(axis: Axis, frozen: number, lines: number): number {
  const at = Math.max(0, lines), i = Math.floor(at)
  return axis.offset(frozen + i) + (at - i) * axis.size(frozen + i) - axis.offset(frozen)
}
/** The same in any view: on pages the margin before a page counts as its first line. */
export function scrolledLines(g: SheetGeometry, along: 'rows' | 'cols', px: number): number {
  const pages = g.pages?.[along]
  if (!pages) return toLines(g[along], along === 'rows' ? g.frozenRows : g.frozenCols, px)
  const i = pages.lineAt(px), size = g[along].size(i)
  return i + (size > 0 ? Math.max(0, Math.min(1, (px - pages.at(i)) / size)) : 0)
}
export function scrolledPx(g: SheetLines, along: 'rows' | 'cols', lines: number): number {
  const pages = g.pages?.[along]
  if (!pages) return toPx(g[along], along === 'rows' ? g.frozenRows : g.frozenCols, lines)
  const at = Math.max(0, lines), i = Math.floor(at), k = pages.pageOf(i)
  return at > pages.starts[k] ? pages.at(i) + (at - i) * g[along].size(i) : k ? pages.page(k) : 0
}
/** Scroll position after the sheet was laid out anew: what stood first stays first. */
export function keepScrolled(was: SheetGeometry, now: SheetGeometry, along: 'rows' | 'cols', px: number): number {
  const a = was.pages?.[along], b = now.pages?.[along], frozen = (g: SheetGeometry) => (along === 'rows' ? g.frozenRows : g.frozenCols)
  if (a && b && was.zoom === now.zoom) { const i = a.lineAt(px); return a === b ? px : Math.max(0, px + b.at(i) - a.at(i)) }
  if (!a && !b && was.zoom === now.zoom) return frozen(was) === frozen(now) ? keepFirst(was[along], now[along], frozen(now), px) : px
  return px > 0 ? scrolledPx(now, along, Math.max(0, scrolledLines(was, along, px) + (a ? 0 : frozen(was)) - (b ? 0 : frozen(now)))) : px
}
/** How far a grid can scroll. */
export function scrollLimit(vp: Viewport): { x: number; y: number } {
  const g = vp.geom, f = frozenSize(g)
  return {
    x: Math.max(0, (g.pages ? g.pages.cols.total : g.cols.total - g.cols.offset(g.frozenCols)) - (vp.width - g.headerW - f.w)),
    y: Math.max(0, (g.pages ? g.pages.rows.total : g.rows.total - g.rows.offset(g.frozenRows)) - (vp.height - g.headerH - f.h))
  }
}

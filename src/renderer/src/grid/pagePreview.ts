/**
 * Page Break Preview on the grid: grey outside the print area, the number of each page, dashed
 * (automatic) and solid (manual) breaks, and what of it can be dragged.
 */
import type { RangeAddress } from '@core/model/address'
import type { PageLayout } from '@core/print/pagination'
import { cellInPane, frozenSize, paneRangeRect, panes, type Pane, type Rect, type Viewport } from './layout'

export interface PagePreview {
  layout: PageLayout
  /** Manual breaks in force (none while the sheet is fitted to pages). */
  manualRows: ReadonlySet<number>
  manualCols: ReadonlySet<number>
}

type Sides = { top?: true; bottom?: true; left?: true; right?: true }
/** What the pointer is on: a break (`from`: the first line after it), or the edges of a print area. */
export type PreviewHit = { kind: 'break'; axis: 'row' | 'col'; area: number; from: number } | { kind: 'edge'; area: number; sides: Sides }

const BREAK = '#1f5fbf', EDGE = 3

/** Bands with a line on screen. */
const onScreen = (bands: [number, number][], span: { first: number; last: number }) => bands.map((b, i) => ({ b, i })).filter(({ b }) => b[1] >= span.first && b[0] <= span.last)
const range = (rows: [number, number], cols: [number, number]): RangeAddress => ({ start: { row: rows[0], col: cols[0] }, end: { row: rows[1], col: cols[1] } })

export function drawPreview(ctx: CanvasRenderingContext2D, vp: Viewport, { layout, manualRows, manualCols }: PagePreview, dark: boolean): void {
  let base = 0
  const bases = layout.bands.map((b) => { const n = base; base += b.rows.length * b.cols.length; return n })
  for (const pane of panes(vp)) {
    const c = pane.clip, rect = (r: RangeAddress) => paneRangeRect(vp, r, pane)
    ctx.save()
    ctx.beginPath(); ctx.rect(c.x, c.y, c.w, c.h); ctx.clip()
    // Areas can overlap: the grey is cut out by each of them, not by turns.
    ctx.fillStyle = dark ? 'rgba(0,0,0,0.5)' : 'rgba(115,120,128,0.42)'
    for (const r of outside({ x: c.x, y: c.y, w: c.w, h: c.h }, layout.areas.map(rect))) ctx.fillRect(r.x, r.y, r.w, r.h)
    layout.areas.forEach((a, i) => {
      const { rows, cols } = layout.bands[i], seenRows = onScreen(rows, pane.rows), seenCols = onScreen(cols, pane.cols), whole = rect(a)
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle'
      ctx.fillStyle = dark ? 'rgba(255,255,255,0.2)' : 'rgba(60,64,72,0.2)'
      for (const r of seenRows) for (const col of seenCols) {
        const box = rect(range(r.b, col.b)), n = bases[i] + (layout.overThenDown ? r.i * cols.length + col.i : col.i * rows.length + r.i) + 1, text = `Page ${n}`
        const px = Math.min(box.h * 0.4, (box.w / text.length) * 1.3, 110)
        if (px < 7) continue
        ctx.font = `600 ${px.toFixed(1)}px "Segoe UI", -apple-system, Arial, sans-serif`
        ctx.fillText(text, box.x + box.w / 2, box.y + box.h / 2)
      }
      ctx.strokeStyle = dark ? '#6ea3f2' : BREAK
      const line = (x1: number, y1: number, x2: number, y2: number, width: number, dash: number[]) => { ctx.lineWidth = width; ctx.setLineDash(dash); ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke() }
      for (const { b } of seenRows) if (b[0] > a.start.row) { const y = rect(range(b, cols[0] ?? [a.start.col, a.start.col])).y; line(whole.x, y, whole.x + whole.w, y, 2, manualRows.has(b[0]) ? [] : [7, 5]) }
      for (const { b } of seenCols) if (b[0] > a.start.col) { const x = rect(range(rows[0] ?? [a.start.row, a.start.row], b)).x; line(x, whole.y, x, whole.y + whole.h, 2, manualCols.has(b[0]) ? [] : [7, 5]) }
      ctx.setLineDash([]); ctx.lineWidth = EDGE
      ctx.strokeRect(whole.x, whole.y, whole.w, whole.h)
    })
    ctx.restore()
  }
}

/** The part of `all` that none of the rects covers, as rects. */
export function outside(all: Rect, cut: Rect[]): Rect[] {
  let left = [all]
  for (const c of cut) left = left.flatMap((r) => {
    const x1 = Math.max(r.x, c.x), y1 = Math.max(r.y, c.y), x2 = Math.min(r.x + r.w, c.x + c.w), y2 = Math.min(r.y + r.h, c.y + c.h)
    if (x2 <= x1 || y2 <= y1) return [r]
    return [{ x: r.x, y: r.y, w: r.w, h: y1 - r.y }, { x: r.x, y: y2, w: r.w, h: r.y + r.h - y2 }, { x: r.x, y: y1, w: x1 - r.x, h: y2 - y1 }, { x: x2, y: y1, w: r.x + r.w - x2, h: y2 - y1 }].filter((p) => p.w > 0 && p.h > 0)
  })
  return left
}

const paneAt = (vp: Viewport, x: number, y: number): Pane | undefined => panes(vp).find(({ clip: c }) => x >= c.x && y >= c.y && x <= c.x + c.w && y <= c.y + c.h)

export function previewHit(vp: Viewport, { layout }: PagePreview, x: number, y: number, slop = 4): PreviewHit | null {
  const pane = paneAt(vp, x, y)
  if (!pane) return null
  const near = (a: number, b: number) => Math.abs(a - b) <= slop
  for (let area = layout.areas.length - 1; area >= 0; area--) {
    const a = layout.areas[area], r = paneRangeRect(vp, a, pane)
    if (x < r.x - slop || x > r.x + r.w + slop || y < r.y - slop || y > r.y + r.h + slop) continue
    // A line that a frozen pane covers cannot be seen, so it cannot be dragged either.
    const shown = (row: number, col: number) => cellInPane(vp, pane, row, col)
    const sides: Sides = {}
    if (near(x, r.x + r.w) && shown(pane.rows.first, a.end.col)) sides.right = true
    else if (near(x, r.x) && shown(pane.rows.first, a.start.col)) sides.left = true
    if (near(y, r.y + r.h) && shown(a.end.row, pane.cols.first)) sides.bottom = true
    else if (near(y, r.y) && shown(a.start.row, pane.cols.first)) sides.top = true
    if (Object.keys(sides).length) return { kind: 'edge', area, sides }
    const { rows, cols } = layout.bands[area]
    for (const { b } of onScreen(cols, pane.cols)) if (b[0] > a.start.col && near(x, paneRangeRect(vp, range([a.start.row, a.start.row], b), pane).x)) return { kind: 'break', axis: 'col', area, from: b[0] }
    for (const { b } of onScreen(rows, pane.rows)) if (b[0] > a.start.row && near(y, paneRangeRect(vp, range(b, [a.start.col, a.start.col]), pane).y)) return { kind: 'break', axis: 'row', area, from: b[0] }
  }
  return null
}

/** The line between two rows or columns nearest to a point: the index of the one after it. */
export function lineAt(vp: Viewport, axis: 'row' | 'col', px: number): number {
  const g = vp.geom, lines = axis === 'row' ? g.rows : g.cols, frozen = axis === 'row' ? frozenSize(g).h : frozenSize(g).w, count = axis === 'row' ? g.frozenRows : g.frozenCols
  const inside = Math.max(0, px - (axis === 'row' ? g.headerH : g.headerW))
  const at = inside < frozen ? inside : inside - frozen + lines.offset(count) + (axis === 'row' ? vp.scrollY : vp.scrollX)
  const i = lines.indexAt(at)
  return at - lines.offset(i) > lines.size(i) / 2 ? lines.nextVisible(i + 1) : i
}
/** Where that line is on screen. */
export function linePx(vp: Viewport, axis: 'row' | 'col', index: number): number {
  const g = vp.geom, row = axis === 'row', lines = row ? g.rows : g.cols, count = row ? g.frozenRows : g.frozenCols
  return (row ? g.headerH : g.headerW) + lines.offset(index) - (index < count ? 0 : row ? vp.scrollY : vp.scrollX)
}

/** A print area after its edges were dragged to a point; it keeps at least one cell. */
export function draggedArea(vp: Viewport, a: RangeAddress, sides: Sides, x: number, y: number): RangeAddress {
  const row = lineAt(vp, 'row', y), col = lineAt(vp, 'col', x)
  return {
    start: { row: sides.top ? Math.min(row, a.end.row) : a.start.row, col: sides.left ? Math.min(col, a.end.col) : a.start.col },
    end: { row: sides.bottom ? Math.max(row - 1, a.start.row) : a.end.row, col: sides.right ? Math.max(col - 1, a.start.col) : a.end.col }
  }
}

export function previewCursor(h: PreviewHit): string {
  if (h.kind === 'break') return h.axis === 'row' ? 'row-resize' : 'col-resize'
  const { top, bottom, left, right } = h.sides
  return (top && left) || (bottom && right) ? 'nwse-resize' : (top && right) || (bottom && left) ? 'nesw-resize' : top || bottom ? 'ns-resize' : 'ew-resize'
}

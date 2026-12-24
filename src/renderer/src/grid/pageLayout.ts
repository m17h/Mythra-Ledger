/**
 * Page Layout view on the grid: the paper of each page with its margins, the repeated titles, and
 * pages without anything on them. The cells of a page are drawn as a pane of the grid.
 */
import type { PageLayout } from '@core/print/pagination'
import { pageParts, type Pane, type Rect, type Viewport } from './layout'

/** The papers on screen. `row` and `col`: the page's number down and across. */
export function papers(vp: Viewport): { row: number; col: number; paper: Rect }[] {
  const g = vp.geom, p = g.pages
  if (!p) return []
  const { rows, cols } = pageParts(vp)
  return rows.flatMap((r) => cols.map((c) => ({ row: r.k, col: c.k, paper: { x: g.headerW + p.cols.page(c.k) - vp.scrollX, y: g.headerH + p.rows.page(r.k) - vp.scrollY, w: p.cols.paper, h: p.rows.paper } })))
}

/** The repeated title rows and columns, as panes to draw. */
export function titlePanes(vp: Viewport): Pane[] {
  if (!vp.geom.pages) return []
  const { rows, cols, geom } = pageParts(vp), out: Pane[] = []
  const add = (r: (typeof rows)[number]['body'] | null, c: (typeof cols)[number]['body'] | null) => {
    if (r && c) out.push({ rows: r.lines, cols: c.lines, clip: { x: c.at, y: r.at, w: c.size, h: r.size }, frozenRows: false, frozenCols: false, page: { row: -1, col: -1, cells: { start: { row: r.first, col: c.first }, end: { row: r.last, col: c.last } }, vp: { geom, width: vp.width, height: vp.height, scrollX: c.scroll, scrollY: r.scroll } } })
  }
  for (const r of rows) for (const c of cols) { add(r.titles, c.titles); add(r.titles, c.body); add(r.body, c.titles) }
  return out
}

export function drawPapers(ctx: CanvasRenderingContext2D, vp: Viewport, paper: string, dark: boolean): void {
  ctx.fillStyle = dark ? '#101214' : '#d4d7dc'
  ctx.fillRect(0, 0, vp.width, vp.height)
  for (const { paper: r } of papers(vp)) {
    ctx.fillStyle = dark ? '#3a3f46' : '#aab0b8'
    ctx.fillRect(r.x - 1, r.y - 1, r.w + 2, r.h + 2)
    ctx.fillStyle = paper
    ctx.fillRect(r.x, r.y, r.w, r.h)
  }
}

/** What does not print is paler; on an empty page stands how to use it. */
export function drawUnused(ctx: CanvasRenderingContext2D, vp: Viewport, layout: PageLayout, printArea: boolean, dark: boolean): void {
  const p = vp.geom.pages
  if (!p) return
  for (const { row, col, paper: r } of papers(vp)) {
    const at = { row: p.rows.starts[row], col: p.cols.starts[col] }
    if (layout.areas.length ? layout.areas.some((a) => at.row >= a.start.row && at.row <= a.end.row && at.col >= a.start.col && at.col <= a.end.col) : !row && !col) continue
    ctx.fillStyle = printArea ? (dark ? 'rgba(16,18,20,0.55)' : 'rgba(190,195,202,0.5)') : dark ? 'rgba(16,18,20,0.45)' : 'rgba(255,255,255,0.72)'
    ctx.fillRect(r.x, r.y, r.w, r.h)
    const text = 'Click to add data', px = Math.min(26 * p.zoom, 40)
    if (printArea || px < 6) continue
    ctx.fillStyle = dark ? 'rgba(255,255,255,0.45)' : '#8a9099'
    ctx.font = `${px.toFixed(1)}px "Segoe UI", -apple-system, Arial, sans-serif`
    ctx.textAlign = 'center'; ctx.textBaseline = 'middle'
    ctx.fillText(text, r.x + r.w / 2, r.y + r.h / 2)
  }
  ctx.textAlign = 'left'; ctx.textBaseline = 'alphabetic'
}

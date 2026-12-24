/** View > Synchronous Scrolling: two windows side by side move by the same number of rows and columns. */
import { gridCtl, paneCtls } from '../grid/controller'
import type { PaneId } from '../grid/panes'
import { scrolledLines, scrolledPx, type Viewport } from '../grid/layout'
import { useViews } from './state'

let following = false
let moved: { rows: number; cols: number; pane: PaneId } | null = null
/** The user scrolled a pane from `was` to `now`. */
export function tellScroll(pane: PaneId, vp: Viewport, was: { x: number; y: number }, now: { x: number; y: number }): void {
  if (following || !useViews.getState().pair?.sync) return
  const g = vp.geom, send = !moved
  moved ??= { rows: 0, cols: 0, pane }
  moved.pane = pane
  moved.rows += scrolledLines(g, 'rows', now.y) - scrolledLines(g, 'rows', was.y)
  moved.cols += scrolledLines(g, 'cols', now.x) - scrolledLines(g, 'cols', was.x)
  if (send) requestAnimationFrame(() => { const by = moved; moved = null; if (by && (by.rows || by.cols)) window.api?.views?.scrolled(by.rows, by.cols, by.pane) })
}

/** The other window was scrolled: its pane moves the same one here, or the active one where the split is another. */
export function followScroll(by: { rows: number; cols: number; pane: string }): void {
  const ctl = paneCtls.get(by.pane as PaneId) ?? gridCtl.current, vp = ctl?.viewport()
  if (!ctl || !vp || !useViews.getState().pair?.sync) return
  const g = vp.geom
  following = true
  try {
    ctl.scrollTo(by.cols ? scrolledPx(g, 'cols', scrolledLines(g, 'cols', vp.scrollX) + by.cols) : vp.scrollX, by.rows ? scrolledPx(g, 'rows', scrolledLines(g, 'rows', vp.scrollY) + by.rows) : vp.scrollY)
  } finally { following = false }
}

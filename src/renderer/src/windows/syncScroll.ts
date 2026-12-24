/** View > Synchronous Scrolling: two windows side by side move by the same number of rows and columns. */
import { gridCtl, paneCtls } from '../grid/controller'
import type { PaneId } from '../grid/panes'
import type { Axis } from '@core/model/axis'
import type { Viewport } from '../grid/layout'
import { useViews } from './state'

/** A scroll position in lines: 3.5 is the middle of the fourth line below (or right of) the frozen ones. */
export function toLines(axis: Axis, frozen: number, px: number): number {
  const from = axis.offset(frozen), i = axis.indexAt(from + px), size = axis.size(i)
  return i - frozen + (size > 0 ? Math.min(1, (from + px - axis.offset(i)) / size) : 0)
}
export function toPx(axis: Axis, frozen: number, lines: number): number {
  const at = Math.max(0, lines), i = Math.floor(at)
  return axis.offset(frozen + i) + (at - i) * axis.size(frozen + i) - axis.offset(frozen)
}

let following = false
let moved: { rows: number; cols: number; pane: PaneId } | null = null
/** The user scrolled a pane from `was` to `now`. */
export function tellScroll(pane: PaneId, vp: Viewport, was: { x: number; y: number }, now: { x: number; y: number }): void {
  if (following || !useViews.getState().pair?.sync) return
  const g = vp.geom, send = !moved
  moved ??= { rows: 0, cols: 0, pane }
  moved.pane = pane
  moved.rows += toLines(g.rows, g.frozenRows, now.y) - toLines(g.rows, g.frozenRows, was.y)
  moved.cols += toLines(g.cols, g.frozenCols, now.x) - toLines(g.cols, g.frozenCols, was.x)
  if (send) requestAnimationFrame(() => { const by = moved; moved = null; if (by && (by.rows || by.cols)) window.api?.views?.scrolled(by.rows, by.cols, by.pane) })
}

/** The other window was scrolled: its pane moves the same one here, or the active one where the split is another. */
export function followScroll(by: { rows: number; cols: number; pane: string }): void {
  const ctl = paneCtls.get(by.pane as PaneId) ?? gridCtl.current, vp = ctl?.viewport()
  if (!ctl || !vp || !useViews.getState().pair?.sync) return
  const g = vp.geom
  following = true
  try {
    ctl.scrollTo(by.cols ? toPx(g.cols, g.frozenCols, toLines(g.cols, g.frozenCols, vp.scrollX) + by.cols) : vp.scrollX, by.rows ? toPx(g.rows, g.frozenRows, toLines(g.rows, g.frozenRows, vp.scrollY) + by.rows) : vp.scrollY)
  } finally { following = false }
}

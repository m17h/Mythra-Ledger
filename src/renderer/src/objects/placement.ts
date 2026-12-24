/**
 * Where a drawing object (sheet-space rect) appears inside each grid pane. Pure TS — unit tested.
 * Both the object content and its selection frame/handles use this, so they always line up,
 * including objects that straddle a frozen split.
 */
import type { PxRect } from '@core/charts/anchor'
import { frozenSize, panes, type Pane, type Viewport } from '../grid/layout'

/** Screen offset of sheet coordinates inside a pane. */
export function paneShift(of: Viewport, { frozenRows, frozenCols, page }: Pick<Pane, 'frozenRows' | 'frozenCols' | 'page'>): { tx: number; ty: number } {
  const vp = page?.vp ?? of, g = vp.geom
  const f = frozenSize(g)
  return {
    tx: frozenCols ? g.headerW : g.headerW + f.w - g.cols.offset(g.frozenCols) - vp.scrollX,
    ty: frozenRows ? g.headerH : g.headerH + f.h - g.rows.offset(g.frozenRows) - vp.scrollY
  }
}

export interface PanePlacement {
  pane: Pane
  index: number
  /** Position relative to the pane's clip rect. */
  x: number
  y: number
}

/** Panes in which `r` is (at least partly) visible, with pane-local positions. `margin` widens the test (handles). */
export function placeInPanes(vp: Viewport, r: PxRect, margin = 0): PanePlacement[] {
  const out: PanePlacement[] = []
  panes(vp).forEach((pane, index) => {
    const { tx, ty } = paneShift(vp, pane)
    const x = r.x + tx - pane.clip.x
    const y = r.y + ty - pane.clip.y
    if (x - margin > pane.clip.w || y - margin > pane.clip.h || x + r.w + margin < 0 || y + r.h + margin < 0) return
    out.push({ pane, index, x, y })
  })
  return out
}

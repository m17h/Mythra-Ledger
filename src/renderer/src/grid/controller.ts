/**
 * Imperative handle to the mounted grid (set by <Grid/>), used by commands.
 */
import type { CellAddress, RangeAddress } from '@core/model/address'
import type { Rect, Viewport } from './layout'

export interface GridController {
  focus(): void
  reveal(addr: CellAddress): void
  viewport(): Viewport | null
  /** Rect of a range in window (client) coordinates. */
  clientRect(range: RangeAddress): Rect | null
  redraw(): void
  /** In px, as Viewport.scrollX / scrollY. */
  scrollTo(x: number, y: number): void
}

/** The grid that has the keys: with split panes the active one. */
export const gridCtl: { current: GridController | null } = { current: null }
/** Every mounted grid, by pane. */
export const paneCtls = new Map<string, GridController>()
export function redrawGrid(): void { for (const c of paneCtls.values()) c.redraw() }

/** Something in the grid that keeps the focus while it is used (text of a shape being typed). Returns true when it took it. */
export const focusKeeper: { current: (() => boolean) | null } = { current: null }

export function focusGrid(): void {
  if (focusKeeper.current?.()) return
  gridCtl.current?.focus()
}

export function revealCell(addr: CellAddress): void {
  gridCtl.current?.reveal(addr)
}

// ----- viewport change notifications (for DOM overlays positioned over cells) -----
const vpListeners = new Set<() => void>()
let vpTick = 0
export function notifyViewport(): void {
  vpTick++
  for (const l of vpListeners) l()
}
export function subscribeViewport(l: () => void): () => void {
  vpListeners.add(l)
  return () => vpListeners.delete(l)
}
export function viewportTick(): number {
  return vpTick
}

/** Axes carry geometry revisions; equal viewports need no DOM-overlay notification. */
export function sameViewport(a: Viewport, b: Viewport): boolean {
  const x = a.geom, y = b.geom
  return a.width === b.width && a.height === b.height && a.scrollX === b.scrollX && a.scrollY === b.scrollY &&
    x.rows.equals(y.rows) && x.cols.equals(y.cols) && x.zoom === y.zoom && x.headerW === y.headerW && x.headerH === y.headerH &&
    x.frozenRows === y.frozenRows && x.frozenCols === y.frozenCols && x.pages === y.pages
}

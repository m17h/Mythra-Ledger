/**
 * Split panes: up to four grids side by side on one sheet. The two beside each other share their
 * vertical scroll position, the two above each other their horizontal one. The unsplit window is the
 * upper left pane.
 */
import { createContext, useContext } from 'react'
import type { Sheet } from '@core/model/sheet'
import type { SplitPanes } from '@core/model/types'
import { cmd } from '../host/cmd'
import { activeSheet, useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { focusGrid, gridCtl, paneCtls, type GridController } from './controller'
import { colX, rowY, visibleSpan, type Viewport } from './layout'

export type PaneId = 'tl' | 'tr' | 'bl' | 'br'
export interface PanePlace { id: PaneId; right: boolean; bottom: boolean; split: SplitPanes }
export const PANE_NAMES: Record<PaneId, string> = { tl: 'upper left', tr: 'upper right', bl: 'lower left', br: 'lower right' }

/** Clockwise, the order of F6. */
export function paneIds(split: SplitPanes | undefined): PaneId[] {
  return !split ? ['tl'] : split.x && split.y ? ['tl', 'tr', 'br', 'bl'] : split.x ? ['tl', 'tr'] : ['tl', 'bl']
}
/** The pane that has the keys: the last one used, or as after splitting the lower right one. */
export function activePane(sheet: Pick<Sheet, 'id' | 'props'>, chosen = useUi.getState().panes[sheet.id]): PaneId {
  const ids = paneIds(sheet.props.split)
  return chosen && ids.includes(chosen) ? chosen : ids.includes('br') ? 'br' : ids.at(-1)!
}

/** What the layers of one grid stand on: with several panes the shared gridCtl is that of the active one. */
export const PaneContext = createContext<{ ctl: { current: GridController | null }; active: boolean }>({ ctl: gridCtl, active: true })
export const usePane = () => useContext(PaneContext)

/** Scroll position of a pane (px); of a split read from a file, what the file says. */
export function savedScroll(sheet: Sheet, place: PanePlace | undefined, axes: Pick<Viewport['geom'], 'rows' | 'cols'>): { x: number; y: number } {
  const s = useUi.getState().scroll[sheet.id], to = place?.split.to
  return {
    x: place?.right ? s?.x2 ?? (to ? axes.cols.offset(to.col) : 0) : s?.x ?? 0,
    y: place?.bottom ? s?.y2 ?? (to ? axes.rows.offset(to.row) : 0) : s?.y ?? 0
  }
}
/** Split the same way (or both not at all)? Then their panes stand where they were. */
export const sameShape = (a: SplitPanes | undefined, b: SplitPanes | undefined): boolean => !!a?.x === !!b?.x && !!a?.y === !!b?.y
export function keepScroll(sheetId: string, place: PanePlace | undefined, at: { x: number; y: number }): void {
  const { scroll, set } = useUi.getState(), old = scroll[sheetId] ?? { x: 0, y: 0 }
  set({ scroll: { ...scroll, [sheetId]: { ...old, [place?.right ? 'x2' : 'x']: at.x, [place?.bottom ? 'y2' : 'y']: at.y } } })
}

/** Panes that scroll together. */
interface Peer { place: PanePlace; follow(x: number | undefined, y: number | undefined): void; y(): number }
const peers = new Set<Peer>()
export function joinPanes(p: Peer): () => void { peers.add(p); return () => { peers.delete(p) } }
export function scrolled(from: PanePlace, x: number | undefined, y: number | undefined): void {
  for (const p of peers) if (p.place.id !== from.id) p.follow(p.place.right === from.right ? x : undefined, p.place.bottom === from.bottom ? y : undefined)
}
/** Where the lowest pane stands: row headings are as wide in the upper as in the lower one. */
export const lowestScroll = (y: number): number => Math.max(y, ...[...peers].map((p) => p.y()))

export function activatePane(sheetId: string, id: PaneId): void {
  const ctl = paneCtls.get(id)
  if (ctl) gridCtl.current = ctl
  const { panes, set } = useUi.getState()
  if (panes[sheetId] !== id) set({ panes: { ...panes, [sheetId]: id } })
}

let visited = new Set<PaneId>()
/** F6: the next pane; false when all were visited and the keys go on to the ribbon. */
export function nextPane(back: boolean): boolean {
  const sheet = activeSheet(), ids = paneIds(sheet.props.split)
  if (ids.length < 2) return false
  const now = activePane(sheet)
  visited.add(now)
  const next = ids[(ids.indexOf(now) + (back ? ids.length - 1 : 1)) % ids.length]
  if (visited.has(next)) { visited = new Set(); return false }
  activatePane(sheet.id, next)
  focusGrid()
  return true
}
export const forgetVisited = (): void => { if (visited.size) visited = new Set() }

const view = (patch: { split: SplitPanes | undefined }): void => cmd.setSheetView(useDoc.getState().workbook, activeSheet().id, patch)

/** View > Split: at the active cell, in the middle when that is the first one shown; frozen panes become split ones. Again: away with it. */
export function toggleSplit(): void {
  const sheet = activeSheet(), vp = gridCtl.current?.viewport()
  if (!vp || sheet.props.chartSheet) return
  if (sheet.props.split) return removeSplit()
  const g = vp.geom, span = visibleSpan(vp), a = useDoc.getState().selection.active, first = { row: span.rows.first, col: span.cols.first }
  if (g.frozenRows || g.frozenCols) {
    const x = g.frozenCols ? colX(vp, 0) + g.cols.offset(g.frozenCols) : undefined, y = g.frozenRows ? rowY(vp, 0) + g.rows.offset(g.frozenRows) : undefined
    return makeSplit(sheet, { x, y, to: first }, { x: g.frozenCols ? 0 : vp.scrollX, y: g.frozenRows ? 0 : vp.scrollY }, vp)
  }
  const inside = a.row >= first.row && a.row <= span.rows.last && a.col >= first.col && a.col <= span.cols.last && (a.row > first.row || a.col > first.col)
  const to = inside ? { row: a.row, col: a.col } : middle(vp)
  makeSplit(sheet, { x: to.col > first.col ? colX(vp, to.col) : undefined, y: to.row > first.row ? rowY(vp, to.row) : undefined, to }, { x: vp.scrollX, y: vp.scrollY }, vp)
}
const middle = (vp: Viewport) => ({ row: vp.geom.rows.indexAt(vp.scrollY + (vp.height - vp.geom.headerH) / 2), col: vp.geom.cols.indexAt(vp.scrollX + (vp.width - vp.geom.headerW) / 2) })

function makeSplit(sheet: Sheet, split: SplitPanes, at: { x: number; y: number }, vp: Viewport): void {
  if (!split.x && !split.y) return
  const { scroll, set } = useUi.getState(), g = vp.geom
  set({ scroll: { ...scroll, [sheet.id]: { ...at, x2: g.cols.offset(split.to!.col), y2: g.rows.offset(split.to!.row) } } })
  view({ split })
}
/** What the active pane shows stays on screen. */
export function removeSplit(axis?: 'x' | 'y'): void {
  const sheet = activeSheet(), { split } = sheet.props
  if (!split) return
  const left: SplitPanes | undefined = axis && split.x && split.y ? { ...split, [axis]: undefined } : undefined
  const id = activePane(sheet), { scroll, panes, set } = useUi.getState(), s = scroll[sheet.id], vp = paneCtls.get(id)?.viewport()
  if (vp) set({
    scroll: { ...scroll, [sheet.id]: { ...s, x: !left || axis === 'x' ? vp.scrollX : s?.x ?? 0, y: !left || axis === 'y' ? vp.scrollY : s?.y ?? 0 } },
    panes: { ...panes, [sheet.id]: (left ? (axis === 'x' ? id[0] + 'l' : 't' + id[1]) : 'tl') as PaneId }
  })
  view({ split: left && { ...(left.x ? { x: left.x } : {}), ...(left.y ? { y: left.y } : {}), ...(left.to ? { to: left.to } : {}) } })
}

/** A split bar (or box) was dropped at `x` / `y` px of the grids' box: on the nearest line between cells, or off the edge. */
export function moveSplit(axis: 'x' | 'y', at: number, size: number): void {
  const sheet = activeSheet(), split = sheet.props.split, vp = paneCtls.get('tl')?.viewport()
  if (!vp) return
  const g = vp.geom, header = axis === 'x' ? g.headerW : g.headerH, lines = axis === 'x' ? g.cols : g.rows, scrolledBy = axis === 'x' ? vp.scrollX : vp.scrollY
  if (at < header + 12 || at > size - 40) return split?.[axis] ? removeSplit(axis) : undefined
  let i = lines.indexAt(at - header + scrolledBy)
  if (at - header + scrolledBy - lines.offset(i) > lines.size(i) / 2) i = lines.nextVisible(i + 1)
  const px = header + lines.offset(i) - scrolledBy
  if (px <= header) return
  if (split?.[axis]) return view({ split: { ...split, [axis]: px } })
  const other = axis === 'x' ? 'y' : 'x', key = axis === 'x' ? 'col' : 'row', first = visibleSpan(vp)
  const to = { row: first.rows.first, col: first.cols.first, ...(split?.to ?? {}), [key]: i }, s = useUi.getState().scroll[sheet.id]
  makeSplit(sheet, { ...(split?.[other] ? { [other]: split[other] } : {}), [axis]: px, to }, { x: vp.scrollX, y: vp.scrollY }, vp)
  // The other direction goes on where it was.
  if (split?.[other] && s) { const { scroll, set } = useUi.getState(); set({ scroll: { ...scroll, [sheet.id]: { ...scroll[sheet.id], ...(other === 'x' ? { x2: s.x2 } : { y2: s.y2 }) } } }) }
}

/** Freezing a split window freezes it where it is split. */
export function frozenFromSplit(sheet: Sheet): { rows: number; cols: number } | null {
  const { split } = sheet.props, vp = paneCtls.get('tl')?.viewport()
  if (!split || !vp) return null
  const g = vp.geom
  return { rows: split.y ? g.rows.indexAt(split.y - g.headerH + vp.scrollY + 1) : 0, cols: split.x ? g.cols.indexAt(split.x - g.headerW + vp.scrollX + 1) : 0 }
}

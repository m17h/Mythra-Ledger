/**
 * How a sheet is shown: zoom, gridlines, headings, outline symbols, frozen or split panes. As in Excel these are no
 * undo steps. Everything that changes them goes through setSheetView, so that a second window on the
 * workbook can keep its own (host/cmd.ts, ViewWorkbook.ownViews).
 */
import { MAX_COLS, MAX_ROWS, type CellAddress } from '../model/address'
import { Axis } from '../model/axis'
import type { Sheet } from '../model/sheet'
import type { BookWindow, SheetProps, SheetViewMode, SplitPanes } from '../model/types'
import type { Workbook } from '../model/workbook'

export const VIEW_KEYS = ['view', 'zoom', 'viewZooms', 'showGridlines', 'showHeaders', 'hideOutline', 'freeze', 'split'] as const
export type SheetViewProps = Pick<SheetProps, (typeof VIEW_KEYS)[number]>

/** Frozen and split panes exclude each other: setting one takes the other away. */
export function viewPatch(patch: Partial<SheetViewProps>): Partial<SheetViewProps> {
  const next = { ...patch }
  if (next.freeze && !(next.freeze.rows || next.freeze.cols)) next.freeze = undefined
  if (next.split && !(next.split.x || next.split.y)) next.split = undefined
  if (next.freeze) next.split = undefined
  else if (next.split) next.freeze = undefined
  return next
}

/** Zoom a view starts with when a sheet is shown in it for the first time, as in Excel. */
export const FIRST_ZOOM: Record<SheetViewMode | 'normal', number> = { normal: 1, pageBreakPreview: 0.6, pageLayout: 1 }
/** Show the sheet in another view. Each view has its own zoom. Page Layout view knows no frozen or split panes. */
export function viewModePatch(p: Pick<SheetProps, 'view' | 'zoom' | 'viewZooms'>, view: SheetViewMode | undefined): Partial<SheetViewProps> {
  if (view === p.view) return {}
  const { [view ?? 'normal']: zoom, ...rest } = p.viewZooms ?? {}
  return { view, zoom: zoom ?? FIRST_ZOOM[view ?? 'normal'], viewZooms: { ...rest, [p.view ?? 'normal']: p.zoom }, ...(view === 'pageLayout' ? { freeze: undefined, split: undefined } : {}) }
}

/** All of them, also those that are not set: what a window shows a sheet with. */
export const sheetView = (p: Partial<SheetProps>): SheetViewProps => Object.fromEntries(VIEW_KEYS.map((k) => [k, p[k]])) as unknown as SheetViewProps

/** Page Layout view shows no panes; a file can have some with it all the same. */
export const shownSplit = (p: Pick<SheetProps, 'view' | 'split'>): SplitPanes | undefined => (p.view === 'pageLayout' ? undefined : p.split)

// ----- where the lines stand on screen --------------------------------------------------------

export interface ViewAxes { rows: Axis; cols: Axis }
const zoomed = (px: number, zoom: number) => Math.max(0, Math.round(px * zoom))
/** Rows and columns of a sheet as a grid draws them: every size rounded at its zoom. */
export function viewAxes(sheet: Sheet, zoom: number): ViewAxes {
  const sizes = (own: Iterable<[number, number]>, hidden: Iterable<number>) => [...[...own].map(([i, px]): [number, number] => [i, zoomed(px, zoom)]), ...[...hidden].map((i): [number, number] => [i, 0])]
  return { rows: new Axis(MAX_ROWS, zoomed(sheet.props.defaultRowHeight, zoom), sizes(sheet.rowHeights, sheet.hiddenRows), sheet.props.hiddenFrom), cols: new Axis(MAX_COLS, zoomed(sheet.props.defaultColWidth, zoom), sizes(sheet.colWidths, sheet.hiddenCols)) }
}
/** Width of the row-header column; grows with the number of digits shown. */
export function rowHeaderWidth(maxRowShown: number, zoom: number): number {
  const digits = String(maxRowShown + 1).length
  return Math.round(Math.max(36, 10 + digits * 8) * zoom)
}
export const colHeaderHeight = (zoom: number): number => Math.round(20 * zoom)

export interface PaneLines { rows: number; cols: number; to?: CellAddress }
const heads = (s: Sheet, zoom: number, shown: boolean, last: number) => (shown && !s.props.chartSheet ? { w: rowHeaderWidth(last, zoom), h: colHeaderHeight(zoom) } : { w: 0, h: 0 })
/** Split so that the upper left pane, which begins with `first`, shows so many rows and columns. */
export function splitAfter(s: Sheet, n: PaneLines, view: { zoom: number; showHeaders: boolean }, first: CellAddress = { row: 0, col: 0 }, axes: ViewAxes = viewAxes(s, view.zoom)): SplitPanes | undefined {
  const head = heads(s, view.zoom, view.showHeaders, first.row + n.rows), px = (axis: Axis, from: number, count: number, header: number) => header + axis.offset(from + count) - axis.offset(from)
  if (!n.rows && !n.cols) return undefined
  return { ...(n.cols ? { x: px(axes.cols, first.col, n.cols, head.w) } : {}), ...(n.rows ? { y: px(axes.rows, first.row, n.rows, head.h) } : {}), ...(n.to ? { to: n.to } : {}) }
}
/** The other way round: how many rows and columns the upper left pane shows. */
export function paneLines(s: Sheet, split: SplitPanes, view: { zoom: number; showHeaders: boolean }, first: CellAddress = { row: 0, col: 0 }, axes: ViewAxes = viewAxes(s, view.zoom)): PaneLines {
  const top = axes.rows.offset(first.row), last = split.y ? axes.rows.indexAt(top + split.y) : first.row, head = heads(s, view.zoom, view.showHeaders, last)
  const n = (axis: Axis, from: number, px: number | undefined, header: number) => (px ? Math.max(1, axis.indexAt(axis.offset(from) + px - header + 1) - from) : 0)
  return { rows: n(axes.rows, first.row, split.y, head.h), cols: n(axes.cols, first.col, split.x, head.w), ...(split.to ? { to: split.to } : {}) }
}

export function setSheetView(wb: Workbook, sheetId: string, patch: Partial<SheetViewProps>): void {
  const props = wb.getSheet(sheetId)?.props
  if (!props) return
  // New panes: where the ones of the file were scrolled to says nothing about them.
  const [first, ...others] = wb.props.windows ?? [], place = first?.sheets[sheetId]
  if (place && ('freeze' in patch || 'split' in patch)) wb.setWindows([{ ...first, sheets: { ...first.sheets, [sheetId]: { ...place, corner: undefined, pane: undefined } } }, ...others])
  wb.withoutHistory(() => {
    for (const [k, v] of Object.entries(viewPatch(patch))) if (props[k as keyof SheetViewProps] !== v) wb.setSheetProp(sheetId, k as keyof SheetProps, v as never)
  }, 'system')
}

/** The windows as they are now, for the file (io/viewXml.ts). */
export function setBookWindows(wb: Workbook, windows: BookWindow[]): void { wb.setWindows(windows) }

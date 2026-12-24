/**
 * How a sheet is shown: zoom, gridlines, headings, outline symbols, frozen or split panes. As in Excel these are no
 * undo steps. Everything that changes them goes through setSheetView, so that a second window on the
 * workbook can keep its own (host/cmd.ts, ViewWorkbook.ownViews).
 */
import type { BookWindow, SheetProps } from '../model/types'
import type { Workbook } from '../model/workbook'

export const VIEW_KEYS = ['zoom', 'showGridlines', 'showHeaders', 'hideOutline', 'freeze', 'split'] as const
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

/** All of them, also those that are not set: what a window shows a sheet with. */
export const sheetView = (p: Partial<SheetProps>): SheetViewProps => Object.fromEntries(VIEW_KEYS.map((k) => [k, p[k]])) as unknown as SheetViewProps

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

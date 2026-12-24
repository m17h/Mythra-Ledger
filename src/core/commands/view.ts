/**
 * How a sheet is shown: zoom, gridlines, headings, frozen or split panes. As in Excel these are no
 * undo steps. Everything that changes them goes through setSheetView, so that a second window on the
 * workbook can keep its own (renderer: windows/viewOf.ts).
 */
import type { SheetProps } from '../model/types'
import type { Workbook } from '../model/workbook'

export const VIEW_KEYS = ['zoom', 'showGridlines', 'showHeaders', 'freeze', 'split'] as const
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

export function setSheetView(wb: Workbook, sheetId: string, patch: Partial<SheetViewProps>): void {
  const props = wb.getSheet(sheetId)?.props
  if (!props) return
  wb.withoutHistory(() => {
    for (const [k, v] of Object.entries(viewPatch(patch))) if (props[k as keyof SheetViewProps] !== v) wb.setSheetProp(sheetId, k as keyof SheetProps, v as never)
  }, 'system')
}

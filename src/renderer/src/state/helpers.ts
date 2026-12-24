/** Small helpers for code without a user interface of its own (importing no components). */
import type { RangeAddress } from '@core/model/address'
import { revealCell } from '../grid/controller'
import { useDoc } from './doc'

export const errorText = (e: unknown): string => (e instanceof Error ? e.message : String(e))

/** Show a sheet or a place in it. */
export function showSheet(sheetId: string, range?: RangeAddress): void {
  useDoc.getState().setActiveSheet(sheetId)
  if (!range) return
  useDoc.getState().setSelection({ active: range.start, ranges: [range] })
  revealCell(range.start)
}

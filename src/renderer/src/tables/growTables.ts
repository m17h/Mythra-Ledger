/** Tables follow what is typed, pasted or filled next to them (Options > Tables). */
import type { RangeAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'

/**
 * Called after an edit. The growth and the calculated-column fill are an undo step of their own, so
 * one Undo takes them back and keeps what was typed (as in Excel).
 */
export function growTables(sheetId: string, ranges: RangeAddress[]): void {
  const { tableAutoExpand: expand, tableAutoFill: fill } = useSettings.getState()
  if (!expand && !fill) return
  const wb = useDoc.getState().workbook
  if (!wb.getSheet(sheetId)?.props.tables.length) return
  for (const r of ranges) cmd.autoExpandTables(wb, sheetId, r, { expand, fill })
}

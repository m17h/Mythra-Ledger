/**
 * A number or date typed into a column that is too narrow for it makes the column wider, as in
 * Excel: only columns whose width nobody set by hand (Sheet.bestFit, or no width of their own), never
 * for text, and never narrower. It belongs to the undo step of the typing.
 */
import type { RangeAddress } from '../model/address'
import { permits, protectionOf } from '../model/protection'
import type { CellStyle } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { DeepReadonly } from '../model/styles'
import { formatCellValue } from '../format'
import { userRegion } from '../locale/region'

/** Of a big selection that gets a number format only so many cells are looked at. */
const LIMIT = 20_000
const MAX_WIDTH = 1500

/** What has to fit: numbers in the General format can do without their decimals. */
function numberText(value: number, format: string | undefined): string {
  if ((format === undefined || format === 'General') && Math.abs(value) < 1e11 && !Number.isInteger(value)) return Math.abs(value) < 1 ? '' : String(Math.trunc(value))
  return formatCellValue(value, format, userRegion()).text
}

/** `width`: pixels (at zoom 1) a text of this style needs in a cell. */
export function fitNumberColumns(wb: Workbook, sheetId: string, ranges: readonly RangeAddress[], width: (text: string, style: DeepReadonly<CellStyle>) => number): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return
  const p = protectionOf(sheet)
  if (p && !permits(p, 'allowFormatColumns')) return
  const want = new Map<number, number>()
  let seen = 0
  for (const r of ranges) for (const [{ row, col }, cell] of sheet.cellsInRange(r)) {
    if (++seen > LIMIT) break
    if (typeof cell.value !== 'number' || sheet.hiddenCols.has(col) || sheet.hiddenRows.has(row) || (sheet.colWidths.has(col) && !sheet.bestFit.has(col))) continue
    const style = wb.styles.get(cell.styleId), { shrinkToFit, textRotation } = style.alignment ?? {}
    if (shrinkToFit || textRotation || sheet.mergeAt(row, col)) continue
    const text = numberText(cell.value, style.numberFormat)
    if (!text) continue
    const w = Math.min(MAX_WIDTH, Math.ceil(width(text, style)))
    if (w > Math.max(sheet.colWidth(col), want.get(col) ?? 0)) want.set(col, w)
  }
  if (want.size) wb.transactInto(wb.historyToken, 'Typing', () => { for (const [col, w] of want) wb.setColWidth(sheetId, col, w, true) }, 'user')
}

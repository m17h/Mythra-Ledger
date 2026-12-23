/** Data > What-If Analysis > Data Table. The formula itself: model/dataTable.ts, engine/functions/whatif.ts. */
import { cellKey, formatAddress, normalizeRange, rangeContains, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import { parseTableFormula, tableFormula, tableInput } from '../model/dataTable'
import type { CellData } from '../model/types'
import { toCellData, type Workbook } from '../model/workbook'
import { assertWholeArrays } from './arrays'
import type { CmdOpts } from './index'

export interface DataTableInputs {
  /** The cell the values in the top row go into. */
  row?: CellAddress | null
  /** The cell the values in the left column go into. */
  col?: CellAddress | null
}

export const BAD_INPUT_CELL = 'Input cell reference is not valid.'

/** Why this data table cannot be made, or null. `range` holds the formulas and the values to try, too. */
export function dataTableProblem(wb: Workbook, sheetId: string, range: RangeAddress, inputs: DataTableInputs): string | null {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return 'That sheet no longer exists.'
  const r = normalizeRange(range.start, range.end)
  if (r.end.row === r.start.row || r.end.col === r.start.col) return 'Selection is not valid. Select the formula, the values to try and the empty cells for the results.'
  if (!inputs.row && !inputs.col) return BAD_INPUT_CELL
  const box = resultBox(r)
  for (const c of [inputs.row, inputs.col]) if (c && rangeContains(box, c)) return 'An input cell cannot be one of the result cells of the data table.'
  if (inputs.row && inputs.col && inputs.row.row === inputs.col.row && inputs.row.col === inputs.col.col) return 'The row and the column input cell must be different cells.'
  if (sheet.props.tables.some((t) => rangesIntersect(t.range, box))) return "A data table can't be inside a table. Convert the table to a range first."
  if (sheet.props.merges.some((m) => rangesIntersect(m, box))) return "You can't do that to a merged cell."
  return null
}

/** The cells the results go into. */
export const resultBox = (range: RangeAddress): RangeAddress => ({ start: { row: range.start.row + 1, col: range.start.col + 1 }, end: { ...range.end } })

/**
 * Make a data table. With a row and a column input cell the formula is in the top left corner of
 * `range`; with one of them the formulas are in the top row (column input) or the left column (row input).
 */
export function createDataTable(wb: Workbook, sheetId: string, range: RangeAddress, inputs: DataTableInputs, opts?: CmdOpts): RangeAddress {
  const problem = dataTableProblem(wb, sheetId, range, inputs)
  if (problem) throw new Error(problem)
  const box = resultBox(normalizeRange(range.start, range.end)), sheet = wb.getSheet(sheetId)!
  assertWholeArrays(sheet, box)
  const formula = tableFormula(inputs.row ?? null, inputs.col ?? null)
  wb.transact(opts?.label ?? 'Data table', () => {
    for (let r = box.start.row; r <= box.end.row; r++) {
      for (let c = box.start.col; c <= box.end.col; c++) {
        const old = sheet.getCell(r, c)
        const { styleId } = old ? toCellData(old) : { styleId: sheet.styleIdAt(r, c) || undefined }
        const data: CellData = { value: null, formula, arrayRange: { start: { ...box.start }, end: { ...box.end } } }
        if (styleId) data.styleId = styleId
        wb.setCell(sheetId, r, c, data)
      }
    }
  }, opts?.origin ?? 'user')
  return box
}

/** `$B$3`, for the dialog. */
export const inputText = (a: CellAddress): string => formatAddress(a, true, true)

/** The data tables of a sheet: their boxes, the ranges they were made from, and their input cells. */
export function dataTables(wb: Workbook, sheetId: string): { box: RangeAddress; range: RangeAddress; row: CellAddress | 'deleted' | null; col: CellAddress | 'deleted' | null }[] {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return []
  return [...sheet.arrayRanges()].flatMap((box) => {
    const f = parseTableFormula(sheet.cells.peek(cellKey(box.start.row, box.start.col))?.formula)
    return f ? [{ box, range: { start: { row: box.start.row - 1, col: box.start.col - 1 }, end: { ...box.end } }, row: tableInput(f.row), col: tableInput(f.col) }] : []
  })
}

/** A data table and its input cells are always on one sheet, so none of them can be cut to another one alone. */
export function assertDataTablesStay(wb: Workbook, sheetId: string, moving: RangeAddress): void {
  for (const t of dataTables(wb, sheetId)) {
    if (rangesIntersect(t.box, moving)) throw new Error('A data table can only be moved on its own sheet.')
    for (const c of [t.row, t.col]) if (c && c !== 'deleted' && rangeContains(moving, c)) throw new Error(`${formatAddress(c)} is an input cell of a data table, so it has to stay on this sheet.`)
  }
}

/**
 * Data › Flash Fill (Ctrl+E): fill a column from examples typed next to the data.
 *
 * The data region is the block of rows around the active cell that have values in the columns
 * next to it; every other non-empty column of the region is an input. Typed cells in the active
 * column are the examples; empty ones are filled with text (as Excel does). One undo step.
 */
import type { CellAddress, RangeAddress } from '../model/address'
import { MAX_COLS } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import { userRegion } from '../locale/region'
import { applyFlashFill, derivedFromInputs, inferFlashFillDetailed, type FlashFillExample } from '../flashfill/infer'
import type { CmdOpts } from './index'

export const FLASH_FILL_NO_PATTERN =
  "We looked at all the data next to the selection and didn't see a pattern for filling in values for you. To use Flash Fill, enter a couple of examples of the output you'd like to see, keep the active cell in the column you want filled in, and click the Flash Fill button again."

/** Examples contradict each other, or the best patterns disagree on rows to fill. */
export const FLASH_FILL_CONFLICT = "Flash Fill couldn't find a pattern that matches all of your examples — try more examples."

export class FlashFillError extends Error {}

export interface FlashFillResult {
  /** Cells written. */
  filled: CellAddress[]
  /** Bounding range of the filled cells (null when nothing was filled). */
  range: RangeAddress | null
}

function text(wb: Workbook, sheet: Sheet, row: number, col: number): string {
  const cell = sheet.getCell(row, col)
  if (!cell || cell.value === null) return ''
  return formatCellValue(cell.value, wb.styles.get(sheet.styleIdAt(row, col)).numberFormat, userRegion()).text
}

/** Columns that hold data next to `col` (contiguous on each side), and the rows of the block. */
export function flashFillRegion(wb: Workbook, sheet: Sheet, at: CellAddress): { rows: [number, number]; cols: number[] } | null {
  const col = at.col
  const filled = (r: number, c: number) => text(wb, sheet, r, c) !== ''
  // Input columns: walk left and right from the target while columns have data near the active row.
  const near = (c: number) => {
    for (let r = Math.max(0, at.row - 1); r <= at.row + 1; r++) if (filled(r, c)) return true
    return false
  }
  const cols: number[] = []
  for (let c = col - 1; c >= 0 && near(c); c--) cols.unshift(c)
  for (let c = col + 1; c < MAX_COLS && near(c); c++) cols.push(c)
  if (!cols.length) return null
  const rowHasInput = (r: number) => cols.some((c) => filled(r, c))
  const used = sheet.usedRange()
  const last = used ? used.end.row : at.row
  let r1 = at.row
  while (r1 > 0 && (rowHasInput(r1 - 1) || filled(r1 - 1, col))) r1--
  let r2 = at.row
  while (r2 < last && (rowHasInput(r2 + 1) || filled(r2 + 1, col))) r2++
  return { rows: [r1, r2], cols }
}

export function flashFill(wb: Workbook, sheetId: string, at: CellAddress, opts?: CmdOpts): FlashFillResult {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new FlashFillError(FLASH_FILL_NO_PATTERN)
  const region = flashFillRegion(wb, sheet, at)
  if (!region) throw new FlashFillError(FLASH_FILL_NO_PATTERN)
  const { rows: [r1, r2], cols } = region
  const examples: (FlashFillExample & { row: number })[] = []
  const targets: { row: number; inputs: string[] }[] = []
  for (let r = r1; r <= r2; r++) {
    const inputs = cols.map((c) => text(wb, sheet, r, c))
    const cell = sheet.getCell(r, at.col)
    if (cell && cell.value !== null && cell.value !== '') {
      if (cell.formula === undefined) examples.push({ row: r, inputs, output: text(wb, sheet, r, at.col) })
    } else if (inputs.some((x) => x !== '')) targets.push({ row: r, inputs })
  }
  if (!examples.length || !targets.length) throw new FlashFillError(FLASH_FILL_NO_PATTERN)
  const rows = targets.map((t) => t.inputs)
  let result = inferFlashFillDetailed(examples, rows)
  // The first row of the block may be a header ("Name" -> "First"): the only example that can be
  // set aside. Every other example must be satisfied — contradictions are reported, never dropped.
  // A header can't be derived from its own inputs ("First" is not part of "Name"); data like "John" from "John Smith" can.
  const headerLike = examples.length > 1 && examples[0].row === r1 && !derivedFromInputs(examples[0])
  if (!result.program && headerLike) result = inferFlashFillDetailed(examples.slice(1), rows)
  const program = result.program
  if (!program || result.ambiguous) throw new FlashFillError(examples.length > 1 ? FLASH_FILL_CONFLICT : FLASH_FILL_NO_PATTERN)
  const writes = targets.map((t) => ({ row: t.row, value: applyFlashFill(program, t.inputs) })).filter((w): w is { row: number; value: string } => w.value !== null && w.value !== '')
  if (!writes.length) throw new FlashFillError(FLASH_FILL_NO_PATTERN)
  wb.transact(opts?.label ?? 'Flash Fill', () => {
    for (const w of writes) {
      const styleId = sheet.getCell(w.row, at.col)?.styleId ?? sheet.styleIdAt(w.row, at.col)
      wb.setCell(sheetId, w.row, at.col, styleId ? { value: w.value, styleId } : { value: w.value })
    }
  }, opts?.origin ?? 'user')
  const filled = writes.map((w) => ({ row: w.row, col: at.col }))
  return { filled, range: { start: { row: writes[0].row, col: at.col }, end: { row: writes[writes.length - 1].row, col: at.col } } }
}

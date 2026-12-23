/**
 * Excel's "You can't change part of an array" for legacy (CSE) array formulas: shared by the
 * content-changing commands (typing, clearing, filling, paste, cut / move).
 */
import { cellKey, type RangeAddress } from '../model/address'
import { tableBox } from '../model/dataTable'
import type { Sheet } from '../model/sheet'
import type { Cell } from '../model/types'
import { assertPivotsWhole } from './pivotGuard'

export const PART_OF_ARRAY = "You can't change part of an array."
export const PART_OF_TABLE = "You can't change part of a data table."

/** The refusal for an array formula, given one of its cells. */
export const partOfArray = (cell: Pick<Cell, 'formula' | 'arrayRange'> | undefined): Error => new Error(tableBox(cell) ? PART_OF_TABLE : PART_OF_ARRAY)
/** The same for a box from `sheet.arrayRanges()`. */
export const partOfArrayAt = (sheet: Sheet, box: RangeAddress): Error => partOfArray(sheet.cells.peek(cellKey(box.start.row, box.start.col)))

export const rangeInside = (a: RangeAddress, b: RangeAddress) =>
  a.start.row >= b.start.row && a.end.row <= b.end.row && a.start.col >= b.start.col && a.end.col <= b.end.col

/**
 * Excel's "You can't change part of an array": every legacy (CSE) array formula touching `range`
 * must lie inside it (or inside `moving`, a block that moves away in the same step). Checked before
 * anything changes, and only by operations that change contents (typing, fill, paste other than
 * formats, cut / move, clear contents or all); formatting part of an array is allowed, as in Excel.
 */
export function assertWholeArrays(sheet: Sheet, range: RangeAddress, moving?: RangeAddress): void {
  assertPivotsWhole(sheet, range, moving)
  for (const [, cell] of sheet.cellsInRange(range)) {
    const ar = cell.arrayRange
    if (ar && !rangeInside(ar, range) && !(moving && rangeInside(ar, moving))) throw partOfArray(cell)
  }
}

/**
 * Typing into one cell: refused on any cell of a multi-cell array, its anchor included (Excel:
 * a multi-cell array is only changed as a whole, e.g. by clearing the whole array). A single-cell
 * array is the whole array, so it stays editable.
 */
export function assertCellEditable(sheet: Sheet, row: number, col: number): void {
  if (sheet.props.pivots?.length) assertPivotsWhole(sheet, { start: { row, col }, end: { row, col } })
  // (peek: a read, never turns a typed value cell into an object)
  const cell = sheet.cells.peek(cellKey(row, col)), ar = cell?.arrayRange
  if (!ar) return
  if (ar.start.row !== ar.end.row || ar.start.col !== ar.end.col) throw partOfArray(cell)
}

/**
 * As assertWholeArrays for a region that is not a rectangle: the cells of `bbox` for which
 * `changes(row, col)` holds (e.g. a fill target without its source). Every array touching one of
 * them must have all its cells changed.
 */
export function assertWholeArraysWhere(sheet: Sheet, bbox: RangeAddress, changes: (row: number, col: number) => boolean): void {
  for (const [at, cell] of sheet.cellsInRange(bbox)) {
    const ar = cell.arrayRange
    if (!ar || !changes(at.row, at.col)) continue
    const r1 = Math.min(ar.start.row, ar.end.row), r2 = Math.max(ar.start.row, ar.end.row)
    const c1 = Math.min(ar.start.col, ar.end.col), c2 = Math.max(ar.start.col, ar.end.col)
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (!changes(r, c)) throw partOfArray(cell)
  }
}

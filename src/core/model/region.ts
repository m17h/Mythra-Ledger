/** The block of data around a cell. */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from './address'
import type { Sheet } from './sheet'
import type { Workbook } from './workbook'

export function cellIsEmpty(sheet: Sheet, row: number, col: number): boolean {
  const c = sheet.cells.peek(row * MAX_COLS + col)
  return !c || ((c.value === null || c.value === '') && c.formula === undefined)
}

/** Ctrl+A: select the current region (data block around active), or the whole sheet if already selected / empty. */
export function currentRegion(sheet: Sheet, at: CellAddress): RangeAddress | null {
  const scan = regionSteps(sheet, at)
  for (;;) {
    const next = scan.next()
    if (next.done) return next.value
  }
}

/** The same exact region search, with checkpoints even within long empty boundary lines. */
export function* regionSteps(sheet: Sheet, at: CellAddress): Generator<void, RangeAddress | null> {
  const has = (r: number, c: number) => r >= 0 && c >= 0 && r < MAX_ROWS && c < MAX_COLS && !cellIsEmpty(sheet, r, c)
  let r0 = at.row, r1 = at.row, c0 = at.col, c1 = at.col
  let any = has(at.row, at.col)
  for (let dr = -1; dr <= 1 && !any; dr++) for (let dc = -1; dc <= 1 && !any; dc++) if (has(at.row + dr, at.col + dc)) any = true
  if (!any) return null
  const used = sheet.usedRange()
  if (!used) return null
  const maxR = Math.min(MAX_ROWS - 1, used.end.row + 1)
  const maxC = Math.min(MAX_COLS - 1, used.end.col + 1)
  let visits = 0
  const filled = (_: number, c: { value: unknown; formula?: string }) => c.formula !== undefined || (c.value !== null && c.value !== '')
  // Row / column probes go through the cell store, which skips empty lines and chunks in O(1).
  function* rowHas(r: number): Generator<void, boolean> {
    if (r < used!.start.row || r > used!.end.row) return false
    if ((++visits & 127) === 0) yield
    return sheet.cells.someInRow(r, filled, Math.max(used!.start.col, c0 - 1), Math.min(used!.end.col, c1 + 1))
  }
  function* colHas(c: number): Generator<void, boolean> {
    // Do not scan 200k rows to prove a column outside the used area is empty.
    if (c < used!.start.col || c > used!.end.col) return false
    if ((++visits & 127) === 0) yield
    return sheet.cells.someInColumn(c, filled, Math.max(used!.start.row, r0 - 1), Math.min(used!.end.row, r1 + 1))
  }
  let grew = true
  while (grew) {
    grew = false
    while (r1 < maxR && (yield* rowHas(r1 + 1))) { r1++; grew = true }
    while (r0 > 0 && (yield* rowHas(r0 - 1))) { r0--; grew = true }
    while (c1 < maxC && (yield* colHas(c1 + 1))) { c1++; grew = true }
    while (c0 > 0 && (yield* colHas(c0 - 1))) { c0--; grew = true }
  }
  return { start: { row: r0, col: c0 }, end: { row: r1, col: c1 } }
}

/** Header detection for sort/filter: first row text while data below differs, or bold. */
export function guessHeader(wb: Workbook, sheet: Sheet, range: RangeAddress): boolean {
  if (range.end.row <= range.start.row) return false
  let textCount = 0
  let cols = 0
  let differs = false
  for (let c = range.start.col; c <= Math.min(range.end.col, range.start.col + 50); c++) {
    cols++
    const v = sheet.getValue(range.start.row, c)
    const below = sheet.getValue(range.start.row + 1, c)
    if (typeof v === 'string' && v !== '') textCount++
    if (typeof v === 'string' && typeof below !== 'string' && below !== null) differs = true
    if (wb.styles.get(sheet.styleIdAt(range.start.row, c)).font?.bold && !wb.styles.get(sheet.styleIdAt(range.start.row + 1, c)).font?.bold) differs = true
  }
  return textCount === cols && differs
}

/** Range to sort/filter: the selection if multi-cell, else the current region. */
export function dataRegionOf(sheet: Sheet, sel: { active: CellAddress; ranges: RangeAddress[] }): RangeAddress | null {
  const r = sel.ranges[sel.ranges.length - 1]
  if (r.start.row !== r.end.row || r.start.col !== r.end.col) {
    if ((r.start.row === 0 && r.end.row === MAX_ROWS - 1) || (r.start.col === 0 && r.end.col === MAX_COLS - 1)) return clipTo(r, sheet.usedRange())
    return r
  }
  return currentRegion(sheet, sel.active)
}

function clipTo(r: RangeAddress, used: RangeAddress | null): RangeAddress | null {
  if (!used) return null
  const start = { row: Math.max(r.start.row, used.start.row), col: Math.max(r.start.col, used.start.col) }, end = { row: Math.min(r.end.row, used.end.row), col: Math.min(r.end.col, used.end.col) }
  return start.row <= end.row && start.col <= end.col ? { start, end } : null
}

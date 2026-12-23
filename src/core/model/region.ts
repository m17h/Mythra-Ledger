/** The block of data around a cell. */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from './address'
import type { Sheet } from './sheet'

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

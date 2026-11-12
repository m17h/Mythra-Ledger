/**
 * Selection & keyboard-navigation math. Pure TS (no DOM) — unit tested.
 */
import { MAX_COLS, MAX_ROWS, normalizeRange, rangesIntersect, type CellAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { Selection } from '../state/doc'

export const single = (a: CellAddress): Selection => ({ active: a, ranges: [{ start: a, end: a }] })

export function clampAddr(a: CellAddress): CellAddress {
  return { row: Math.max(0, Math.min(MAX_ROWS - 1, a.row)), col: Math.max(0, Math.min(MAX_COLS - 1, a.col)) }
}

export const isWholeCols = (r: RangeAddress) => r.start.row === 0 && r.end.row === MAX_ROWS - 1
export const isWholeRows = (r: RangeAddress) => r.start.col === 0 && r.end.col === MAX_COLS - 1

/** Expand a range until it fully contains every merge it touches. */
export function expandForMerges(merges: RangeAddress[], range: RangeAddress): RangeAddress {
  let r = range
  let changed = true
  let guard = 0
  while (changed && guard++ < 50) {
    changed = false
    for (const m of merges) {
      if (!rangesIntersect(m, r)) continue
      const n = normalizeRange(
        { row: Math.min(r.start.row, m.start.row), col: Math.min(r.start.col, m.start.col) },
        { row: Math.max(r.end.row, m.end.row), col: Math.max(r.end.col, m.end.col) }
      )
      if (n.start.row !== r.start.row || n.start.col !== r.start.col || n.end.row !== r.end.row || n.end.col !== r.end.col) {
        r = n
        changed = true
      }
    }
  }
  return r
}

export function cellIsEmpty(sheet: Sheet, row: number, col: number): boolean {
  const c = sheet.cells.peek(row * MAX_COLS + col)
  return !c || ((c.value === null || c.value === '') && c.formula === undefined)
}

export interface AxisHidden {
  rowHidden(r: number): boolean
  colHidden(c: number): boolean
}

const noHidden: AxisHidden = { rowHidden: () => false, colHidden: () => false }

/**
 * Ctrl+Arrow: jump to the edge of the current data region.
 * - From a non-empty cell whose neighbour is non-empty: the last non-empty cell before a blank.
 * - Otherwise: the next non-empty cell, or the sheet edge.
 */
export function findDataEdge(sheet: Sheet, from: CellAddress, dRow: number, dCol: number, hidden: AxisHidden = noHidden): CellAddress {
  const maxR = MAX_ROWS - 1
  const maxC = MAX_COLS - 1
  const inBounds = (a: CellAddress) => a.row >= 0 && a.row <= maxR && a.col >= 0 && a.col <= maxC
  const next = (a: CellAddress): CellAddress | null => {
    let n = { row: a.row + dRow, col: a.col + dCol }
    while (inBounds(n) && (dRow ? hidden.rowHidden(n.row) : hidden.colHidden(n.col))) n = { row: n.row + dRow, col: n.col + dCol }
    return inBounds(n) ? n : null
  }
  const empty = (a: CellAddress) => cellIsEmpty(sheet, a.row, a.col)
  const first = next(from)
  if (!first) return from
  if (!empty(from) && !empty(first)) {
    let cur = first
    for (;;) {
      const n = next(cur)
      if (!n || empty(n)) return cur
      cur = n
    }
  }
  // search for the next non-empty cell. For sparse sheets, use the cell map instead of stepping a million times.
  const target = nextNonEmpty(sheet, from, dRow, dCol, hidden)
  if (target) return target
  // sheet edge
  if (dRow > 0) return { row: lastVisible(maxR, -1, hidden.rowHidden), col: from.col }
  if (dRow < 0) return { row: lastVisible(0, 1, hidden.rowHidden), col: from.col }
  if (dCol > 0) return { row: from.row, col: lastVisible(maxC, -1, hidden.colHidden) }
  return { row: from.row, col: lastVisible(0, 1, hidden.colHidden) }
}

function lastVisible(start: number, dir: 1 | -1, isHidden: (i: number) => boolean): number {
  let i = start
  let guard = 0
  while (isHidden(i) && guard++ < 100000) i += dir
  return i
}

function nextNonEmpty(sheet: Sheet, from: CellAddress, dRow: number, dCol: number, hidden: AxisHidden): CellAddress | null {
  // Walk the row/column directly when that is cheaper than scanning every stored cell
  // (Ctrl+Down on a 4M-cell sheet: a few lookups instead of a 4M-entry scan).
  const distance = dRow > 0 ? MAX_ROWS - 1 - from.row : dRow < 0 ? from.row : dCol > 0 ? MAX_COLS - 1 - from.col : from.col
  const used = sheet.usedRange()
  if (!used) return null
  const limit = dRow > 0 ? used.end.row - from.row : dRow < 0 ? from.row - used.start.row : dCol > 0 ? used.end.col - from.col : from.col - used.start.col
  if (Math.min(distance, limit) <= sheet.cells.size) {
    for (let i = 1; i <= limit; i++) {
      const row = from.row + dRow * i
      const col = from.col + dCol * i
      if (dRow !== 0 ? hidden.rowHidden(row) : hidden.colHidden(col)) continue
      const cell = sheet.cells.peek(row * MAX_COLS + col)
      if (cell && (cell.formula !== undefined || (cell.value !== null && cell.value !== ''))) return { row, col }
    }
    return null
  }
  let best: CellAddress | null = null
  for (const [key, cell] of sheet.cells) {
    if (cell.formula === undefined && (cell.value === null || cell.value === '')) continue
    const row = Math.floor(key / MAX_COLS)
    const col = key % MAX_COLS
    if (dRow !== 0) {
      if (col !== from.col || hidden.rowHidden(row)) continue
      if (dRow > 0 ? row > from.row && (!best || row < best.row) : row < from.row && (!best || row > best.row)) best = { row, col }
    } else {
      if (row !== from.row || hidden.colHidden(col)) continue
      if (dCol > 0 ? col > from.col && (!best || col < best.col) : col < from.col && (!best || col > best.col)) best = { row, col }
    }
  }
  return best
}

/** Move a single step skipping hidden rows/cols; clamps at sheet edges. */
export function stepAddr(from: CellAddress, dRow: number, dCol: number, hidden: AxisHidden = noHidden): CellAddress {
  let r = from.row
  let c = from.col
  if (dRow) {
    let n = r + dRow
    while (n >= 0 && n < MAX_ROWS && hidden.rowHidden(n)) n += dRow
    if (n >= 0 && n < MAX_ROWS) r = n
  }
  if (dCol) {
    let n = c + dCol
    while (n >= 0 && n < MAX_COLS && hidden.colHidden(n)) n += dCol
    if (n >= 0 && n < MAX_COLS) c = n
  }
  return { row: r, col: c }
}

/**
 * Move out of a merged cell: when stepping from inside a merge, jump past its far edge.
 */
export function stepOverMerge(merges: RangeAddress[], from: CellAddress, dRow: number, dCol: number, hidden: AxisHidden = noHidden): CellAddress {
  const m = merges.find((x) => from.row >= x.start.row && from.row <= x.end.row && from.col >= x.start.col && from.col <= x.end.col)
  let base = from
  if (m) {
    if (dRow > 0) base = { row: m.end.row, col: from.col }
    else if (dRow < 0) base = { row: m.start.row, col: from.col }
    else if (dCol > 0) base = { row: from.row, col: m.end.col }
    else if (dCol < 0) base = { row: from.row, col: m.start.col }
  }
  const n = stepAddr(base, dRow, dCol, hidden)
  const m2 = merges.find((x) => n.row >= x.start.row && n.row <= x.end.row && n.col >= x.start.col && n.col <= x.end.col)
  return m2 ? m2.start : n
}

/** Shift+Arrow: extend the last range, keeping the active cell as anchor. */
export function extendTo(sel: Selection, to: CellAddress, merges: RangeAddress[] = []): Selection {
  const ranges = sel.ranges.slice(0, -1)
  const r = expandForMerges(merges, normalizeRange(sel.active, clampAddr(to)))
  return { active: sel.active, ranges: [...ranges, r] }
}

/** The moving corner of the last range (the corner opposite the active cell). */
export function selectionFocus(sel: Selection): CellAddress {
  const r = sel.ranges[sel.ranges.length - 1]
  const a = sel.active
  return {
    row: a.row === r.start.row ? r.end.row : a.row === r.end.row ? r.start.row : r.end.row,
    col: a.col === r.start.col ? r.end.col : a.col === r.end.col ? r.start.col : r.end.col
  }
}

/**
 * Enter / Tab inside a multi-cell selection: move the active cell within the
 * selection (wrapping), without collapsing it. Returns null when the selection
 * is a single cell (caller should do a normal move).
 */
export function moveWithinSelection(sel: Selection, dir: 'down' | 'up' | 'right' | 'left', merges: RangeAddress[] = []): Selection | null {
  const total = sel.ranges.reduce((n, r) => n + (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1), 0)
  if (sel.ranges.length === 1 && total <= 1) return null
  if (sel.ranges.length === 1) {
    const m = merges.find((x) => x.start.row === sel.ranges[0].start.row && x.start.col === sel.ranges[0].start.col && x.end.row === sel.ranges[0].end.row && x.end.col === sel.ranges[0].end.col)
    if (m) return null
  }
  let ri = sel.ranges.length - 1
  for (let i = 0; i < sel.ranges.length; i++) {
    const r = sel.ranges[i]
    if (sel.active.row >= r.start.row && sel.active.row <= r.end.row && sel.active.col >= r.start.col && sel.active.col <= r.end.col) ri = i
  }
  const r = sel.ranges[ri]
  let { row, col } = sel.active
  const nextRange = (d: 1 | -1) => {
    const nri = (ri + d + sel.ranges.length) % sel.ranges.length
    const nr = sel.ranges[nri]
    return { nri, nr }
  }
  const vertical = dir === 'down' || dir === 'up'
  const fwd = dir === 'down' || dir === 'right'
  const skipMerged = (a: CellAddress) => {
    const m = merges.find((x) => a.row >= x.start.row && a.row <= x.end.row && a.col >= x.start.col && a.col <= x.end.col)
    return m && (m.start.row !== a.row || m.start.col !== a.col)
  }
  for (let guard = 0; guard < 10000; guard++) {
    if (vertical) {
      row += fwd ? 1 : -1
      if (row > r.end.row) { row = r.start.row; col++ }
      if (row < r.start.row) { row = r.end.row; col-- }
      if (col > r.end.col || col < r.start.col) {
        const { nri, nr } = nextRange(fwd ? 1 : -1)
        return { active: fwd ? nr.start : nr.end, ranges: rotateTo(sel.ranges, nri) }
      }
    } else {
      col += fwd ? 1 : -1
      if (col > r.end.col) { col = r.start.col; row++ }
      if (col < r.start.col) { col = r.end.col; row-- }
      if (row > r.end.row || row < r.start.row) {
        const { nri, nr } = nextRange(fwd ? 1 : -1)
        return { active: fwd ? nr.start : nr.end, ranges: rotateTo(sel.ranges, nri) }
      }
    }
    if (!skipMerged({ row, col })) break
  }
  return { active: { row, col }, ranges: sel.ranges }
}

function rotateTo(ranges: RangeAddress[], i: number): RangeAddress[] {
  // keep order but make range i last (the "current" one) — Excel keeps order; we only need active inside.
  if (i === ranges.length - 1) return ranges
  return [...ranges.slice(0, i), ...ranges.slice(i + 1), ranges[i]]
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
function* regionSteps(sheet: Sheet, at: CellAddress): Generator<void, RangeAddress | null> {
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

/** Large Ctrl+A searches yield within a frame, and abandon stale documents/selections. */
export async function currentRegionAsync(sheet: Sheet, at: CellAddress, cancelled: () => boolean): Promise<RangeAddress | null> {
  const scheduler = (globalThis as typeof globalThis & { scheduler?: { yield(): Promise<void> } }).scheduler
  const yieldTask = () => scheduler?.yield() ?? new Promise<void>(resolve => setTimeout(resolve, 0))
  // Let pending feedback paint before touching data.
  await yieldTask()
  const scan = regionSteps(sheet, at)
  while (!cancelled()) {
    const deadline = performance.now() + 0.75
    do {
      const next = scan.next()
      if (next.done) return next.value
    } while (performance.now() < deadline)
    await yieldTask()
  }
  return null
}

export function rangeCellCount(ranges: RangeAddress[]): number {
  return ranges.reduce((n, r) => n + (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1), 0)
}

/** Bounding box of selection ranges. */
export function boundingRange(ranges: RangeAddress[]): RangeAddress {
  let r0 = Infinity, c0 = Infinity, r1 = -1, c1 = -1
  for (const r of ranges) {
    r0 = Math.min(r0, r.start.row); c0 = Math.min(c0, r.start.col)
    r1 = Math.max(r1, r.end.row); c1 = Math.max(c1, r.end.col)
  }
  return { start: { row: r0, col: c0 }, end: { row: r1, col: c1 } }
}

/** Clip a (possibly whole row/col) range to the sheet's used area for iteration. */
export function clipToUsed(range: RangeAddress, used: RangeAddress | null): RangeAddress | null {
  if (!used) return null
  const r = {
    start: { row: Math.max(range.start.row, used.start.row), col: Math.max(range.start.col, used.start.col) },
    end: { row: Math.min(range.end.row, used.end.row), col: Math.min(range.end.col, used.end.col) }
  }
  return r.start.row <= r.end.row && r.start.col <= r.end.col ? r : null
}

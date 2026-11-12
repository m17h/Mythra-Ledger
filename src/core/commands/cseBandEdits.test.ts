import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import { parseRange, formatRange, type RangeAddress } from '../model/address'
import { createEngine } from '../engine'
import { applyOp, newSide } from '../__diff__/apply'
import { LIVE } from '../__diff__/impl'
import type { Op } from '../__diff__/ops'
import * as cmd from '.'

const R = (a: string) => parseRange(a)!
const REFUSED = "You can't change part of an array."

/** A1:B2 = 1 2 / 3 4; D5:E6 = {=A1:B2*10} as a legacy (CSE) array; G1 = SUM(D5:E6). */
function book() {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2], [3, 4]])
  const ar = R('D5:E6')
  wb.transact('Array formula', () => {
    for (let r = 4; r <= 5; r++) for (let c = 3; c <= 4; c++) wb.setCell(s.id, r, c, { value: null, formula: 'A1:B2*10', arrayRange: structuredClone(ar) })
  })
  cmd.setCellInput(wb, s.id, 0, 6, '=SUM(D5:E6)')
  return { wb, s }
}

/** Every cell of the sheet: formula, value, array range. */
function state(s: Sheet): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  for (const [k, c] of s.cells) {
    out[k] = { f: c.formula, v: c.value, ar: c.arrayRange ? formatRange(c.arrayRange) : undefined }
  }
  return out
}

/** The sheet holds exactly one array, at `at` (every member names it), with the 2x2 values. */
function arrayAt(s: Sheet, at: string, values = [10, 20, 30, 40]) {
  const want = R(at)
  const found: string[] = []
  for (const [k, c] of s.cells) if (c.arrayRange) found.push(`${k}:${formatRange(c.arrayRange)}`)
  const members: string[] = []
  const got: unknown[] = []
  for (let r = want.start.row; r <= want.end.row; r++)
    for (let c = want.start.col; c <= want.end.col; c++) {
      members.push(`${r * 16384 + c}:${at}`)
      got.push(s.getValue(r, c))
    }
  expect(found.sort()).toEqual(members.sort())
  expect(got).toEqual(values)
}

/** The engine's incremental state equals a rebuild from the stored data. */
function rebuildAgrees(wb: Workbook, s: Sheet) {
  const before = state(s)
  wb.engine!.rebuild()
  expect(state(s)).toEqual(before)
}

/** `fn` is refused with Excel's message and changes nothing (no undo step either). */
function refused(wb: Workbook, s: Sheet, fn: () => void) {
  const before = state(s)
  const label = wb.undoLabel
  expect(fn).toThrow(REFUSED)
  expect(state(s)).toEqual(before)
  expect(wb.undoLabel).toBe(label)
}

describe('legacy array ranges follow row / column inserts', () => {
  it('insert rows above the array moves it whole; undo / redo restore it exactly', () => {
    const { wb, s } = book()
    const before = state(s)
    cmd.insertRows(wb, s.id, 2, 2)
    arrayAt(s, 'D7:E8')
    expect(s.getCell(6, 3)?.formula).toBe('A1:B2*10')
    expect(s.getValue(0, 6)).toBe(100)
    rebuildAgrees(wb, s)
    const after = state(s)
    wb.undo()
    expect(state(s)).toEqual(before)
    arrayAt(s, 'D5:E6')
    wb.redo()
    expect(state(s)).toEqual(after)
    rebuildAgrees(wb, s)
  })

  it('insert above its precedents moves both', () => {
    const { wb, s } = book()
    cmd.insertRows(wb, s.id, 0, 1)
    arrayAt(s, 'D6:E7')
    expect(s.getCell(5, 3)?.formula).toBe('A2:B3*10')
    rebuildAgrees(wb, s)
  })

  it('insert at the top edge moves it; just below the bottom edge leaves it', () => {
    const { wb, s } = book()
    cmd.insertRows(wb, s.id, 4, 1)
    arrayAt(s, 'D6:E7')
    wb.undo()
    cmd.insertRows(wb, s.id, 6, 3)
    arrayAt(s, 'D5:E6')
    cmd.insertRows(wb, s.id, 20, 1)
    arrayAt(s, 'D5:E6')
    rebuildAgrees(wb, s)
  })

  it('insert strictly inside the array is refused before anything changes', () => {
    const { wb, s } = book()
    refused(wb, s, () => cmd.insertRows(wb, s.id, 5, 1))
    refused(wb, s, () => cmd.insertCols(wb, s.id, 4, 2))
    arrayAt(s, 'D5:E6')
  })

  it('columns: insert left / at the left edge moves it, right of it leaves it', () => {
    const { wb, s } = book()
    cmd.insertCols(wb, s.id, 2, 1)
    arrayAt(s, 'E5:F6')
    cmd.insertCols(wb, s.id, 4, 1)
    arrayAt(s, 'F5:G6')
    cmd.insertCols(wb, s.id, 7, 1)
    arrayAt(s, 'F5:G6')
    rebuildAgrees(wb, s)
    wb.undo()
    wb.undo()
    wb.undo()
    arrayAt(s, 'D5:E6')
    rebuildAgrees(wb, s)
  })
})

describe('legacy array ranges follow row / column deletes', () => {
  it('delete unrelated lines above / left moves it; below / right leaves it', () => {
    const { wb, s } = book()
    cmd.deleteRows(wb, s.id, 2, 2)
    arrayAt(s, 'D3:E4')
    cmd.deleteCols(wb, s.id, 2, 1)
    arrayAt(s, 'C3:D4')
    cmd.deleteRows(wb, s.id, 4, 3)
    cmd.deleteCols(wb, s.id, 6, 3)
    arrayAt(s, 'C3:D4')
    expect(s.getValue(0, 5)).toBe(100) // G1 moved to F1 with the column delete
    rebuildAgrees(wb, s)
    for (let i = 0; i < 4; i++) wb.undo()
    arrayAt(s, 'D5:E6')
    rebuildAgrees(wb, s)
  })

  it('delete covering part of the array is refused', () => {
    const { wb, s } = book()
    refused(wb, s, () => cmd.deleteRows(wb, s.id, 4, 1))
    refused(wb, s, () => cmd.deleteRows(wb, s.id, 5, 3))
    refused(wb, s, () => cmd.deleteRows(wb, s.id, 2, 3))
    refused(wb, s, () => cmd.deleteCols(wb, s.id, 4, 1))
    refused(wb, s, () => cmd.deleteCols(wb, s.id, 0, 4))
    arrayAt(s, 'D5:E6')
  })

  it('delete covering the whole array deletes it; undo brings it back exactly', () => {
    const { wb, s } = book()
    const before = state(s)
    cmd.deleteRows(wb, s.id, 3, 4)
    for (const [, c] of s.cells) expect(c.arrayRange).toBeUndefined()
    expect(s.getCell(0, 6)?.formula).toBe('SUM(#REF!)')
    wb.undo()
    expect(state(s)).toEqual(before)
    rebuildAgrees(wb, s)
    cmd.deleteCols(wb, s.id, 3, 2)
    for (const [, c] of s.cells) expect(c.arrayRange).toBeUndefined()
    wb.undo()
    expect(state(s)).toEqual(before)
    wb.redo()
    for (const [, c] of s.cells) expect(c.arrayRange).toBeUndefined()
  })

  it('a chain of band edits undoes and redoes exactly', () => {
    const { wb, s } = book()
    const states = [state(s)]
    cmd.insertRows(wb, s.id, 0, 1)
    states.push(state(s))
    cmd.insertCols(wb, s.id, 3, 2)
    states.push(state(s))
    cmd.deleteRows(wb, s.id, 3, 1)
    states.push(state(s))
    cmd.deleteCols(wb, s.id, 2, 1)
    states.push(state(s))
    arrayAt(s, 'E5:F6')
    for (let i = states.length - 2; i >= 0; i--) {
      wb.undo()
      expect(state(s)).toEqual(states[i])
    }
    for (let i = 1; i < states.length; i++) {
      wb.redo()
      expect(state(s)).toEqual(states[i])
    }
    rebuildAgrees(wb, s)
  })

  it('dragging whole rows that hold the array moves it; dragging rows into it is refused', () => {
    const { wb, s } = book()
    cmd.moveLines(wb, s.id, 'row', 4, 2, 0)
    arrayAt(s, 'D1:E2')
    rebuildAgrees(wb, s)
    wb.undo()
    arrayAt(s, 'D5:E6')
    refused(wb, s, () => cmd.moveLines(wb, s.id, 'row', 8, 1, 5))
  })
})

describe('contents edits next to a moved array', () => {
  it('after a valid delete, a paste over the whole (moved) array is accepted', () => {
    const { wb, s } = book()
    cmd.deleteRows(wb, s.id, 2, 1)
    arrayAt(s, 'D4:E5')
    cmd.setRangeInputs(wb, s.id, { row: 10, col: 0 }, [[7, 8], [9, 0]])
    cmd.pasteRange(wb, s.id, R('D4'), cmd.snapshotRange(wb, s.id, R('A11:B12')))
    expect(s.getValue(3, 3)).toBe(7)
    for (const [, c] of s.cells) expect(c.arrayRange).toBeUndefined()
    wb.undo()
    arrayAt(s, 'D4:E5')
    // still refused over part of it
    refused(wb, s, () => cmd.pasteRange(wb, s.id, R('D5'), cmd.snapshotRange(wb, s.id, R('A11:B12'))))
  })
})

describe('sorting over a legacy array', () => {
  /** A1:A4 = 4 3 2 1, B1:B2 = {=A1:A2} as an array. */
  function sortBook() {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[4], [3], [2], [1]])
    const ar = R('B1:B2')
    wb.transact('Array formula', () => {
      for (const r of [0, 1]) wb.setCell(s.id, r, 1, { value: null, formula: 'A1:A2', arrayRange: structuredClone(ar) })
    })
    return { wb, s }
  }

  it('a sort over part of an array is refused', () => {
    const { wb, s } = sortBook()
    refused(wb, s, () => cmd.sortRange(wb, s.id, R('A2:B4'), [{ col: 0 }]))
    refused(wb, s, () => cmd.sortRange(wb, s.id, R('B2:C3'), [{ col: 2 }]))
  })

  it('a sort that would move rows of a whole array is refused; one leaving them in place runs', () => {
    const { wb, s } = sortBook()
    refused(wb, s, () => cmd.sortRange(wb, s.id, R('A1:B4'), [{ col: 0 }]))
    // descending: already in order, nothing moves
    cmd.sortRange(wb, s.id, R('A1:B4'), [{ col: 0, descending: true }])
    expect(s.getCell(0, 1)?.arrayRange).toEqual(R('B1:B2'))
    // a sort of other columns of the same rows is fine
    cmd.sortRange(wb, s.id, R('A1:A4'), [{ col: 0 }])
    expect(s.getValue(0, 0)).toBe(1)
    expect(s.getCell(1, 1)?.arrayRange).toEqual(R('B1:B2'))
  })
})

describe('differential repros (live core)', () => {
  const run = (ops: Op[]) => {
    const side = newSide(LIVE)
    const outcomes = ops.map((op) => applyOp(side, op))
    return { wb: side.wb as unknown as Workbook, s: side.wb.sheets[0] as unknown as Sheet, outcomes }
  }
  const membersOf = (s: Sheet) => {
    const out: Record<string, string> = {}
    for (const [k, c] of s.cells) if (c.arrayRange) out[`${Math.floor(k / 16384)},${k % 16384}`] = formatRange(c.arrayRange as RangeAddress)
    return out
  }

  it('delete row above a column array, then line formats: the range moves with its cells', () => {
    const { wb, s, outcomes } = run([
      { k: 'cse', s: 0, a: [8, 5, 9, 5], f: 'F1:F2*2' },
      { k: 'del', s: 0, axis: 'row', at: 5, n: 1 },
      { k: 'lineFmt', s: 0, axis: 'col', i: 7, p: 0 },
      { k: 'restore', s: 0, a: [4, 7, 4, 7], how: 'clearFormats' }
    ] as Op[])
    expect(outcomes).toEqual(['ok', 'ok', 'ok', 'ok'])
    expect(membersOf(s)).toEqual({ '7,5': 'F8:F9', '8,5': 'F8:F9' })
    rebuildAgrees(wb, s)
  })

  it('delete / undo / delete then paste over part of the moved array: refused, as in Excel', () => {
    const { wb, s, outcomes } = run([
      { k: 'cse', s: 0, a: [12, 1, 13, 1], f: 'B1:B2*2' },
      { k: 'del', s: 0, axis: 'row', at: 9, n: 2 },
      { k: 'undo' },
      { k: 'del', s: 0, axis: 'row', at: 10, n: 2 },
      { k: 'copy', s: 0, a: [6, 4, 8, 5], ts: 0, d: [8, 1, 8, 1], mode: 'all' }
    ] as Op[])
    // B13:B14 moved to B11:B12; the 3x2 paste at B9 covers B9:C11, i.e. part of it.
    expect(membersOf(s)).toEqual({ '10,1': 'B11:B12', '11,1': 'B11:B12' })
    expect(outcomes).toEqual(['ok', 'ok', 'ok', 'ok', 'err: ' + REFUSED])
    rebuildAgrees(wb, s)
  })
})

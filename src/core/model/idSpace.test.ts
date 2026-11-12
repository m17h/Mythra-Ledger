import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { IdSpaceError, Order, PHYS_COLS, physKey } from './sheet'
import { MAX_COLS, MAX_ROWS } from './address'
import { createEngine } from '../engine'
import * as cmd from '../commands'

/** Burn column ids the way a long session would: delete everything right of column A, repeatedly. */
const burnCols = (wb: Workbook, sid: string, times: number, clear: boolean) => {
  for (let i = 0; i < times; i++) {
    cmd.deleteCols(wb, sid, 1, MAX_COLS - 1)
    if (clear) wb.clearHistory()
  }
}

describe('line id space', () => {
  it('Order refuses to issue ids past its capacity, without changing', () => {
    const o = new Order(10, 25)
    expect(o.canAllocate(15)).toBe(true)
    expect(o.canAllocate(16)).toBe(false)
    expect(() => o.allocate(16)).toThrow(IdSpaceError)
    expect(o.idLimit).toBe(10)
    expect(o.allocate(15).at(-1)).toBe(24)
    expect(() => o.allocate(1)).toThrow(IdSpaceError)
  })

  it('sheet orders are capped at the physical-key radix (cols) and the signed 32-bit limit (rows)', () => {
    const s = new Workbook().sheets[0]
    expect(s.cols.capacity).toBe(PHYS_COLS)
    expect(s.rows.capacity).toBe(2 ** 31 - 1)
    expect(s.rows.canAllocate(2 ** 31 - 1 - MAX_ROWS)).toBe(true)
    expect(s.rows.canAllocate(2 ** 31 - MAX_ROWS)).toBe(false)
  })

  it('with undo history, running out of column ids fails before mutating and keys never collide', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 1, 0, 'keep')
    wb.setComment(s.id, 0, 0, { author: 'a', text: 'A1' })
    burnCols(wb, s.id, 255, false)
    expect(s.cols.idLimit).toBeLessThanOrEqual(PHYS_COLS)
    const before = { limit: s.cols.idLimit, rev: s.cols.revision, label: wb.undoLabel }
    expect(() => cmd.deleteCols(wb, s.id, 1, MAX_COLS - 1)).toThrow(/identifiers/)
    expect(s.cols.idLimit).toBe(before.limit)
    expect(s.cols.revision).toBe(before.rev)
    expect(wb.undoLabel).toBe(before.label)
    // every id ever issued keeps a distinct physical key next to row 0's and row 1's
    expect(physKey(0, s.cols.idLimit - 1)).toBeLessThan(physKey(1, 0))
    wb.setComment(s.id, 0, 1, { author: 'b', text: 'B1' })
    wb.setComment(s.id, 1, 0, { author: 'c', text: 'A2' })
    expect(s.comments.get(0)?.text).toBe('A1')
    expect(s.comments.get(MAX_COLS)?.text).toBe('A2')
    expect(s.getValue(1, 0)).toBe('keep')
  })

  it('without history, the ids are compacted automatically and editing continues', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[5, '=A1*2']])
    wb.setComment(s.id, 0, 0, { author: 'a', text: 'A1' })
    wb.clearHistory()
    burnCols(wb, s.id, 300, true) // past the 2^22 radix several times over without compaction
    expect(s.cols.idLimit).toBeLessThanOrEqual(PHYS_COLS)
    expect(s.getValue(0, 0)).toBe(5)
    expect(s.getValue(0, 1)).toBe(null) // B was deleted
    cmd.setCellInput(wb, s.id, 0, 1, '=A1*3')
    expect(s.getValue(0, 1)).toBe(15)
    wb.setComment(s.id, 1, 0, { author: 'c', text: 'A2' })
    expect(s.comments.get(0)?.text).toBe('A1')
    expect(s.comments.get(MAX_COLS)?.text).toBe('A2')
  })

  it('band edits validate position and count before touching storage', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, MAX_ROWS - 1, 0, { value: 'last' })
    wb.clearHistory()
    expect(() => wb.insertBand(s.id, 'row', -1, 1)).toThrow(RangeError)
    expect(() => wb.deleteBand(s.id, 'col', 0.5, 1)).toThrow(RangeError)
    expect(() => wb.insertBand(s.id, 'row', 3, -2)).toThrow(RangeError)
    expect(() => wb.insertBand(s.id, 'row', 3, NaN)).toThrow(RangeError)
    expect(s.getValue(MAX_ROWS - 1, 0)).toBe('last')
    expect(s.rows.isIdentity).toBe(true)
    expect(wb.canUndo).toBe(false)
  })
})

import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'

describe('undo history bounded by bytes', () => {
  it('drops the oldest steps once the history is over budget, keeping the latest', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.maxHistoryBytes = 50_000
    for (let i = 0; i < 400; i++) cmd.setCellInput(wb, s.id, i, 0, String(i))
    expect(wb.historySize).toBeLessThanOrEqual(50_000)
    let steps = 0
    while (wb.undo()) steps++
    expect(steps).toBeGreaterThan(10)
    expect(steps).toBeLessThan(400)
    expect(s.getValue(399, 0)).toBe(null)
    expect(s.getValue(0, 0)).toBe(0) // the oldest edits are no longer undoable
  })

  it('counts big structural steps by what they hold and clears with the history', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let r = 0; r < 2000; r++) {
        wb.setCell(s.id, r, 0, { value: r })
        wb.setCell(s.id, r, 1, { value: null, formula: `A${r + 1}*2` })
      }
    })
    cmd.deleteRows(wb, s.id, 0, 1000)
    const afterDelete = wb.historySize
    expect(afterDelete).toBeGreaterThan(1000 * 2 * 60) // 2000 taken cells + ~1000 rewritten formulas
    wb.undo()
    expect(wb.historySize).toBe(afterDelete) // moved to redo, still held
    cmd.setCellInput(wb, s.id, 0, 3, 'x') // a new edit drops the redo branch
    expect(wb.historySize).toBeLessThan(afterDelete)
    wb.clearHistory()
    expect(wb.historySize).toBe(0)
  })
})

describe('compactIds', () => {
  it('renumbers ids densely and keeps every cell, size and note in place', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2], [3, 4], [5, 6]])
    cmd.setRowHeights(wb, s.id, 2, 2, 33)
    wb.setComment(s.id, 2, 1, { text: 'n' })
    cmd.insertRows(wb, s.id, 1, 2)
    cmd.deleteCols(wb, s.id, 0, 1)
    expect(s.rows.isIdentity).toBe(false)
    expect(() => wb.compactIds()).toThrow()
    wb.clearHistory()
    expect(wb.compactIds()).toBe(1)
    expect(s.rows.isIdentity && s.cols.isIdentity).toBe(true)
    expect([0, 3, 4].map((r) => s.getValue(r, 0))).toEqual([2, 4, 6])
    expect(s.rowHeight(4)).toBe(33)
    expect(s.comments.get(4 * 16384 + 0)?.text).toBe('n')
    expect(s.usedRange()).toEqual({ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } })
  })
})

describe('history bytes include payloads', () => {
  it('a million-character edit counts its text', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const big = 'x'.repeat(1_000_000)
    cmd.setCellInput(wb, s.id, 0, 0, big)
    expect(wb.historySize).toBeGreaterThan(2_000_000)
    cmd.setCellInput(wb, s.id, 0, 0, 'small') // keeps the big text as its "before"
    expect(wb.historySize).toBeGreaterThan(4_000_000)
    wb.maxHistoryBytes = 3_000_000
    cmd.setCellInput(wb, s.id, 1, 0, 'y')
    expect(wb.historySize).toBeLessThanOrEqual(3_000_000)
  })

  it('a deleted sheet counts what it holds', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    const other = cmd.addSheet(wb, 'Big')
    wb.withoutHistory(() => {
      for (let r = 0; r < 20_000; r++) {
        wb.setCell(other.id, r, 0, { value: `row ${r} ${'y'.repeat(40)}` })
        wb.setCell(other.id, r, 1, { value: null, formula: `LEN(A${r + 1})*2` })
      }
    })
    wb.clearHistory()
    cmd.deleteSheet(wb, other.id)
    expect(wb.historySize).toBeGreaterThan(20_000 * (48 + 90) + 20_000 * 64)
    expect(s.id).toBeDefined()
  })

  it('big sheet-property and comment payloads count', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setComment(s.id, 0, 0, { author: 'a', text: 'n'.repeat(500_000) })
    expect(wb.historySize).toBeGreaterThan(1_000_000)
    wb.clearHistory()
    const merges = Array.from({ length: 10_000 }, (_, i) => ({ start: { row: i * 2, col: 0 }, end: { row: i * 2 + 1, col: 1 } }))
    cmd.setSheetProps(wb, s.id, { merges })
    expect(wb.historySize).toBeGreaterThan(10_000 * 100)
  })
})

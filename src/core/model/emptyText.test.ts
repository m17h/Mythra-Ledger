import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { parseRange } from './address'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { findAll, replaceOne } from '../commands/findReplace'

const R = (a: string) => parseRange(a)!

function book() {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  wb.setCell(s.id, 0, 0, { value: '' }) // A1: empty text, as an xlsx can hold
  cmd.setCellInput(wb, s.id, 0, 1, '=ISBLANK(A1)')
  cmd.setCellInput(wb, s.id, 0, 2, '=COUNTA(A1:A3)')
  return { wb, s }
}

describe("an empty-text cell ('') is data", () => {
  it('survives set, undo and redo, and is not blank to formulas', () => {
    const { wb, s } = book()
    expect(s.getCell(0, 0)?.value).toBe('')
    expect(s.getValue(0, 1)).toBe(false)
    expect(s.getValue(0, 2)).toBe(1)
    cmd.setCellInput(wb, s.id, 0, 0, '5')
    wb.undo()
    expect(s.getCell(0, 0)?.value).toBe('')
    wb.redo()
    wb.undo()
    expect(s.cells.has(0)).toBe(true)
  })

  it('survives copy / paste, cut and sort', () => {
    const { wb, s } = book()
    cmd.pasteRange(wb, s.id, R('E1'), cmd.snapshotRange(wb, s.id, R('A1')))
    expect(s.getCell(0, 4)?.value).toBe('')
    cmd.pasteRange(wb, s.id, R('F1'), cmd.snapshotRange(wb, s.id, R('A1')), 'values')
    expect(s.getCell(0, 5)?.value).toBe('')
    cmd.moveRange(wb, s.id, R('E1'), s.id, { row: 4, col: 4 })
    expect(s.getCell(4, 4)?.value).toBe('')
    cmd.setRangeInputs(wb, s.id, { row: 1, col: 0 }, [['b'], ['a']])
    cmd.sortRange(wb, s.id, R('A1:A3'), [{ col: 0 }])
    expect(s.getCell(2, 0)?.value).toBe('') // blanks (and empty text) sort last
    expect(s.getValue(0, 0)).toBe('a')
    wb.undo()
    expect(s.getCell(0, 0)?.value).toBe('')
  })

  it('the clearing paths still clear', () => {
    const { wb, s } = book()
    cmd.setCellInput(wb, s.id, 0, 0, '') // committing an empty editor
    expect(s.cells.has(0)).toBe(false)
    wb.undo()
    cmd.clearRange(wb, s.id, R('A1'), 'contents') // Delete key
    expect(s.cells.has(0)).toBe(false)
    wb.undo()
    cmd.moveRange(wb, s.id, R('A1'), s.id, { row: 9, col: 0 }) // cut: the source is cleared
    expect(s.cells.has(0)).toBe(false)
    expect(s.getCell(9, 0)?.value).toBe('')
    cmd.pasteRange(wb, s.id, R('J10'), cmd.snapshotRange(wb, s.id, R('H8'))) // empty clipboard cell
    expect(s.cells.has(9 * 16384 + 9)).toBe(false)
    cmd.setRangeInputs(wb, s.id, { row: 20, col: 0 }, [['x', '']])
    expect(s.cells.has(20 * 16384 + 1)).toBe(false)
  })

  it('replacing all of an apostrophe-prefixed text with nothing clears the cell', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, "'007")
    const [m] = findAll(wb, '007', { scope: 'sheet', sheetId: s.id } as never)
    expect(replaceOne(wb, m, '007', '', {} as never)).toBe(true)
    expect(s.cells.has(0)).toBe(false)
  })
})

import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '.'

describe('moveLines (drag rows / columns)', () => {
  it('moves rows down and up with their contents, sizes and references, in one undo step', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1], [2], [3], [4], [5]])
    cmd.setCellInput(wb, s.id, 0, 2, '=A2*10')
    cmd.setRowHeights(wb, s.id, 1, 1, 40)
    cmd.moveLines(wb, s.id, 'row', 1, 1, 4) // row 2 lands before row 5
    expect([0, 1, 2, 3, 4].map((r) => s.getValue(r, 0))).toEqual([1, 3, 4, 2, 5])
    expect(s.rowHeight(3)).toBe(40)
    expect(s.getCell(0, 2)!.formula).toBe('A4*10')
    expect(s.getValue(0, 2)).toBe(20)
    expect(wb.undoLabel).toBe('Move rows')
    wb.undo()
    expect([0, 1, 2, 3, 4].map((r) => s.getValue(r, 0))).toEqual([1, 2, 3, 4, 5])
    expect(s.getCell(0, 2)!.formula).toBe('A2*10')
    cmd.moveLines(wb, s.id, 'row', 3, 2, 0) // rows 4-5 to the top
    expect([0, 1, 2, 3, 4].map((r) => s.getValue(r, 0))).toEqual([4, 5, 1, 2, 3])
    expect(s.getCell(2, 2)!.formula).toBe('A4*10')
  })
  it('moves columns', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a', 'b', 'c']])
    cmd.moveLines(wb, s.id, 'col', 0, 1, 3)
    expect([0, 1, 2].map((c) => s.getValue(0, c))).toEqual(['b', 'c', 'a'])
  })
})

/**
 * 3D references (Sheet1:Sheet2!B2) are positional on every sheet of their span (engine rule 10): a
 * row / column insert or delete on one of those sheets changes neither their text nor the cells they
 * name, so they must re-read whatever the cells hold afterwards. Regression (long differential tier,
 * seeds 106952, 104978, 108836): the band step only recalculated range groups meeting the edit's
 * seam, and a 3D point reference below / right of it kept its old value.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '.'
import * as cmd from '../commands'

function book() {
  const wb = new Workbook()
  createEngine(wb)
  cmd.addSheet(wb, 'Sheet2')
  return { wb, s: wb.sheets[0] }
}

describe('3D readers after a band edit on a sheet of their span', () => {
  it('delete a row above the referenced cell: the reader sees the cell moved up into B2', () => {
    const { wb, s } = book()
    cmd.setCellInput(wb, s.id, 1, 5, '=MAX(Sheet1:Sheet2!B2)')
    cmd.setCellInput(wb, s.id, 2, 1, '9')
    expect(s.getValue(1, 5)).toBe(0)
    cmd.deleteRows(wb, s.id, 0, 1)
    expect(s.getCell(0, 5)?.formula).toBe('MAX(Sheet1:Sheet2!B2)')
    expect(s.getValue(0, 5)).toBe(9)
    wb.undo()
    expect(s.getValue(1, 5)).toBe(0)
    wb.redo()
    expect(s.getValue(0, 5)).toBe(9)
  })
  it('delete the referenced column and columns before it: B2 is empty afterwards', () => {
    const { wb, s } = book()
    cmd.setCellInput(wb, s.id, 1, 1, '5')
    cmd.setCellInput(wb, s.id, 1, 7, '=MAX(Sheet1:Sheet2!B2)')
    expect(s.getValue(1, 7)).toBe(5)
    cmd.deleteCols(wb, s.id, 0, 3)
    expect(s.getValue(1, 4)).toBe(0)
    wb.undo()
    expect(s.getValue(1, 7)).toBe(5)
  })
  it('an insert before the referenced cell on the other sheet of the span', () => {
    const { wb, s } = book()
    const s2 = wb.sheets[1]
    cmd.setCellInput(wb, s2.id, 1, 1, '4')
    cmd.setCellInput(wb, s.id, 5, 5, '=SUM(Sheet1:Sheet2!B2)')
    expect(s.getValue(5, 5)).toBe(4)
    cmd.insertRows(wb, s2.id, 0, 1)
    expect(s.getValue(5, 5)).toBe(0)
  })
})

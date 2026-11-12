import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { MAX_COLS } from '../model/address'
import * as cmd from '.'

describe('Clear Formats inside formatted rows and columns', () => {
  it('makes the empty cells explicitly Normal for a normal-sized range', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const bold = wb.styles.intern({ font: { bold: true } })
    wb.setColStyle(s.id, 1, bold)
    cmd.clearRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 9, col: 2 } }, 'formats')
    expect(wb.styles.isExplicitDefault(s.styleIdAt(5, 1))).toBe(true)
    expect(s.styleIdAt(20, 1)).toBe(bold)
  })

  it('refuses a range too large to override cell by cell, before changing anything', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const bold = wb.styles.intern({ font: { bold: true } })
    wb.setRowStyle(s.id, 3, bold)
    for (let r = 10; r < 80; r++) wb.setRowStyle(s.id, r, bold)
    cmd.setCellInput(wb, s.id, 3, 0, 'x')
    wb.setCellStyleId(s.id, 3, 0, wb.styles.intern({ font: { italic: true } }))
    const label = wb.undoLabel
    const huge = { start: { row: 0, col: 0 }, end: { row: 100, col: MAX_COLS - 2 } } // not whole rows
    expect(() => cmd.clearRange(wb, s.id, huge, 'formats')).toThrow(/too large to clear formats/)
    expect(wb.undoLabel).toBe(label)
    expect(wb.styles.get(s.styleIdAt(3, 0)).font?.italic).toBe(true)
    // whole rows clear the row styles instead: no limit
    cmd.clearRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 100, col: MAX_COLS - 1 } }, 'formats')
    expect(s.styleIdAt(3, 5)).toBe(0)
  })
})

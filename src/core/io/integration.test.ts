import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { exportXlsx, importXlsx } from './xlsx'

describe('xlsx + engine integration', () => {
  it('round-trips dynamic array spills without #SPILL!', async () => {
    const wb = new Workbook(); createEngine(wb)
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, '=SEQUENCE(3)')
    cmd.setCellInput(wb, s.id, 0, 1, '=SUM(A1#)')
    expect(s.getValue(2, 0)).toBe(3)
    const bytes = await exportXlsx(wb)
    const wb2 = await importXlsx(bytes); if (!wb2.engine) createEngine(wb2)
    wb2.engine!.rebuild()
    const s2 = wb2.sheets[0]
    expect(s2.getValue(0, 0)).toBe(1)
    expect(s2.getValue(2, 0)).toBe(3)
    expect(s2.getValue(0, 1)).toBe(6)
  })
  it('round-trips filled formulas', async () => {
    const wb = new Workbook(); createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, '=A1*2'], [2, '=A2*2'], [3, '=A3*2']])
    const wb2 = await importXlsx(await exportXlsx(wb)); if (!wb2.engine) createEngine(wb2)
    wb2.engine!.rebuild()
    expect([0, 1, 2].map((r) => wb2.sheets[0].getValue(r, 1))).toEqual([2, 4, 6])
    expect(wb2.sheets[0].getCell(2, 1)?.formula).toBe('A3*2')
  })
})

import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '.'
import { keyToAddress } from '../model/address'

function build(withOracle: 'none' | 'all') {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const s2 = cmd.addSheet(wb, 'Two')
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2], [3, 4], [5, 6]])
  cmd.setCellInput(wb, s.id, 5, 0, '=SUM(A1:B2)')
  cmd.setCellInput(wb, s.id, 6, 0, '=A1*2')
  cmd.setCellInput(wb, s.id, 7, 0, '=D4')
  cmd.setCellInput(wb, s.id, 1, 1, '=A1+A3')
  cmd.setCellInput(wb, s2.id, 0, 0, "=Sheet1!A1+Sheet1!D4")
  if (withOracle === 'all') {
    const engine = wb.engine!
    // Oracle: every formula cell of the workbook (a superset of the true dependents).
    engine.formulaCellsReferencing = () => wb.sheets.map((sh) => ({ sheetId: sh.id, keys: [...sh.cells].filter(([, c]) => c.formula !== undefined).map(([k]) => k) }))
  }
  return wb
}

describe('cut/paste re-points only dependents when the engine can list them', () => {
  it('gives the same formulas as the full scan', () => {
    const results = (['none', 'all'] as const).map((mode) => {
      const wb = build(mode)
      cmd.moveRange(wb, wb.sheets[0].id, { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, wb.sheets[0].id, { row: 2, col: 3 })
      return wb.sheets.map((sh) => [...sh.cells].filter(([, c]) => c.formula !== undefined).map(([k, c]) => `${JSON.stringify(keyToAddress(k))}=${c.formula}`))
    })
    expect(results[1]).toEqual(results[0])
    expect(results[0][0]).toContain('{"row":5,"col":0}=SUM(D3:E4)')
  })
})

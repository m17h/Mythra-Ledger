import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { compileTranslator } from './translateFast'
import { fillDown, autoFill } from './fill'

const wb = new Workbook()
const engine = createEngine(wb)

const FORMULAS = [
  'A1+B1', 'Q12*2', 'SUM(A1:D1)', '$A$1+A1', 'A$1*$B2', 'SUM($A1:B$3)', 'IF(A1>0,"A1",B2)', 'a1+b1',
  'XFD1+A1048576', 'A1:B2', 'SUM(B5:A1)', 'LOG10(A1)', 'Sheet2!A1+A1', "'My Sheet'!B2", 'A:A', '1:1',
  'SUM(A1:A3)/COUNT(B1:B3)', '-A1%', 'A1&" & "&B1', 'INDEX($A$1:$C$9,ROW(A1),2)', 'R1C1', 'A1 + B1 ', 'TODAY()'
]
const SHIFTS = [[0, 0], [1, 0], [5, 3], [-1, 0], [0, -1], [-3, -2], [1_048_575, 0], [0, 16_383], [200_000, 7]]

describe('fast fill translation', () => {
  it('matches engine.translateFormula wherever it applies', () => {
    let compiled = 0
    for (const f of FORMULAS) {
      const t = compileTranslator(f)
      if (!t) continue
      compiled++
      for (const from of [{ row: 0, col: 0 }, { row: 10, col: 4 }]) {
        for (const [dr, dc] of SHIFTS) {
          const to = { row: from.row + dr, col: from.col + dc }
          if (to.row < 0 || to.col < 0) continue
          expect(t(dr, dc), `${f} ${dr},${dc}`).toBe(engine.translateFormula(f, from, to))
        }
      }
    }
    expect(compiled).toBeGreaterThan(10)
  })

  it('re-filling identical formulas is a no-op; changed ones are written', () => {
    const w = new Workbook()
    createEngine(w)
    const s = w.sheets[0]
    w.transact('seed', () => {
      for (let r = 0; r < 50; r++) {
        w.setCell(s.id, r, 0, { value: r })
        w.setCell(s.id, r, 1, { value: null, formula: `A${r + 1}*2` })
      }
      w.setCell(s.id, 20, 1, { value: null, formula: 'A1' })
    })
    fillDown(w, s.id, { start: { row: 0, col: 1 }, end: { row: 49, col: 1 } })
    expect(s.getCell(20, 1)!.formula).toBe('A21*2')
    expect(s.getValue(20, 1)).toBe(40)
    w.undo()
    expect(s.getCell(20, 1)!.formula).toBe('A1')
    const depth = w.undoLabel
    fillDown(w, s.id, { start: { row: 0, col: 1 }, end: { row: 19, col: 1 } })
    expect(w.undoLabel).toBe(depth) // nothing changed: no undo step
    autoFill(w, s.id, { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } }, { start: { row: 0, col: 1 }, end: { row: 5, col: 1 } })
    expect(s.getCell(5, 1)!.formula).toBe('A6*2')
  })
})

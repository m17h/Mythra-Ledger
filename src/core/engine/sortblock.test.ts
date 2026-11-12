import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from './index'
import * as cmd from '../commands'
import type { FormulaEngine } from './engine'

/** Values of every cell, by logical key. */
function values(wb: Workbook): Map<number, unknown> {
  const out = new Map<number, unknown>()
  for (const [k, c] of wb.sheets[0].cells) out.set(k, JSON.stringify([c.value, c.formula, c.spillParent]))
  return out
}

describe('sorting a large block (one BlockKeySet change)', () => {
  it('recalculates like a rebuild, with undo and redo', () => {
    const wb = new Workbook()
    const eng = createEngine(wb) as FormulaEngine
    const s = wb.sheets[0]
    const n = 3000
    wb.withoutHistory(() => {
      for (let r = 0; r < n; r++) {
        wb.setCell(s.id, r, 0, { value: (r * 37) % 101 })
        wb.setCell(s.id, r, 1, { value: r })
        wb.setCell(s.id, r, 2, { value: null, formula: `A${r + 1}*2+B${r + 1}` })
        wb.setCell(s.id, r, 3, { value: null, formula: r === 0 ? 'C1' : `D${r}+C${r + 1}` })
      }
      wb.setCell(s.id, n, 0, { value: null, formula: `SUM(D1:D${n})` })
      wb.setCell(s.id, n, 1, { value: null, formula: `SEQUENCE(2)` })
      wb.setCell(s.id, n + 3, 0, { value: null, formula: `MAX(C:C)` })
    })
    const check = () => {
      const live = values(wb)
      eng.rebuild()
      expect(values(wb)).toEqual(live)
    }
    cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: n - 1, col: 3 } }, [{ col: 0, descending: true }])
    check()
    wb.undo()
    check()
    wb.redo()
    check()
  })
})

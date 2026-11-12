import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { Sheet, type FormulaProvider } from './sheet'
import { createEngine } from '../engine'
import * as cmd from '../commands'

/** Every block whose revision did not move must snapshot exactly as before (what a save cache assumes). */
function cacheChecker(sheet: Sheet) {
  const seen = new Map<number, { rev: number; json: string }>()
  const blocks = () => {
    const b = sheet.usedRange()
    return b ? Math.floor(b.end.row / 4096) + 1 : 0
  }
  const take = () => {
    for (let b = 0; b < blocks(); b++) {
      const s = sheet.snapshotBlock(b)
      seen.set(b, { rev: s.revision, json: JSON.stringify([...s.keys, ...s.formulas, ...s.nums]) })
    }
  }
  /** Blocks a revision-keyed cache would reuse although their content changed. */
  const stale = (): number[] => {
    const out: number[] = []
    for (const [b, prev] of seen) {
      if (sheet.blockRevision(b) !== prev.rev) continue
      const s = sheet.snapshotBlock(b)
      if (JSON.stringify([...s.keys, ...s.formulas, ...s.nums]) !== prev.json) out.push(b)
    }
    return out
  }
  return { take, stale }
}

describe('block revisions follow formula text', () => {
  it('adjustFormulasInPlace and its undo/redo move the band revision', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, 5000, 1, { value: null, formula: 'A1+1' })
    const c = cacheChecker(s)
    c.take()
    wb.adjustFormulasInPlace(s.id, [5000 * 16384 + 1], ['A2+1'])
    expect(c.stale()).toEqual([])
    c.take()
    wb.undo()
    expect(s.getCell(5000, 1)?.formula).toBe('A1+1')
    expect(c.stale()).toEqual([])
    c.take()
    wb.redo()
    expect(c.stale()).toEqual([])
  })

  it('cross-sheet references rewritten by an insert on another sheet (engine-owned text), and undo', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s1 = wb.sheets[0]
    const s2 = cmd.addSheet(wb, 'Data')
    cmd.setCellInput(wb, s2.id, 4, 0, '7')
    cmd.setCellInput(wb, s1.id, 9000, 2, '=Data!A5*2')
    const c = cacheChecker(s1)
    c.take()
    cmd.insertRows(wb, s2.id, 0, 3)
    expect(s1.getCell(9000, 2)?.formula).toBe('Data!A8*2')
    expect(c.stale()).toEqual([])
    c.take()
    wb.undo()
    expect(s1.getCell(9000, 2)?.formula).toBe('Data!A5*2')
    expect(c.stale()).toEqual([])
    c.take()
    cmd.renameSheet(wb, s2.id, 'Input')
    expect(s1.getCell(9000, 2)?.formula).toBe('Input!A5*2')
    expect(c.stale()).toEqual([])
  })

  it('a provider-only text refresh (no write) moves the revision of blocks holding formulas only', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, 10, 0, { value: null, formula: 'X1' })
    wb.setCell(s.id, 9000, 0, { value: 3 })
    let epoch = 0
    const p: FormulaProvider = { revision: () => epoch, text: (_s, _k, raw) => (raw ?? '').replace(/\d+$/, String(epoch + 1)) }
    wb.setFormulaProvider(p)
    const c = cacheChecker(s)
    c.take()
    const plainRev = s.blockRevision(2)
    epoch++
    expect(c.stale()).toEqual([])
    expect(s.getCell(10, 0)?.formula).toBe('X2')
    expect(s.blockRevision(2)).toBe(plainRev) // no formulas there: still reusable
  })

  it('replacing the provider forgets the old stamps', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setFormulaProvider({ revision: () => 5, text: () => 'OLD()' })
    wb.setCell(s.id, 0, 0, { value: null, formula: 'A()' }) // stamped at 5
    expect(s.getCell(0, 0)?.formula).toBe('A()')
    const calls: number[] = []
    wb.setFormulaProvider({ revision: () => 5, text: (_s, _k, raw, stamp) => (calls.push(stamp ?? -2), `NEW(${raw})`) })
    expect(s.cells.peek(0)?.formula).toBe('NEW(A())')
    expect(calls).toEqual([-1])
  })
})

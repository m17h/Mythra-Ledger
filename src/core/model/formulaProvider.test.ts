import { describe, expect, it } from 'vitest'
import { Workbook, type WorkbookEngine } from './workbook'
import type { FormulaProvider, Sheet } from './sheet'
import { cellKey } from './address'
import * as cmd from '../commands'

/** A provider that renders formula text from its own map (stands in for engine templates). */
function fakeProvider() {
  let rev = 0
  const texts = new Map<number, string>()
  const calls = { text: 0, many: 0 }
  const p: FormulaProvider = {
    revision: () => rev,
    text: (_s: Sheet, key) => (calls.text++, texts.get(key)),
    textMany: (_s: Sheet, keys) => {
      calls.many++
      const out = new Map<number, string>()
      for (const k of keys) if (texts.has(k)) out.set(k, texts.get(k)!)
      return out
    }
  }
  return { p, texts, calls, bump: () => rev++ }
}

describe('formula provider (engine-owned formula text)', () => {
  it('re-reads text only when the revision moved; writes are current', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, 0, 0, { value: null, formula: 'B1+1' })
    const f = fakeProvider()
    wb.setFormulaProvider(f.p)
    f.texts.set(cellKey(0, 0), 'B1+1')
    expect(s.getCell(0, 0)!.formula).toBe('B1+1') // stamp was never set: asks once
    const asked = f.calls.text
    expect(s.getCell(0, 0)!.formula).toBe('B1+1')
    expect(f.calls.text).toBe(asked) // same revision: one comparison, no call
    f.texts.set(cellKey(0, 0), 'B2+1')
    f.bump()
    expect(s.getCell(0, 0)!.formula).toBe('B2+1')
    expect([...s.cells.values()][0].formula).toBe('B2+1')
    // a write stores text that is current for this revision
    wb.setCell(s.id, 1, 0, { value: null, formula: 'C9' })
    const before = f.calls.text
    expect(s.cells.peek(cellKey(1, 0))!.formula).toBe('C9')
    expect(f.calls.text).toBe(before)
  })

  it('snapshotBlock batches through textMany', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    for (let r = 0; r < 50; r++) wb.setCell(s.id, r, 0, { value: null, formula: `A${r + 2}` })
    const f = fakeProvider()
    wb.setFormulaProvider(f.p)
    for (let r = 0; r < 50; r++) f.texts.set(cellKey(r, 0), `Z${r}`)
    f.bump()
    const snap = s.snapshotBlock(0)
    expect(snap.formulas[49]).toBe('Z49')
    expect(f.calls.many).toBe(1)
    expect(f.calls.text).toBe(0)
  })

  it('structural undo needs no formula text when the engine owns it', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const f = fakeProvider()
    // Minimal engine: claims cell formulas, so commands record no text rewrite.
    wb.engine = { onChange() {}, rebuild() {}, recalculate() {}, adjustFormula: (t) => t, translateFormula: (t) => t, evaluate: () => null, validate: () => null, adjustCellFormulas: () => true } as WorkbookEngine
    wb.setFormulaProvider(f.p)
    wb.setCell(s.id, 5, 0, { value: null, formula: 'A1' })
    let rewrites = 0
    const orig = wb.adjustFormulasInPlace.bind(wb)
    wb.adjustFormulasInPlace = (id, keys, ...rest) => ((rewrites += keys.length), orig(id, keys, ...rest))
    cmd.insertRows(wb, s.id, 0, 1)
    wb.undo()
    wb.redo()
    expect(rewrites).toBe(0)
    f.texts.set(cellKey(6, 0), 'A2')
    f.bump()
    expect(s.getCell(6, 0)!.formula).toBe('A2')
  })

  it('without a provider nothing changes', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, 0, 0, { value: null, formula: 'X1' })
    wb.setFormulaProvider(null)
    expect(s.getCell(0, 0)!.formula).toBe('X1')
    const added = cmd.addSheet(wb, 'S2')
    const f = fakeProvider()
    wb.setFormulaProvider(f.p)
    expect(added.cells.formulaProvider).toBe(f.p)
  })
})

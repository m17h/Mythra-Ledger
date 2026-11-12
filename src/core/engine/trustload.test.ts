/** Trusting a loaded file's cached values: no full recalculation on open. */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, getEngine, setLoadHint } from '.'

/** A workbook as an importer leaves it: formulas with cached values (deliberately "wrong" here). */
function loaded(): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    wb.setCell(s.id, 0, 0, { value: 1 })
    wb.setCell(s.id, 0, 1, { value: 999, formula: 'A1*2' }) // cached (stale on purpose)
    wb.setCell(s.id, 0, 2, { value: 1000, formula: 'B1+1' })
    wb.setCell(s.id, 1, 0, { value: null, formula: 'A1+10' }) // no cached value
    wb.setCell(s.id, 1, 1, { value: 5, formula: 'A2*3' }) // depends on a missing value
    wb.setCell(s.id, 2, 0, { value: 0.5, formula: 'RAND()*0+7' }) // volatile
    // a cached dynamic-array spill: D1 = SEQUENCE(3) with its values
    wb.setCell(s.id, 0, 3, { value: 1, formula: 'SEQUENCE(C5)' })
    wb.setCell(s.id, 1, 3, { value: 2 })
    wb.setCell(s.id, 2, 3, { value: 3 })
    s.getCell(1, 3)!.spillParent = { row: 0, col: 3 }
    s.getCell(2, 3)!.spillParent = { row: 0, col: 3 }
    wb.setCell(s.id, 4, 2, { value: 3 })
  })
  return wb
}

describe('trusted load', () => {
  it('keeps cached values, recalculates volatile and missing ones (and their dependents)', () => {
    const wb = loaded()
    setLoadHint(wb, { trustCachedValues: true })
    const eng = createEngine(wb)
    const s = wb.sheets[0]
    expect(s.getValue(0, 1)).toBe(999)
    expect(s.getValue(0, 2)).toBe(1000)
    expect(s.getValue(1, 0)).toBe(11)
    expect(s.getValue(1, 1)).toBe(33)
    expect(s.getValue(2, 0)).toBe(7)
    expect(s.getValue(2, 3)).toBe(3)
    expect(eng.getSpillRange(s.id, 0, 3)).toEqual({ start: { row: 0, col: 3 }, end: { row: 2, col: 3 } })
    expect(eng.evaluations).toBeLessThanOrEqual(3)
    // edits recalculate normally from there
    cmd.setCellInput(wb, s.id, 0, 0, '2')
    expect(s.getValue(0, 1)).toBe(4)
    expect(s.getValue(0, 2)).toBe(5)
    // the adopted spill shrinks correctly
    cmd.setCellInput(wb, s.id, 4, 2, '2')
    expect(s.getValue(1, 3)).toBe(2)
    expect(s.getCell(2, 3)).toBeUndefined()
  })

  it('without the hint everything is recalculated', () => {
    const wb = loaded()
    createEngine(wb)
    expect(wb.sheets[0].getValue(0, 1)).toBe(2)
    expect(getEngine(wb)!.evaluations).toBeGreaterThanOrEqual(6)
  })

  it('the hint is used once', () => {
    const wb = loaded()
    setLoadHint(wb, { trustCachedValues: true })
    createEngine(wb)
    expect(wb.sheets[0].getValue(0, 1)).toBe(999)
    getEngine(wb)!.rebuild()
    expect(wb.sheets[0].getValue(0, 1)).toBe(2)
  })
})

describe('load hints on an attached engine', () => {
  it('rebuild() consumes a pending hint (once); internal rebuilds and later rebuilds do not see it', () => {
    const wb = loaded()
    const eng = createEngine(wb, {})
    const s = wb.sheets[0]
    expect(s.getValue(0, 1)).toBe(2) // no hint: recalculated
    s.getCell(0, 1)!.value = 999 // as a re-import would leave it
    setLoadHint(wb, { trustCachedValues: true })
    eng.rebuild()
    expect(s.getValue(0, 1)).toBe(999) // trusted
    // consumed: the next rebuild recalculates
    eng.rebuild()
    expect(s.getValue(0, 1)).toBe(2)
  })

  it('explicit rebuild options win over the hint, which is consumed either way', () => {
    const wb = loaded()
    const eng = createEngine(wb, {})
    const s = wb.sheets[0]
    s.getCell(0, 1)!.value = 999
    setLoadHint(wb, { trustCachedValues: true })
    eng.rebuild({ trustCachedValues: false })
    expect(s.getValue(0, 1)).toBe(2)
    s.getCell(0, 1)!.value = 999
    eng.rebuild({ trustCachedValues: true })
    expect(s.getValue(0, 1)).toBe(999)
    eng.rebuild()
    expect(s.getValue(0, 1)).toBe(2)
  })

  it('a cooperative hint makes rebuild() build in slices (whenReady), and rebuildAsync() takes the hint too', async () => {
    const wb = loaded()
    const eng = createEngine(wb, {})
    const s = wb.sheets[0]
    s.getCell(0, 1)!.value = 999
    const phases: string[] = []
    setLoadHint(wb, { trustCachedValues: true, cooperative: true, onProgress: (p) => phases.push(p.phase) })
    eng.rebuild()
    expect(eng.buildState).toBe('building')
    await eng.whenReady
    expect(eng.buildState).toBe('ready')
    expect(phases.at(-1)).toBe('done')
    expect(s.getValue(0, 1)).toBe(999)
    s.getCell(0, 1)!.value = 999
    setLoadHint(wb, { trustCachedValues: true })
    await eng.rebuildAsync()
    expect(s.getValue(0, 1)).toBe(999)
  })
})

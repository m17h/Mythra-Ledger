/**
 * Volatile formulas (OFFSET, INDIRECT, RAND, NOW, ...) are recalculated on every change, but their
 * dependents only when their result changes (Excel, v1). Safety-net seed 72: a 4,098-row running
 * total reading an OFFSET formula used to recalculate entirely on every unrelated edit.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
import { createEngine } from '.'
import { seeded } from './testutil'

describe('volatile formulas propagate only changes', () => {
  it('an unchanged OFFSET result does not recalculate its 4,098 readers', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const eng = createEngine(wb)
    cmd.setCellInput(wb, s.id, 0, 1, '=SUM($A$1:A1)')
    fillDown(wb, s.id, { start: { row: 0, col: 1 }, end: { row: 4097, col: 1 } })
    cmd.setCellInput(wb, s.id, 0, 0, '=SUM(OFFSET(C$5,0,0,3,2))')
    const e0 = eng.evaluations
    cmd.setCellInput(wb, s.id, 10, 7, '1')
    expect(eng.evaluations - e0).toBeLessThanOrEqual(2)
    // a change of its result still reaches every reader
    cmd.setCellInput(wb, s.id, 5, 2, '5')
    expect(s.getValue(0, 0)).toBe(5)
    expect(s.getValue(4097, 1)).toBe(5)
    cmd.setCellInput(wb, s.id, 6, 3, '2')
    expect(s.getValue(4097, 1)).toBe(7)
  })

  it('a changing volatile result (RAND, NOW) still updates its readers, spills included', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    let t = 45000
    createEngine(wb, { now: () => t, random: seeded(3) })
    cmd.setCellInput(wb, s.id, 0, 0, '=RAND()')
    cmd.setCellInput(wb, s.id, 0, 1, '=A1*2')
    cmd.setCellInput(wb, s.id, 1, 0, '=NOW()+SEQUENCE(2)')
    cmd.setCellInput(wb, s.id, 1, 1, '=A3+1')
    const before = s.getValue(0, 1)
    t = 45001
    cmd.setCellInput(wb, s.id, 9, 9, 'x')
    expect(s.getValue(0, 1)).not.toBe(before)
    expect(s.getValue(0, 1)).toBe((s.getValue(0, 0) as number) * 2)
    expect(s.getValue(2, 0)).toBe(45003)
    expect(s.getValue(1, 1)).toBe(45004)
  })
})

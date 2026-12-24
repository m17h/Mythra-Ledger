/**
 * Engine semantics 2, 5, 6 and 9 for self-feeding spills and cycles through computed references
 * (Safety-net triage, fast tier): the stored state is a fixpoint, the same after a rebuild, and
 * independent of history.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, type FormulaEngine } from '.'

function setup(): { wb: Workbook; eng: FormulaEngine; id: string } {
  const wb = new Workbook()
  const eng = createEngine(wb, { now: () => 45000.5 })
  return { wb, eng, id: wb.sheets[0].id }
}

const a1 = (r: number, c: number) => String.fromCharCode(65 + c) + (r + 1)

/** Values, spills and circular flags of the first sheet (row-major), as text. */
function state(wb: Workbook, eng: FormulaEngine): string {
  const s = wb.sheets[0]
  const out: string[] = []
  for (const [k, c] of s.cells) {
    const r = Math.floor(k / 16384)
    out.push(`${a1(r, k - r * 16384)}=${JSON.stringify(c.value)}${c.spillParent ? '^' : ''}`)
  }
  const circ = eng
    .getCircularReferences()
    .map((x) => a1(x.row, x.col))
    .sort()
  return out.join(' ') + ' | circular ' + circ.join(',')
}

describe('a spill into its own open-ended precedent is circular (rules 2 and 5)', () => {
  it('B7 =SORT(D:F): 0, no spill, flagged; a rebuild agrees', () => {
    const { wb, eng, id } = setup()
    cmd.setCellInput(wb, id, 6, 1, '=SORT(D:F)')
    const s = wb.sheets[0]
    expect(s.getValue(6, 1)).toBe(0)
    expect(s.getCell(6, 2)).toBeUndefined()
    expect(s.getCell(6, 3)).toBeUndefined()
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col))).toEqual(['B7'])
    const before = state(wb, eng)
    eng.rebuild()
    expect(state(wb, eng)).toBe(before)
  })

  it('A12 =TRANSPOSE(B:B) with B3 used: its spill row would cross B:B', () => {
    const { wb, eng, id } = setup()
    cmd.setCellInput(wb, id, 11, 0, '=TRANSPOSE(B:B)')
    cmd.setCellInput(wb, id, 2, 1, '=1/0')
    const s = wb.sheets[0]
    expect(s.getValue(11, 0)).toBe(0)
    expect(s.getCell(11, 1)).toBeUndefined()
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col))).toEqual(['A12'])
    const before = state(wb, eng)
    eng.rebuild()
    expect(state(wb, eng)).toBe(before)
  })

  it('a spill beside its open-ended precedent still spills, and explicit ranges keep the reads rule', () => {
    const { wb, id } = setup()
    cmd.setRangeInputs(wb, id, { row: 0, col: 3 }, [['3'], ['1'], ['2']])
    cmd.setCellInput(wb, id, 0, 0, '=SORT(D:D)')
    const s = wb.sheets[0]
    expect([s.getValue(0, 0), s.getValue(1, 0), s.getValue(2, 0)]).toEqual([1, 2, 3])
    // rule 5's own example: =INDEX(A5:B9,1,0) in A9 reads only row 5 and spills normally
    cmd.setRangeInputs(wb, id, { row: 4, col: 0 }, [['7', '8']])
    cmd.setCellInput(wb, id, 8, 0, '=INDEX(A5:B9,1,0)')
    expect([s.getValue(8, 0), s.getValue(8, 1)]).toEqual([7, 8])
  })
})

describe('cycles through computed references (rules 6 and 9)', () => {
  it('seed 1191: both formulas of a cycle through OFFSET are 0 and flagged, in either entry order', () => {
    const d6 = '=SUM(OFFSET($E7,0,0,2,3))'
    const g8 = '=INDEX(G:H,MATCH(ROW(),Sheet1!D:D,0))'
    const results: string[] = []
    for (const order of [0, 1]) {
      const { wb, eng, id } = setup()
      if (order === 0) {
        cmd.setCellInput(wb, id, 5, 3, d6)
        cmd.setCellInput(wb, id, 7, 6, g8)
      } else {
        cmd.setCellInput(wb, id, 7, 6, g8)
        cmd.setCellInput(wb, id, 5, 3, d6)
      }
      const s = wb.sheets[0]
      expect(s.getValue(5, 3)).toBe(0)
      expect(s.getValue(7, 6)).toBe(0)
      expect(eng.getCircularReferences().map((x) => a1(x.row, x.col)).sort()).toEqual(['D6', 'G8'])
      const st = state(wb, eng)
      eng.rebuild()
      expect(state(wb, eng)).toBe(st)
      results.push(st)
    }
    expect(results[0]).toBe(results[1])
  })

  it('a formula outside the cycle that reads a member sees its 0 and is not flagged', () => {
    const { wb, eng, id } = setup()
    cmd.setCellInput(wb, id, 5, 3, '=SUM(OFFSET($E7,0,0,2,3))')
    cmd.setCellInput(wb, id, 7, 6, '=MATCH(ROW(),Sheet1!D:D,0)')
    cmd.setCellInput(wb, id, 0, 9, '=D6+1')
    expect(wb.sheets[0].getValue(0, 9)).toBe(1)
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col)).sort()).toEqual(['D6', 'G8'])
  })

  it('seed 348: a SUM over its own cell through OFFSET is 0 and flagged, whatever the history', () => {
    const run = (extra: boolean): string => {
      const { wb, eng, id } = setup()
      cmd.setCellInput(wb, id, 1, 4, '=SUM(OFFSET($C$2,0,0,3,3))')
      cmd.setCellInput(wb, id, 2, 2, '11')
      cmd.setCellInput(wb, id, 3, 2, '2')
      if (extra) for (let i = 0; i < 3; i++) eng.recalculate()
      cmd.moveRange(wb, id, { start: { row: 4, col: 4 }, end: { row: 4, col: 5 } }, id, { row: 0, col: 4 })
      cmd.mergeCells(wb, id, { start: { row: 2, col: 2 }, end: { row: 3, col: 4 } })
      const s = wb.sheets[0]
      expect(s.getValue(1, 4)).toBe(0)
      expect(eng.getCircularReferences().map((x) => a1(x.row, x.col))).toContain('E2')
      const st = state(wb, eng)
      eng.rebuild()
      expect(state(wb, eng)).toBe(st)
      return st
    }
    expect(run(true)).toBe(run(false))
  })
})

describe('a cycle through an actual spill (rule 8)', () => {
  /** Seed 653: B13 =3.22/SORT(7:9) reads E9, and E9 reads F14:G14 inside B13's spill. */
  function seed653(): { wb: Workbook; eng: FormulaEngine } {
    const { wb, eng, id } = setup()
    cmd.setCellInput(wb, id, 11, 1, '=3.22/SORT(7:8)')
    cmd.setCellInput(wb, id, 8, 4, '=OFFSET(C$10,3,0,1,2)')
    cmd.setCellInput(wb, id, 9, 5, '=SUMPRODUCT(G$13:H$13,$D$2:G5)')
    cmd.insertRows(wb, id, 7, 1)
    cmd.setCellInput(wb, id, 0, 6, '=SUM($B:$D,1/0)')
    const clip = cmd.snapshotRange(wb, id, { start: { row: 8, col: 4 }, end: { row: 10, col: 5 } })
    cmd.pasteRange(wb, id, { start: { row: 6, col: 3 }, end: { row: 6, col: 3 } }, clip, 'all', false)
    return { wb, eng }
  }

  it('seed 653: the anchor and its reader are 0 and flagged, no spill, and a rebuild agrees', () => {
    const { wb, eng } = seed653()
    const s = wb.sheets[0]
    expect(s.getValue(12, 1)).toBe(0) // B13
    expect(eng.getSpillRange(wb.sheets[0].id, 12, 1)).toBeNull()
    expect(s.getCell(13, 2)).toBeUndefined() // C14: no spill
    expect(s.getValue(8, 4)).toBe(0) // E9
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col)).sort()).toEqual(['B13', 'E9'])
    // E10 =OFFSET(C$11,3,0,1,2) reads C14:D14: blank, as the anchor does not spill
    expect([s.getValue(9, 4), s.getValue(9, 5)]).toEqual([0, 0])
    const st = state(wb, eng)
    eng.rebuild()
    expect(state(wb, eng)).toBe(st)
    // stable under further recalculation (the members are evaluated together every time)
    eng.recalculate()
    expect(state(wb, eng)).toBe(st)
  })

  it('a recalculation upstream of the anchor keeps it circular; breaking the cycle lets it spill', () => {
    const { wb, eng, id } = setup()
    // B10 =SORT(4:5) would spill B10:D11 over rows 4:5; B4 (in row 4) reads C11, inside that spill
    cmd.setCellInput(wb, id, 3, 0, '1')
    cmd.setCellInput(wb, id, 4, 0, '2')
    cmd.setCellInput(wb, id, 9, 1, '=SORT(4:5)')
    // a volatile computed reference among the anchor's inputs re-runs it on every round
    cmd.setCellInput(wb, id, 4, 2, '=OFFSET($A$1,0,0)')
    // and one reading the would-be spill computes the anchor on demand, out of order
    cmd.setCellInput(wb, id, 0, 5, '=SUM(OFFSET($C$10,0,0,2,1))')
    cmd.setCellInput(wb, id, 3, 1, '=C11+1')
    const s = wb.sheets[0]
    expect(s.getValue(9, 1)).toBe(0)
    expect(s.getValue(0, 5)).toBe(0) // F1: reads C10:C11, blank
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col)).sort()).toEqual(['B10', 'B4'])
    const st = state(wb, eng)
    // an edit feeding the anchor (A5) recalculates it: still on the cycle
    cmd.setCellInput(wb, id, 4, 0, '5')
    expect(s.getValue(9, 1)).toBe(0)
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col)).sort()).toEqual(['B10', 'B4'])
    cmd.setCellInput(wb, id, 4, 0, '2')
    expect(state(wb, eng)).toBe(st)
    eng.rebuild()
    expect(state(wb, eng)).toBe(st)
    // the reader no longer reads the would-be spill: the anchor spills again
    cmd.setCellInput(wb, id, 3, 1, '7')
    expect(eng.getCircularReferences()).toEqual([])
    expect(eng.getSpillRange(id, 9, 1)).not.toBeNull()
    expect(s.getValue(9, 1)).toBe(1)
    const st2 = state(wb, eng)
    eng.rebuild()
    expect(state(wb, eng)).toBe(st2)
  })

  it('seed 604: readers of the would-be area of a self-circular anchor are not on its cycle', () => {
    const { wb, eng, id } = setup()
    cmd.setCellInput(wb, id, 8, 1, '=A9*2') // B9
    cmd.setCellInput(wb, id, 9, 2, '=UNIQUE(B9:D11)') // C10 reads itself: circular (rule 5)
    cmd.setCellInput(wb, id, 8, 0, '=CONCAT(E$11,"apple")') // A9 reads E11, in C10's would-be spill
    const s = wb.sheets[0]
    expect(s.getValue(8, 0)).toBe('apple')
    expect(s.getValue(8, 1)).toEqual({ type: 'error', code: '#VALUE!' })
    expect(s.getValue(9, 2)).toBe(0)
    expect(eng.getCircularReferences().map((x) => a1(x.row, x.col))).toEqual(['C10'])
    const st = state(wb, eng)
    eng.rebuild()
    expect(state(wb, eng)).toBe(st)
  })
})

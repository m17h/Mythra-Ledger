/**
 * Results must not depend on the order cells were entered (which used to decide how far whole-column
 * ranges were clipped), nor on whether the sheet was calculated incrementally or rebuilt from
 * scratch. One exception, as in Excel: when two spills compete for cells, the existing spill keeps
 * them (also through a rebuild in the session), so sheets with #SPILL! only have to agree with their
 * own rebuild.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { MAX_COLS } from '../model/address'
import { createEngine, getEngine } from '.'
import { book, seeded } from './testutil'

const FORMULAS = [
  '=SEQUENCE(3,2)',
  '=SEQUENCE(2,3,10)',
  '=SORT(A1:B4)',
  '=SORT(A:A)',
  '=FILTER(A:A,A:A>2,"none")',
  '=UNIQUE(B1:B6)',
  '=TRANSPOSE(A1:C1)',
  '=A1:A3*2',
  '=ROWS(A:A*1)',
  '=COUNTA(C:C)',
  '=SUM(D:D)',
  // OFFSET reads through a computed reference the graph cannot see: aimed where no entry lands, since
  // a cycle through it (and a spill) resolves by history (documented limitation)
  '=OFFSET(A1,10,8,2,2)',
  '=E2+1',
  '=SEQUENCE(C1+1)',
  '=MAX(F:F)',
  '=B2:C3'
]
const VALUES = ['1', '2', '3', '7', 'x', '', '5']

function snapshot(wb: Workbook): string {
  const s = wb.sheets[0]
  const out: string[] = []
  const keys = [...s.cells.keys()].sort((a, b) => a - b)
  for (const k of keys) {
    const c = s.cells.get(k)!
    const r = Math.floor(k / MAX_COLS)
    out.push(`${r},${k - r * MAX_COLS}=${JSON.stringify(c.value)}${c.spillParent ? `^${c.spillParent.row},${c.spillParent.col}` : ''}`)
  }
  return out.join(' ')
}

function shuffle<T>(xs: T[], rnd: () => number): T[] {
  const a = xs.slice()
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rnd() * (i + 1))
    ;[a[i], a[j]] = [a[j], a[i]]
  }
  return a
}

describe('order independence', () => {
  it('same results for shuffled entry orders, incremental and rebuilt', () => {
    const TRIALS = 600
    let skipped = 0
    for (let trial = 0; trial < TRIALS; trial++) {
      const rnd = seeded(1000 + trial)
      const entries: [number, number, string][] = []
      const used = new Set<number>()
      const n = 6 + Math.floor(rnd() * 10)
      while (entries.length < n) {
        const r = Math.floor(rnd() * 9)
        const c = Math.floor(rnd() * 7)
        if (used.has(r * 16 + c)) continue
        used.add(r * 16 + c)
        const v = rnd() < 0.55 ? FORMULAS[Math.floor(rnd() * FORMULAS.length)] : VALUES[Math.floor(rnd() * VALUES.length)]
        entries.push([r, c, v])
      }
      const results: string[] = []
      let cyclic = false
      const orders: [number, number, string][][] = []
      for (let order = 0; order < 3; order++) {
        const wb = new Workbook()
        createEngine(wb, { now: () => 45000.5 })
        const id = wb.sheets[0].id
        const seq = order === 0 ? entries : shuffle(entries, rnd)
        orders.push(seq)
        for (const [r, c, v] of seq) cmd.setCellInput(wb, id, r, c, v)
        results.push(snapshot(wb))
        getEngine(wb)!.rebuild()
        results.push(snapshot(wb))
        if (getEngine(wb)!.getCircularReferences().length || getEngine(wb)!.findCycles().length) cyclic = true
      }
      // Circular references, including ones through spilled cells or OFFSET (Excel flags them as
      // circular; here they may resolve by history): excluded
      if (cyclic) {
        skipped++
        continue
      }
      // spill conflicts are decided by history (the existing spill keeps its cells, also through a
      // rebuild): such sheets only have to agree with their own rebuild
      const conflict = results.some((x) => x.includes('#SPILL!'))
      for (let i = 1; i < results.length; i++) {
        if (conflict && (i & 1) === 0) continue
        const base = conflict ? results[i - 1] : results[0]
        if (results[i] !== base) {
          const a = new Set(base.split(' '))
          const b = new Set(results[i].split(' '))
          const only = (x: Set<string>, y: Set<string>) => [...x].filter((v) => !y.has(v)).join(' ')
          throw new Error(
            `trial ${trial}: ${i & 1 ? 'rebuild' : 'incremental'} of order ${i >> 1} differs from incremental order 0\n` +
              `order 0: ${JSON.stringify(orders[0])}\norder ${i >> 1}: ${JSON.stringify(orders[i >> 1])}\n` +
              `order 0 only: ${only(a, b)}\nother only: ${only(b, a)}`
          )
        }
      }
    }
    // a good share of random sheets are cyclic; the rest (~250) must agree exactly
    expect(skipped).toBeLessThan(TRIALS * 0.6)
  })
})

describe('huge explicit ranges on a sparse sheet', () => {
  it('aggregates cost O(used cells), not O(range size)', () => {
    const wb = new Workbook()
    createEngine(wb)
    const id = wb.sheets[0].id
    for (let r = 0; r < 100; r++) cmd.setCellInput(wb, id, r, 0, String(r))
    const t0 = performance.now()
    for (let r = 0; r < 200; r++) {
      cmd.setCellInput(wb, id, r, 2, `=SUM(A1:A1000000)+COUNT(A1:A1048576)+MAX(A2:A900000)+SUMIF(A1:A1000000,">50")+COUNTIF(A1:A1000000,5)`)
    }
    const ms = performance.now() - t0
    const s = wb.sheets[0]
    expect(s.getValue(0, 2)).toBe(4950 + 100 + 99 + (4950 - 1275) + 1)
    expect(ms).toBeLessThan(2000)
  })
})

describe('spill conflicts and range sizes', () => {
  const run = (entries: [string, string][]) => {
    const t = book()
    for (const [a, v] of entries) t.set(a, v)
    return t
  }
  it('the existing spill keeps its cells; a rebuild decides by sheet order', () => {
    // B1:B3 and A2:C2 overlap at B2
    const t = run([['B1', '=SEQUENCE(3)'], ['A2', '=SEQUENCE(1,3)']])
    expect(t.range('B1:B3')).toEqual([[1], [2], [3]])
    expect(t.get('A2')).toEqual({ type: 'error', code: '#SPILL!' })
    t.set('B1', null)
    expect(t.range('A2:C2')).toEqual([[1, 2, 3]])
    // entered the other way round, A2 keeps B2 (Excel)
    const u = run([['A2', '=SEQUENCE(1,3)'], ['B1', '=SEQUENCE(3)']])
    expect(u.range('A2:C2')).toEqual([[1, 2, 3]])
    expect(u.get('B1')).toEqual({ type: 'error', code: '#SPILL!' })
    // an in-session rebuild keeps the existing owner (Excel)
    u.eng.rebuild()
    expect(u.range('A2:C2')).toEqual([[1, 2, 3]])
    expect(u.get('B1')).toEqual({ type: 'error', code: '#SPILL!' })
    // a rebuild with no prior spills gives the cells to the anchor first in sheet order: B1
    const cells = u.wb.sheets[0].cells
    for (const k of [...cells.keys()]) if (cells.get(k)!.spillParent) cells.delete(k)
    u.eng.rebuild()
    expect(u.range('B1:B3')).toEqual([[1], [2], [3]])
    expect(u.get('A2')).toEqual({ type: 'error', code: '#SPILL!' })
  })
  it('explicit ranges keep their size; open-ended ones end at their last used cell', () => {
    const t = run([
      ['A1', '=SEQUENCE(10)'],
      ['C1', '=ROWS(A:A*1)'],
      ['C2', '=ROWS(SORT(E7:H8))'],
      ['C3', '=COLUMNS(SORT(E7:H8))'],
      ['C4', '=ROWS(A3:A1048576*1)'],
      ['Z50', 'far away']
    ])
    expect(t.get('C1')).toBe(10)
    expect(t.get('C2')).toBe(2)
    expect(t.get('C3')).toBe(4)
    expect(t.get('C4')).toBe(8)
    t.set('A1', '=SEQUENCE(4)')
    expect(t.get('C1')).toBe(4)
    expect(t.get('C4')).toBe(2)
  })
})

describe('regressions from the differential suite', () => {
  it('SUM over OFFSET reads the cells; one reading its own cell is circular (0)', () => {
    const t = book({ C9: '=5', F7: '=SUM(OFFSET(C6,0,0,4,3))' })
    expect(t.get('F7')).toBe(5)
    // OFFSET(E15,0,0,1,2) covers F15 itself: a cycle through a computed reference (rule 9),
    // 0 and flagged whatever the history (it used to keep its previous value, like v1)
    t.set('F15', '=AND(SUM(OFFSET(E15,0,0,1,2)),4.44)')
    expect(t.get('F15')).toBe(0)
    expect(t.eng.getCircularReferences().map((x) => [x.row, x.col])).toEqual([[14, 5]])
  })
  it('a multi-cell OFFSET result spills (or shows #SPILL! when blocked)', () => {
    const t = book({ A4: 1, B4: 2, A5: 3, C1: '=OFFSET($A$4,0,0,3,2)' })
    expect(t.range('C1:D3')).toEqual([[1, 2], [3, 0], [0, 0]])
    t.set('D2', 'x')
    expect(t.get('C1')).toEqual({ type: 'error', code: '#SPILL!' })
  })
  it('a spill that would cover a cell its formula read is circular: 0, no spill', () => {
    const t = book({ B8: '=SEQUENCE(4)>=B9' })
    expect(t.get('B8')).toBe(0)
    expect(t.get('B9')).toBe(null)
    expect(t.eng.getCircularReferences().length).toBe(1)
    // reading only above the spill is fine
    const u = book({ A5: 1, A9: '=IFERROR(INDEX(A$5:$B9,1,0),0)<ROW(D4)' })
    expect(u.range('A9:B9')).toEqual([[true, true]])
  })
})

describe('only actual spills create dependencies (diff seed 1056)', () => {
  it('a result covering the would-be area of a circular anchor that does not spill is not circular', () => {
    for (const order of [
      [['B5', '9'], ['C2', '=TRANSPOSE(D$1:F2)'], ['E1', '=INDEX($D$2:E4,2,0)']],
      [['B5', '9'], ['E1', '=INDEX($D$2:E4,2,0)'], ['C2', '=TRANSPOSE(D$1:F2)']]
    ] as [string, string][][]) {
      const t = book()
      for (const [a, v] of order) t.set(a, v)
      // C2 reads its own would-be spill area (D2): circular, 0, no spill. E1 reads D3:E3, which
      // C2 does not actually cover, so E1 spills normally.
      expect(t.get('C2')).toBe(0)
      expect(t.get('E1')).toBe(0)
      expect(t.get('F1')).toBe(0)
      expect(t.get('D3')).toBe(null)
      expect(t.eng.getCircularReferences().map((c) => [c.row, c.col])).toEqual([[1, 2]])
      t.eng.rebuild()
      expect(t.get('E1')).toBe(0)
      expect(t.get('F1')).toBe(0)
    }
  })
})

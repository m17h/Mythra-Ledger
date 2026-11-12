/**
 * Formula groups (runs of >= 64 filled-down formulas) against the frozen reference core: band edits
 * next to and inside groups, their undo / redo, edits of members, sorts and cut/paste over groups.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { expectSameBehaviour } from '../__diff__/harness'
import { Workbook } from '../model/workbook'
import { createEngine } from './index'
import * as cmd from '../commands'
import { engineFlags, type FormulaEngine } from './engine'

let groupsWere = engineFlags.groups
beforeAll(() => {
  groupsWere = engineFlags.groups
  engineFlags.groups = true
})
afterAll(() => {
  engineFlags.groups = groupsWere
})
import { applyOp, newSide } from '../__diff__/apply'
import { LIVE } from '../__diff__/impl'

const N = 150
/** A:B numbers, C = A+B, D chain, E expanding SUM, F = C*$A$1, G = SUM(A:B) of the row. */
const setup = (): unknown[] => {
  const ops: unknown[] = []
  for (let r = 0; r < N; r++) {
    ops.push({ k: 'set', s: 0, r, c: 0, v: String((r * 7) % 13) })
    ops.push({ k: 'set', s: 0, r, c: 1, v: String((r * 5) % 11) })
  }
  const fill = (c: number, first: string, second?: string) => {
    ops.push({ k: 'set', s: 0, r: 0, c, v: first })
    if (second) ops.push({ k: 'set', s: 0, r: 1, c, v: second })
    ops.push({ k: 'fill', s: 0, a: [0, c, N - 1, c], dir: 'down' })
  }
  fill(2, '=A1+B1')
  fill(3, '=C1', '=D1+C2')
  ops.push({ k: 'set', s: 0, r: 0, c: 3, v: '=C1' })
  fill(4, '=SUM($A$1:A1)')
  fill(5, '=C1*$A$1')
  fill(6, '=SUM(A1:B1)')
  // a sheet-list change rebuilds the live engine: the filled runs become groups
  ops.push({ k: 'addSheet', name: 'Q1' })
  return ops
}

const cases: Record<string, unknown[]> = {
  'insert rows inside, undo, redo': [{ k: 'ins', s: 0, axis: 'row', at: 70, n: 2 }, { k: 'undo' }, { k: 'redo' }],
  'insert row at the top and the end': [{ k: 'ins', s: 0, axis: 'row', at: 0, n: 1 }, { k: 'ins', s: 0, axis: 'row', at: 151, n: 3 }],
  'delete rows inside, undo, redo': [{ k: 'del', s: 0, axis: 'row', at: 40, n: 3 }, { k: 'undo' }, { k: 'redo' }],
  'delete the first rows and the source column': [{ k: 'del', s: 0, axis: 'row', at: 0, n: 2 }, { k: 'del', s: 0, axis: 'col', at: 0, n: 1 }, { k: 'undo' }],
  'insert columns before and inside': [{ k: 'ins', s: 0, axis: 'col', at: 1, n: 1 }, { k: 'ins', s: 0, axis: 'col', at: 4, n: 2 }, { k: 'undo' }],
  'edit members and a source cell': [
    { k: 'set', s: 0, r: 80, c: 3, v: '=5' },
    { k: 'set', s: 0, r: 10, c: 0, v: '100' },
    { k: 'set', s: 0, r: 81, c: 2, v: 'x' },
    { k: 'undo' }
  ],
  'sort a block over the groups': [{ k: 'sort', s: 0, a: [20, 0, 90, 6], keys: [{ col: 1, desc: true }] }, { k: 'undo' }, { k: 'redo' }],
  'cut a block into the groups': [{ k: 'move', s: 0, a: [10, 0, 14, 1], ts: -1, r: 60, c: 0 }, { k: 'undo' }],
  'mixed': [
    { k: 'ins', s: 0, axis: 'row', at: 100, n: 1 },
    { k: 'set', s: 0, r: 100, c: 0, v: '3' },
    { k: 'del', s: 0, axis: 'row', at: 5, n: 1 },
    { k: 'undo' },
    { k: 'undo' },
    { k: 'del', s: 0, axis: 'row', at: 148, n: 5 },
    { k: 'set', s: 0, r: 0, c: 0, v: '9' }
  ]
}

describe('formula groups match the reference', () => {
  for (const [name, ops] of Object.entries(cases)) it(name, () => expectSameBehaviour([...setup(), ...ops] as never))
})

describe('formula groups', () => {
  it('build directly from an importer hint (shared formula), member text rendered', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let r = 0; r < 300; r++) {
        wb.setCell(s.id, r, 0, { value: r + 1 })
        // members hold the anchor text as a placeholder, like a shared-formula import
        wb.setCell(s.id, r, 1, { value: null, formula: 'A1*2+$A$1' })
      }
    })
    const eng = createEngine(wb, { cooperativeLoad: false } as never) as FormulaEngine
    eng.addFormulaGroupHint(s.id, { row: 0, col: 1 }, { start: { row: 0, col: 1 }, end: { row: 299, col: 1 } }, '=A1*2+$A$1')
    eng.rebuild()
    expect(eng.groupCount).toBe(1)
    expect(s.getValue(299, 1)).toBe(601)
    expect(s.getCell(150, 1)!.formula).toBe('A151*2+$A$1')
    cmd.setCellInput(wb, s.id, 0, 0, '10')
    expect(s.getValue(299, 1)).toBe(610)
  })
  it('the reference scenarios do run with groups', () => {
    const side = newSide(LIVE)
    for (const op of setup()) applyOp(side, op as never)
    expect((side.wb.engine as unknown as FormulaEngine).groupCount).toBeGreaterThanOrEqual(5)
  })
  it('are formed for filled-down runs and recalculate a chain', () => {
    const wb = new Workbook()
    const eng = createEngine(wb) as FormulaEngine
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let r = 0; r < 500; r++) {
        wb.setCell(s.id, r, 0, { value: r })
        wb.setCell(s.id, r, 1, { value: null, formula: r === 0 ? 'A1' : `B${r}+A${r + 1}` })
      }
    })
    eng.rebuild()
    expect(eng.groupCount).toBe(1)
    cmd.setCellInput(wb, s.id, 0, 0, '1000')
    expect(s.getValue(499, 1)).toBe(1000 + (499 * 500) / 2)
    expect(s.getCell(250, 1)!.formula).toBe('B250+A251')
  })
})

describe('cut/paste over long groups', () => {
  const N = 400
  /** A:B numbers; C = A+B, D chain, E = SUM($A$1:A1), F = C*$A$1, G = SUM(A1:B1), filled down N rows. */
  const longSetup = (): unknown[] => {
    const ops: unknown[] = []
    for (let r = 0; r < N; r++) {
      ops.push({ k: 'set', s: 0, r, c: 0, v: String((r * 7) % 13) })
      ops.push({ k: 'set', s: 0, r, c: 1, v: String((r * 5) % 11) })
    }
    const fill = (c: number, first: string) => {
      ops.push({ k: 'set', s: 0, r: 0, c, v: first })
      ops.push({ k: 'fill', s: 0, a: [0, c, N - 1, c], dir: 'down' })
    }
    fill(2, '=A1+B1')
    // the chain: D1 = C1, D2 = D1+C2 filled down from D2
    ops.push({ k: 'set', s: 0, r: 0, c: 3, v: '=C1' }, { k: 'set', s: 0, r: 1, c: 3, v: '=D1+C2' })
    ops.push({ k: 'fill', s: 0, a: [1, 3, N - 1, 3], dir: 'down' })
    fill(4, '=SUM($A$1:A1)')
    fill(5, '=C1*$A$1')
    fill(6, '=SUM(A1:B1)')
    // a sheet-list change rebuilds the live engine: the filled runs become groups
    ops.push({ k: 'addSheet', name: 'Q1' })
    return ops
  }
  // rows 151..170 of A:G to J151 (all inside the groups, away from their ends)
  const cut = { k: 'move', s: 0, a: [150, 0, 169, 6], ts: -1, r: 150, c: 9 }
  const cutInto = { k: 'move', s: 0, a: [10, 0, 14, 1], ts: -1, r: 300, c: 0 }

  it('match the reference: cut, undo, redo, edits through the kept groups', () =>
    expectSameBehaviour([
      ...longSetup(),
      cut,
      { k: 'set', s: 0, r: 0, c: 0, v: '100' },
      { k: 'set', s: 0, r: 160, c: 9, v: '7' },
      { k: 'undo' },
      { k: 'undo' },
      { k: 'undo' },
      { k: 'redo' },
      { k: 'set', s: 0, r: 390, c: 1, v: '50' },
      { k: 'undo' },
      { k: 'undo' },
      cutInto,
      { k: 'undo' },
      { k: 'redo' }
    ] as never))

  it('split only the members a cut rewrites; the head and tail of each group stay grouped', () => {
    const side = newSide(LIVE)
    for (const op of longSetup()) applyOp(side, op as never)
    const eng = side.wb.engine as unknown as FormulaEngine
    const s = side.wb.sheets[0]
    const groups = eng.groupCount
    const grouped = eng.groupedCellCount
    expect(groups).toBe(5)
    expect(grouped).toBeGreaterThanOrEqual(5 * N - 1)
    applyOp(side, cut as never)
    // C, F, G: members 150..169 moved (and read the block); D: 150..170 (170 reads D170);
    // E reads $A$1:A(r+1), a range only partly inside the block: only its moved members leave
    expect(eng.groupCount).toBe(2 * groups)
    expect(eng.groupedCellCount).toBe(grouped - 5 * 20 - 1)
    expect(s.getCell(170, 3)!.formula).toBe('M170+C171')
    expect(s.getCell(171, 3)!.formula).toBe('D171+C172')
    expect(s.getCell(160, 12)!.formula).toBe('M160+L161')
    expect(s.getCell(200, 4)!.formula).toBe('SUM($A$1:A201)')
    const sum = (c: number, to: number) => {
      let t = 0
      for (let r = 0; r <= to; r++) t += (s.getValue(r, c) as number) ?? 0
      return t
    }
    // the chain runs through the moved members (now in M) and on through the kept tail
    const chainEnd = s.getValue(N - 1, 3) as number
    expect(chainEnd).toBe(sum(2, N - 1) + sum(11, 169))
    expect(s.getValue(200, 4)).toBe(sum(0, 200))
    side.wb.undo()
    // the restored members re-join their groups
    expect(eng.groupCount).toBe(groups)
    expect(eng.groupedCellCount).toBe(grouped)
    expect(s.getValue(N - 1, 3)).toBe(sum(2, N - 1))
    side.wb.redo()
    expect(eng.groupCount).toBe(2 * groups)
    expect(eng.groupedCellCount).toBe(grouped - 5 * 20 - 1)
    expect(s.getValue(N - 1, 3)).toBe(chainEnd)
  })
})

describe('sorting grouped rows', () => {
  for (const n of [40, 5000]) {
    it(`keeps groups through a sort of ${n} rows (text, values, undo, redo)`, () => {
      const wb = new Workbook()
      const eng = createEngine(wb) as FormulaEngine
      const s = wb.sheets[0]
      wb.withoutHistory(() => {
        for (let r = 0; r < n; r++) {
          wb.setCell(s.id, r, 0, { value: (r * 37) % 101 })
          wb.setCell(s.id, r, 1, { value: r })
          wb.setCell(s.id, r, 2, { value: null, formula: `A${r + 1}*2+B${r + 1}` })
          wb.setCell(s.id, r, 3, { value: null, formula: r === 0 ? 'C1' : `D${r}+C${r + 1}` })
        }
      })
      eng.rebuild()
      const groups = eng.groupCount
      const snap = () => [...s.cells].map(([k, c]) => `${k}:${c.formula}=${JSON.stringify(c.value)}`).join('|')
      cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: n - 1, col: 3 } }, [{ col: 0, descending: true }])
      expect(eng.groupCount).toBeGreaterThanOrEqual(groups)
      const after = snap()
      eng.rebuild()
      { const x = snap().split('|'), y = after.split('|'); const d = x.map((v, i) => v === y[i] ? '' : y[i] + ' -> ' + v).filter(Boolean); expect(d.slice(0, 5)).toEqual([]) }
      expect(s.getCell(n - 1, 2)!.formula).toBe(`A${n}*2+B${n}`)
      wb.undo()
      const undone = snap()
      eng.rebuild()
      expect(snap()).toBe(undone)
      expect(s.getCell(5, 3)!.formula).toBe('D5+C6')
      wb.redo()
      const redone = snap()
      eng.rebuild()
      expect(snap()).toBe(redone)
      { const x = redone.split('|'), y = after.split('|'); const d = x.map((v, i) => v === y[i] ? '' : y[i] + ' -> ' + v).filter(Boolean); expect(d.slice(0, 5)).toEqual([]) }
    })
  }
})

describe('groups reading another sheet match the reference', () => {
  const setup2 = (): unknown[] => {
    const ops: unknown[] = [{ k: 'addSheet', name: 'Data' }]
    for (let r = 0; r < 20; r++) {
      ops.push({ k: 'set', s: 1, r, c: 0, v: String(r) })
      ops.push({ k: 'set', s: 1, r, c: 1, v: String((r * 7) % 11) })
    }
    for (let r = 0; r < 100; r++) {
      ops.push({ k: 'set', s: 0, r, c: 0, v: String(r % 23) })
      ops.push({ k: 'set', s: 0, r, c: 1, v: String((r * 3) % 17) })
    }
    ops.push({ k: 'set', s: 0, r: 0, c: 2, v: '=VLOOKUP(A1,Data!$A$1:$B$20,2,FALSE)' })
    ops.push({ k: 'fill', s: 0, a: [0, 2, 99, 2], dir: 'down' })
    ops.push({ k: 'set', s: 0, r: 0, c: 3, v: '=SUMIF(Data!$A$1:$A$20,"<"&B1,Data!$B$1:$B$20)' })
    ops.push({ k: 'fill', s: 0, a: [0, 3, 99, 3], dir: 'down' })
    ops.push({ k: 'set', s: 0, r: 0, c: 4, v: '=IF(A1>5,C1*2,D1)' })
    ops.push({ k: 'fill', s: 0, a: [0, 4, 99, 4], dir: 'down' })
    ops.push({ k: 'addSheet', name: 'Q1' })
    return ops
  }
  const cases2: Record<string, unknown[]> = {
    'edit the lookup table': [{ k: 'set', s: 1, r: 5, c: 1, v: '100' }, { k: 'undo' }],
    'insert / delete rows in the lookup table': [
      { k: 'ins', s: 1, axis: 'row', at: 5, n: 2 },
      { k: 'del', s: 1, axis: 'row', at: 0, n: 1 },
      { k: 'del', s: 1, axis: 'row', at: 17, n: 5 },
      { k: 'undo' },
      { k: 'undo' },
      { k: 'redo' }
    ],
    'delete a lookup column, undo': [{ k: 'del', s: 1, axis: 'col', at: 1, n: 1 }, { k: 'undo' }, { k: 'redo' }],
    'rows on the formula sheet': [{ k: 'ins', s: 0, axis: 'row', at: 50, n: 2 }, { k: 'del', s: 0, axis: 'row', at: 10, n: 3 }, { k: 'undo' }],
    'rename and delete the lookup sheet': [{ k: 'renameSheet', s: 1, name: 'My Sheet' }, { k: 'undo' }, { k: 'deleteSheet', s: 1 }, { k: 'undo' }]
  }
  for (const [name, ops] of Object.entries(cases2)) it(name, () => expectSameBehaviour([...setup2(), ...ops] as never))
  it('the scenario does form groups', () => {
    const side = newSide(LIVE)
    for (const op of setup2()) applyOp(side, op as never)
    expect((side.wb.engine as unknown as FormulaEngine).groupCount).toBe(3)
  })
})

/** Shrunk sequences from the long differential tier with groups on (CELLAR_GROUP_MIN=2). */
describe('long-tier regressions (groups of 2+)', () => {
  let min = 64
  beforeAll(() => {
    min = engineFlags.groupMin
    engineFlags.groupMin = 2
  })
  afterAll(() => {
    engineFlags.groupMin = min
  })
  it('seed 100839: cutting part of a chained run re-points the members below', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 5, c: 3, v: '=A6+D5' },
      { k: 'fill', s: 0, a: [5, 3, 13, 3], dir: 'down' },
      { k: 'dupSheet', s: 0 },
      { k: 'move', s: 0, a: [9, 3, 11, 3], ts: -1, r: 6, c: 6 }
    ] as never)
  })
  it('groups sharing a template across sheet prefixes read their own sheets (A1+$C$1 vs A1+Lk!$C$1)', () => {
    const ops: unknown[] = [{ k: 'addSheet', name: 'Lk' }]
    for (let r = 0; r < 6; r++) {
      ops.push({ k: 'set', s: 0, r, c: 0, v: String(r + 1) })
      ops.push({ k: 'set', s: 0, r, c: 1, v: `=A${r + 1}+$C$1` })
      ops.push({ k: 'set', s: 0, r, c: 3, v: `=A${r + 1}+Lk!$C$1` })
      ops.push({ k: 'set', s: 0, r, c: 4, v: `=VLOOKUP(A${r + 1},$A$1:$B$6,2,FALSE)` })
      ops.push({ k: 'set', s: 0, r, c: 5, v: `=VLOOKUP(A${r + 1},Lk!$A$1:$B$6,2,FALSE)` })
      ops.push({ k: 'set', s: 1, r, c: 0, v: String(r + 1) })
      ops.push({ k: 'set', s: 1, r, c: 1, v: String(100 + r) })
    }
    ops.push({ k: 'set', s: 0, r: 0, c: 2, v: '10' }, { k: 'set', s: 1, r: 0, c: 2, v: '1000' })
    // a sheet-list change rebuilds: the runs become groups
    ops.push({ k: 'addSheet', name: 'X' }, { k: 'set', s: 1, r: 0, c: 2, v: '2000' }, { k: 'set', s: 1, r: 2, c: 1, v: '7' }, { k: 'set', s: 0, r: 0, c: 2, v: '20' })
    expectSameBehaviour(ops as never)
  })

  it('seed 104636: a dynamic reader evaluating a group member keeps its own read tracking', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 7, c: 0, v: '=(OFFSET($C7,3,-1,2,2))' },
      { k: 'set', s: 0, r: 10, c: 2, v: '#DIV/0!' },
      { k: 'set', s: 0, r: 2, c: 3, v: '=SUM(B7:$C10)' },
      { k: 'ins', s: 0, axis: 'row', at: 5, n: 2 },
      { k: 'fmt', s: 0, a: [7, 2, 7, 4], p: 5 },
      { k: 'move', s: 0, a: [7, 1, 8, 2], ts: -1, r: 0, c: 4 },
      { k: 'fill', s: 0, a: [2, 1, 3, 3], dir: 'down' },
      { k: 'del', s: 0, axis: 'col', at: 4, n: 1 },
      { k: 'name', name: 'Data', f: "'Sheet2'!$A$1:$B$4" },
      { k: 'copy', s: 2, a: [8, 0, 9, 0], ts: -1, d: [7, 0, 10, 1], mode: 'formulas' }
    ] as never)
  })

  it('seed 104678: cutting members out of a chain calculates the formulas moved into its rows', () => {
    // formulaCellsReferencing (asked mid-transaction) dissolves the chain after the move wrote G7:G8:
    // only cells still holding member text may become nodes, or G7 is never calculated
    expectSameBehaviour([
      { k: 'set', s: 0, r: 1, c: 6, v: '=E2+G1' },
      { k: 'fill', s: 0, a: [1, 6, 8, 6], dir: 'down' },
      { k: 'move', s: 0, a: [2, 5, 3, 6], ts: -1, r: 6, c: 5 }
    ] as never)
  })

  it('seed 100634: a running total reading a spill that becomes #SPILL! recalculates', () => {
    // the blocked anchor's #SPILL! and its released cells are value writes the group must see
    expectSameBehaviour([
      { k: 'set', s: 0, r: 6, c: 6, v: '=SUM($A$1:A7)' },
      { k: 'fill', s: 0, a: [6, 6, 13, 6], dir: 'down' },
      { k: 'set', s: 0, r: 1, c: 0, v: '=TRANSPOSE($A9:$D10)' },
      { k: 'set', s: 0, r: 2, c: 1, v: '10' }
    ] as never)
  })

  it('a row-relative group reading the released cells of a shrinking spill recalculates', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 0, c: 1, v: '5' },
      { k: 'set', s: 0, r: 0, c: 0, v: '=SEQUENCE(B1)' },
      { k: 'set', s: 0, r: 0, c: 3, v: '=A1*2' },
      { k: 'fill', s: 0, a: [0, 3, 7, 3], dir: 'down' },
      { k: 'set', s: 0, r: 0, c: 1, v: '2' },
      { k: 'set', s: 0, r: 0, c: 1, v: '4' },
      { k: 'set', s: 0, r: 0, c: 1, v: '1' }
    ] as never)
  })

  it('seed 109851: an INDIRECT ordered before a group reads its member after the member recalculates', () => {
    // B8 has no static edge to D1: reading the clean (not yet ordered) member must pull its precedents
    expectSameBehaviour([
      { k: 'set', s: 0, r: 2, c: 3, v: '=B3*2' },
      { k: 'fill', s: 0, a: [2, 3, 13, 3], dir: 'down' },
      { k: 'set', s: 0, r: 0, c: 2, v: '=B1*2' },
      { k: 'fill', s: 0, a: [0, 2, 64, 2], dir: 'down' },
      { k: 'set', s: 2, r: 8, c: 1, v: '1/2/2024' },
      { k: 'ins', s: 0, axis: 'col', at: 0, n: 1 },
      { k: 'set', s: 0, r: 0, c: 2, v: '=SUM(E8:$F$10)' },
      { k: 'set', s: 0, r: 7, c: 1, v: '=INDIRECT("D1")' },
      { k: 'ins', s: 0, axis: 'col', at: 0, n: 1 },
      { k: 'undo' },
      { k: 'del', s: 0, axis: 'row', at: 8, n: 1 }
    ] as never)
  })

  it('seed 109165: an OFFSET over a group cut into reads the members as recalculated', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 2, c: 5, v: '=IF(E3>5,E3,0)' },
      { k: 'fill', s: 0, a: [2, 5, 12, 5], dir: 'down' },
      { k: 'del', s: 0, axis: 'col', at: 2, n: 1 },
      { k: 'del', s: 0, axis: 'col', at: 2, n: 1 },
      { k: 'ins', s: 0, axis: 'col', at: 1, n: 3 },
      { k: 'set', s: 0, r: 5, c: 5, v: '=SUM(OFFSET(G3,0,0,2,3))' },
      { k: 'autofill', s: 2, src: [4, 5, 5, 6], tgt: [4, 5, 8, 6] },
      { k: 'move', s: 0, a: [6, 1, 7, 1], ts: -1, r: 1, c: 6 }
    ] as never)
  })

  it('seed 102152: a band-edit fallback rebuild drops the old graph\'s dirty groups', () => {
    // a dirty group of the old graph started the next round and recalculated the OLD node of E4,
    // which spilled into the new graph's cells
    expectSameBehaviour([
      { k: 'set', s: 0, r: 3, c: 4, v: '=#REF!<PRODUCT(D:D)^OFFSET(D4,-1,0,2,2)' },
      { k: 'set', s: 0, r: 6, c: 3, v: '=SUM($B$1:B7)' },
      { k: 'fill', s: 0, a: [6, 3, 14, 3], dir: 'down' },
      { k: 'del', s: 0, axis: 'row', at: 10, n: 1 }
    ] as never)
  })

  it('seed 101683: a band edit on a sheet with a CSE array (rebuild) keeps the right spill owners', () => {
    expectSameBehaviour([
      { k: 'cse', s: 0, a: [11, 6, 12, 6], f: 'G1:G2*2' },
      { k: 'ins', s: 0, axis: 'col', at: 3, n: 1 },
      { k: 'set', s: 0, r: 0, c: 7, v: '=IF(F1>5,F1,0)' },
      { k: 'fill', s: 0, a: [0, 7, 8, 7], dir: 'down' },
      { k: 'del', s: 0, axis: 'row', at: 5, n: 1 }
    ] as never)
  })

  it('seed 683: group members reading a CSE array recalculate when the array does', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 4, c: 3, v: '=IF(B5>5,B5,0)' },
      { k: 'fill', s: 0, a: [4, 3, 9, 3], dir: 'down' },
      { k: 'cse', s: 0, a: [9, 1, 10, 1], f: 'B1:B2*2' },
      { k: 'set', s: 0, r: 0, c: 1, v: 'Amt' }
    ] as never)
  })
})

describe('kill switch', () => {
  const sheet = (): Workbook => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let r = 0; r < 100; r++) {
        wb.setCell(s.id, r, 0, { value: r })
        wb.setCell(s.id, r, 1, { value: null, formula: `A${r + 1}*2` })
      }
    })
    return wb
  }
  it('EngineOptions.groups overrides the global switch', () => {
    expect((createEngine(sheet()) as FormulaEngine).groupCount).toBe(1)
    const wb = sheet()
    const eng = createEngine(wb, { groups: false }) as FormulaEngine
    expect(eng.groupCount).toBe(0)
    expect(wb.sheets[0].getValue(99, 1)).toBe(198)
  })
  it('setFormulaGroups(false) stops new groups at the next rebuild; values are unchanged', async () => {
    const { setFormulaGroups } = await import('./index')
    const wb = sheet()
    const eng = createEngine(wb) as FormulaEngine
    expect(eng.groupCount).toBe(1)
    setFormulaGroups(false)
    try {
      eng.rebuild()
      expect(eng.groupCount).toBe(0)
      cmd.setCellInput(wb, wb.sheets[0].id, 50, 0, '1000')
      expect(wb.sheets[0].getValue(50, 1)).toBe(2000)
    } finally {
      setFormulaGroups(true)
    }
  })
})

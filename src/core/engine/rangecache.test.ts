/**
 * The shared lookup / criteria caches must never change a result: random data of mixed types and
 * random edits, every formula compared with an engine that does plain scans (noRangeCache).
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, getEngine } from '.'
import { seeded } from './testutil'

const POOL = ['1', '2', '3', '2.0000000000000004', "'2", "' 2", 'abc', 'ABC', 'Abc ', 'TRUE', 'FALSE', '#N/A', '=1/0', '', 'x', "'", '=A3', '=B2&""', '0', '-0', '1E+300', '3/4/2020']
const CRITS = ['2', "'2", 'abc', '=2', 'TRUE', '<>abc', 'a*', '>1', '', '#N/A', '#DIV/0!', "'=abc", "'=", '0', 'FALSE', 'x', "'3/4/2020"]
const N = 60

function formulas(r: number): string[] {
  const d = `D${r + 1}`
  const A = `$A$1:$A$${N}`
  const B = `$B$1:$B$${N}`
  const C = `$C$1:$C$${N}`
  return [
    `SUMIF(${A},${d},${B})`,
    `COUNTIF(${A},${d})`,
    `AVERAGEIF(${A},${d},${B})`,
    `SUMIFS(${B},${A},${d},${C},">0")`,
    `COUNTIFS(${C},">0",${A},${d})`,
    `MAXIFS(${B},${A},${d})`,
    `MINIFS(${B},${A},${d},${B},"<>0")`,
    `MATCH(${d},${A},0)`,
    `XLOOKUP(${d},${A},${B},"nf",0,-1)`,
    `XMATCH(${d},$E$1:$E$${N},0,2)`,
    `VLOOKUP(${d},$A$1:$B$${N},2,FALSE)`,
    `COUNTIF(A:A,${d})`,
    `SUMIF(A:A,${d},B:B)`,
    `COUNTIF($A$1:$B$${N},${d})`
  ]
}

function setup(noRangeCache: boolean): Workbook {
  const wb = new Workbook()
  createEngine(wb, { now: () => 45000.5, noRangeCache })
  return wb
}

describe('range cache equivalence', () => {
  it('criteria and lookup results match plain scans under random edits', () => {
    const rnd = seeded(7)
    const pick = <T,>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
    const books = [setup(false), setup(true)]
    const each = (fn: (wb: Workbook, id: string) => void) => books.forEach((wb) => fn(wb, wb.sheets[0].id))
    const rows: (string | number)[][] = []
    for (let r = 0; r < N; r++) rows.push([pick(POOL), String(Math.floor(r * 1.7) % 13), String((r % 5) - 1), '', String(r * 2)])
    each((wb, id) => cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, rows))
    const fRows = CRITS.length
    for (let r = 0; r < fRows; r++) {
      const crit = CRITS[r]
      each((wb, id) => {
        cmd.setCellInput(wb, id, r, 3, crit)
        formulas(r).forEach((f, j) => cmd.setCellInput(wb, id, r, 6 + j, '=' + f))
      })
    }
    const compare = (step: number) => {
      const [a, b] = books.map((wb) => wb.sheets[0])
      for (let r = 0; r < fRows; r++) {
        for (let j = 0; j < formulas(r).length; j++) {
          const va = a.getValue(r, 6 + j)
          const vb = b.getValue(r, 6 + j)
          if (JSON.stringify(va) !== JSON.stringify(vb)) {
            throw new Error(`step ${step}: ${a.getCell(r, 6 + j)?.formula} = ${JSON.stringify(va)}, plain scan ${JSON.stringify(vb)}`)
          }
        }
      }
    }
    compare(-1)
    for (let step = 0; step < 300; step++) {
      const kind = rnd()
      const r = Math.floor(rnd() * (N + 4))
      const col = kind < 0.55 ? 0 : kind < 0.7 ? 1 : kind < 0.8 ? 2 : kind < 0.9 ? 3 : 4
      const input = col === 3 ? pick(CRITS) : col === 4 ? String(Math.floor(rnd() * 140)) : pick(POOL)
      each((wb, id) => cmd.setCellInput(wb, id, col === 3 ? r % fRows : r, col, input))
      compare(step)
    }
    // the cached paths were exercised
    expect(getEngine(books[0])!.rangeCache.builds).toBeGreaterThan(50)
  })
})

describe('exact-match index: numbers within numEq tolerance', () => {
  it('reproduction: a near-equal number is found exactly as a plain scan finds it', () => {
    for (const target of ['1', '1.000000000000005']) {
      const vals = books()
      for (const wb of vals) {
        const id = wb.sheets[0].id
        cmd.setCellInput(wb, id, 0, 0, '1.0000000000000044')
        for (let r = 1; r < 16; r++) cmd.setCellInput(wb, id, r, 0, String(10 + r))
        cmd.setCellInput(wb, id, 0, 2, `=MATCH(${target},A1:A16,0)`)
      }
      expect(vals[0].sheets[0].getValue(0, 2)).toEqual(vals[1].sheets[0].getValue(0, 2))
    }
  })

  it('cache and plain scan agree on random near-equal numbers (first and last match)', () => {
    const rnd = seeded(11)
    const bases = [1, 1e-300, 123456.789, -2.5, 1e15, 0.1 + 0.2, 7]
    const near = (b: number) => {
      const k = Math.floor(rnd() * 13) - 6
      // steps of ~ulp up to beyond the 1e-15 relative tolerance
      return b + b * k * 1.1e-16 * (1 + Math.floor(rnd() * 8))
    }
    const [a, b] = books()
    const N2 = 40
    const fill = () => {
      const base = bases[Math.floor(rnd() * bases.length)]
      const col: number[] = []
      for (let r = 0; r < N2; r++) col.push(rnd() < 0.6 ? near(base) : base * (2 + r))
      const targets: number[] = []
      for (let i = 0; i < 6; i++) targets.push(near(base))
      return { col, targets }
    }
    for (let round = 0; round < 40; round++) {
      const { col, targets } = fill()
      for (const wb of [a, b]) {
        const id = wb.sheets[0].id
        wb.transact('fill', () => {
          col.forEach((v, r) => {
            wb.setCell(id, r, 0, { value: v })
            wb.setCell(id, r, 1, { value: r })
          })
          targets.forEach((t, i) => {
            wb.setCell(id, i, 3, { value: t })
            const d = `D${i + 1}`
            const A = `$A$1:$A$${N2}`
            wb.setCell(id, i, 4, { value: null, formula: `MATCH(${d},${A},0)` })
            wb.setCell(id, i, 5, { value: null, formula: `XLOOKUP(${d},${A},$B$1:$B$${N2},"nf",0,-1)` })
            wb.setCell(id, i, 6, { value: null, formula: `VLOOKUP(${d},$A$1:$B$${N2},2,FALSE)` })
            wb.setCell(id, i, 7, { value: null, formula: `XMATCH(${d},${A},0,-1)` })
          })
        })
      }
      for (let i = 0; i < targets.length; i++) {
        for (let c = 4; c <= 7; c++) {
          const va = a.sheets[0].getValue(i, c)
          const vb = b.sheets[0].getValue(i, c)
          if (JSON.stringify(va) !== JSON.stringify(vb)) throw new Error(`round ${round}: ${a.sheets[0].getCell(i, c)?.formula} target ${targets[i]} = ${JSON.stringify(va)}, plain scan ${JSON.stringify(vb)}`)
        }
      }
    }
    expect(getEngine(a)!.rangeCache.builds).toBeGreaterThan(20)
  })
})

function books(): Workbook[] {
  return [setup(false), setup(true)]
}

describe('criteria memo keys', () => {
  it('criteria texts containing separators never share a memo entry', () => {
    const [a, b] = books()
    const fs = [
      'SUMIFS(C1:C2,A1:A2,"x|sy",B1:B2,"z")',
      'SUMIFS(C1:C2,A1:A2,"x",B1:B2,"y|sz")',
      'COUNTIFS(A1:A2,"x|sy",B1:B2,"z")',
      'COUNTIFS(A1:A2,"x",B1:B2,"y|sz")',
      'AVERAGEIFS(C1:C2,A1:A2,"x|sy",B1:B2,"z")',
      'AVERAGEIFS(C1:C2,A1:A2,"x",B1:B2,"y|sz")',
      'MAXIFS(C1:C2,A1:A2,"x",B1:B2,"y|sz")',
      'MAXIFS(C1:C2,A1:A2,"x|sy",B1:B2,"z")',
      'SUMIFS(C1:C2,A1:A2,"1",B1:B2,"z")',
      'SUMIFS(C1:C2,A1:A2,1,B1:B2,"z")'
    ]
    for (const wb of [a, b]) {
      const id = wb.sheets[0].id
      cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [
        ['x|sy', 'z', '10'],
        ['x', 'y|sz', '20']
      ])
      fs.forEach((f, i) => cmd.setCellInput(wb, id, i, 4, '=' + f))
    }
    for (let i = 0; i < fs.length; i++) expect([fs[i], a.sheets[0].getValue(i, 4)]).toEqual([fs[i], b.sheets[0].getValue(i, 4)])
    expect(a.sheets[0].getValue(0, 4)).toBe(10)
    expect(a.sheets[0].getValue(1, 4)).toBe(20)
  })

  it('random separator-heavy criteria agree with plain scans', () => {
    const rnd = seeded(5)
    const parts = ['x', '|', 's', 'y', 'z', 'n1', '1', ';', ':', '#', '2']
    const word = () => {
      let w = ''
      const n = 1 + Math.floor(rnd() * 4)
      for (let i = 0; i < n; i++) w += parts[Math.floor(rnd() * parts.length)]
      return w
    }
    const [a, b] = books()
    const rows: string[][] = []
    for (let r = 0; r < 40; r++) rows.push([word(), word(), String(r + 1)])
    const fs: string[] = []
    for (let i = 0; i < 60; i++) {
      const p = rows[Math.floor(rnd() * rows.length)]
      const q = rows[Math.floor(rnd() * rows.length)]
      const fn = ['SUMIFS(C1:C40,', 'COUNTIFS(', 'AVERAGEIFS(C1:C40,'][i % 3]
      fs.push(`${fn}A1:A40,"${p[0]}",B1:B40,"${q[1]}")`)
    }
    for (const wb of [a, b]) {
      const id = wb.sheets[0].id
      cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, rows)
      fs.forEach((f, i) => cmd.setCellInput(wb, id, i, 4, '=' + f))
    }
    for (let i = 0; i < fs.length; i++) expect([fs[i], a.sheets[0].getValue(i, 4)]).toEqual([fs[i], b.sheets[0].getValue(i, 4)])
  })
})

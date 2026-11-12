/**
 * Lookup / criteria formulas filled down as formula groups (per-pass member memo, lookup kernels)
 * must give exactly the interpreter's results: three engines on the same random data and edits,
 * groups on (memo + kernels), groups off (kernels on single formulas) and plain scans
 * (noRangeCache: no index, so every kernel falls back to the interpreter), compared value by value.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, getEngine } from '.'
import { engineFlags } from './engine'
import { seeded } from './testutil'

const N = 70 // table rows
const M = 90 // formula rows (one group per column)
const POOL = [
  '1', '2', '3', '2.0000000000000004', '1.0000000000000044', "'2", "'3", 'abc', 'ABC', 'Abc', 'a*c', 'ab?', '~*', 'x', '',
  'TRUE', 'FALSE', '#N/A', '=1/0', '=""', '-0', '0', '1E+300', '=-0', '7', '8.5', 'apple', 'APPLE', 'b'
]
const KEYS = [...POOL, 'a*', '?bc', '~*', 'ab*', '2', '1', '=2+0', '0.30000000000000004', '=0.1+0.2']

function formulas(r: number): string[] {
  const k = `K${r + 1}`
  const A = `$A$1:$A$${N}`
  const B = `$B$1:$B$${N}`
  const T = `T!$A$1:$B$${N}`
  const TA = `T!$A$1:$A$${N}`
  const TB = `T!$B$1:$B$${N}`
  return [
    `VLOOKUP(${k},$A$1:$B$${N},2,FALSE)`,
    `VLOOKUP(${k},${T},2,0)`,
    `VLOOKUP(${k},$A$1:$B$${N},3,FALSE)`,
    `INDEX(${B},MATCH(${k},${A},0))`,
    `INDEX(${TB},MATCH(${k},${TA},0))`,
    `MATCH(${k},${A},0)`,
    `XLOOKUP(${k},${A},${B})`,
    `XLOOKUP(${k},${TA},${TB},"nf")`,
    `IFERROR(VLOOKUP(${k},$A$1:$B$${N},2,FALSE),"miss")`,
    `IFNA(XLOOKUP(${k},${A},${B}),-1)`,
    `SUMIF(${A},${k},${B})`,
    `SUMIF(${A},"<"&${k},${B})`,
    `COUNTIF(${A},${k})`,
    `COUNTIF(${TA},">="&${k})`,
    `AVERAGEIF(${A},${k},${B})`,
    `SUMIFS(${B},${A},${k},${B},">0")`,
    `COUNTIFS(${A},"<>"&${k},${B},"<5")`,
    `IF(${k}="",0,VLOOKUP(${k},$A$1:$B$${N},2,FALSE)&"|"&${k})`
  ]
}

function book(groups: boolean, noRangeCache: boolean): Workbook {
  engineFlags.groups = groups
  const wb = new Workbook()
  cmd.addSheet(wb, 'T')
  const [s, t] = wb.sheets
  const rnd = seeded(31)
  const pick = <T,>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  const rows: string[][] = []
  for (let r = 0; r < N; r++) rows.push([pick(POOL), String(Math.floor(rnd() * 9) - 2)])
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows)
  cmd.setRangeInputs(wb, t.id, { row: 0, col: 0 }, rows.map(([a, b]) => [a, b]))
  const keys: string[][] = []
  for (let r = 0; r < M; r++) keys.push([pick(KEYS)])
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 10 }, keys)
  // the formulas are written without history, then the engine is built: runs become groups
  wb.withoutHistory(() => {
    for (let r = 0; r < M; r++) formulas(r).forEach((f, j) => wb.setCell(s.id, r, 12 + j, { value: null, formula: f }))
  })
  createEngine(wb, { now: () => 45000.5, noRangeCache })
  return wb
}

describe('group lookup / criteria kernels match the interpreter', () => {
  let min = 64
  let on = false
  beforeAll(() => {
    min = engineFlags.groupMin
    on = engineFlags.groups
    engineFlags.groupMin = 8
  })
  afterAll(() => {
    engineFlags.groupMin = min
    engineFlags.groups = on
  })

  it('under random edits of the tables and the keys', () => {
    const books = [book(true, false), book(false, false), book(false, true)]
    engineFlags.groups = true
    expect(getEngine(books[0])!.groupCount).toBeGreaterThanOrEqual(formulas(0).length)
    expect(getEngine(books[1])!.groupCount).toBe(0)
    const nf = formulas(0).length
    const compare = (step: number) => {
      const sh = books.map((wb) => wb.sheets[0])
      for (let r = 0; r < M; r++) {
        for (let j = 0; j < nf; j++) {
          const want = JSON.stringify(sh[2].getValue(r, 12 + j))
          const got = [0, 1].map((b) => JSON.stringify(sh[b].getValue(r, 12 + j)))
          if (got[0] !== want || got[1] !== want) {
            throw new Error(`step ${step}: ${sh[2].getCell(r, 12 + j)?.formula} (key ${JSON.stringify(sh[2].getValue(r, 10))}) = groups ${got[0]}, single formulas ${got[1]}, interpreter ${want}`)
          }
        }
      }
    }
    compare(-1)
    const rnd = seeded(77)
    const pick = <T,>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
    for (let step = 0; step < 160; step++) {
      const kind = rnd()
      const sheet = kind < 0.3 ? 1 : 0
      const col = sheet === 1 ? Math.floor(rnd() * 2) : kind < 0.65 ? Math.floor(rnd() * 2) : 10
      const row = Math.floor(rnd() * (col === 10 ? M : N))
      const input = col === 10 ? pick(KEYS) : col === 1 ? pick(['1', '2', '-3', 'x', '', '#N/A', '0.5', 'TRUE']) : pick(POOL)
      if (step < 3) console.log("STEP", step, sheet, row, col, JSON.stringify(input))
      for (const wb of books) cmd.setCellInput(wb, wb.sheets[sheet].id, row, col, input)
      compare(step)
    }
  })
})

describe('vector kernels propagate error operands exactly like the scalar path', () => {
  let min = 64
  let on = false
  beforeAll(() => {
    min = engineFlags.groupMin
    on = engineFlags.groups
    engineFlags.groupMin = 8
  })
  afterAll(() => {
    engineFlags.groupMin = min
    engineFlags.groups = on
  })

  const VALS = ['1', '2', '0', '-3', '0.5', '#N/A', '=1/0', '#VALUE!', '#REF!', 'x', '', 'TRUE', '1E+308', '=-0']
  const FS = (n: number) => [
    `A${n}+B${n}`,
    `A${n}*B${n}-C${n}`,
    `(A${n}/B${n})+C${n}`,
    `-A${n}+C${n}%`,
    `SUM(A${n}:C${n})-B${n}`,
    `A${n}^B${n}`,
    n === 1 ? `A1` : `F${n - 1}+A${n}`
  ]
  function vbook(groups: boolean): Workbook {
    engineFlags.groups = groups
    const wb = new Workbook()
    const s = wb.sheets[0]
    const rnd = seeded(13)
    const rows: string[][] = []
    for (let r = 0; r < 60; r++) rows.push([0, 1, 2].map(() => VALS[Math.floor(rnd() * VALS.length)]))
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows)
    wb.withoutHistory(() => {
      for (let r = 0; r < 60; r++) FS(r + 1).forEach((f, j) => wb.setCell(s.id, r, 4 + (j === 6 ? 1 : j < 1 ? 0 : j + 2), { value: null, formula: f }))
    })
    createEngine(wb)
    return wb
  }

  it('under random edits', () => {
    const books = [vbook(true), vbook(false)]
    engineFlags.groups = true
    expect(getEngine(books[0])!.groupCount).toBeGreaterThan(3)
    const rnd = seeded(99)
    const check = (step: number) => {
      const [a, b] = books.map((wb) => wb.sheets[0])
      for (let r = 0; r < 60; r++) {
        for (let c = 4; c < 12; c++) {
          const x = JSON.stringify(a.getValue(r, c))
          const y = JSON.stringify(b.getValue(r, c))
          if (x !== y) throw new Error(`step ${step}: ${b.getCell(r, c)?.formula} = groups ${x}, single ${y}`)
        }
      }
    }
    check(-1)
    for (let step = 0; step < 120; step++) {
      const r = Math.floor(rnd() * 60)
      const c = Math.floor(rnd() * 3)
      const v = VALS[Math.floor(rnd() * VALS.length)]
      const del = rnd() < 0.1
      for (const wb of books) {
        if (del) {
          cmd.deleteRows(wb, wb.sheets[0].id, r, 1)
          wb.undo()
        } else cmd.setCellInput(wb, wb.sheets[0].id, r, c, v)
      }
      check(step)
    }
  })
})

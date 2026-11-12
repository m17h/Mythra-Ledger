/**
 * Incremental column SUMs (sumcache.ts) must give exactly the full scan's result: an engine with
 * the caches and one with plain scans (noRangeCache) under random edits, band edits, undo / redo,
 * sorts and moves, with exact-safe data (integers, halves) and data that is not (0.1, huge values,
 * errors), compared with Object.is.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, getEngine } from '.'
import { seeded } from './testutil'

const N = 9000

function book(noRangeCache: boolean, values: (r: number, c: number) => number | string): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < N; r++) for (let c = 0; c < 3; c++) wb.setCell(s.id, r, c, { value: values(r, c) as number })
    wb.setCell(s.id, N, 0, { value: null, formula: `SUM(A1:A${N})` })
    wb.setCell(s.id, N, 1, { value: null, formula: `SUM(B1:B${N})` })
    wb.setCell(s.id, N, 2, { value: null, formula: `SUM(A1:C${N})` })
    wb.setCell(s.id, N + 1, 0, { value: null, formula: `SUM(A2:A${N - 2})+1` })
  })
  createEngine(wb, { noRangeCache })
  return wb
}

const VALUES = ['5', '0.5', '-3', '0.1', '1E+300', '-0', '#N/A', 'x', '', '2.25', '1000000000000', '7']

function run(seed: number, values: (r: number, c: number) => number | string): void {
  const books = [book(false, values), book(true, values)]
  const rnd = seeded(seed)
  const pick = <T,>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  const totals = (wb: Workbook) => {
    const s = wb.sheets[0]
    const out: unknown[] = []
    // the totals move with band edits: find them by formula
    for (const [k, c] of s.cells) if (c.formula?.startsWith('SUM(')) out.push([Math.floor(k / 16384), k % 16384, c.value])
    return out
  }
  const compare = (step: number) => {
    const [a, b] = books.map(totals)
    expect(a.length).toBe(b.length)
    for (let i = 0; i < a.length; i++) {
      const x = a[i] as [number, number, unknown]
      const y = b[i] as [number, number, unknown]
      if (x[0] !== y[0] || x[1] !== y[1] || !(Object.is(x[2], y[2]) || JSON.stringify(x[2]) === JSON.stringify(y[2]))) {
        throw new Error(`seed ${seed} step ${step}: total at ${x[0]},${x[1]} = ${String(x[2])}, scan ${String(y[2])}`)
      }
    }
  }
  compare(-1)
  for (let step = 0; step < 60; step++) {
    const k = rnd()
    const r = Math.floor(rnd() * N)
    const col = Math.floor(rnd() * 3)
    const v = pick(VALUES)
    const n = 1 + Math.floor(rnd() * 3)
    for (const wb of books) {
      const id = wb.sheets[0].id
      if (k < 0.35) cmd.setCellInput(wb, id, r, col, v)
      else if (k < 0.5) cmd.insertRows(wb, id, r, n)
      else if (k < 0.65) cmd.deleteRows(wb, id, r, n)
      else if (k < 0.72) cmd.deleteRows(wb, id, 0, 1)
      else if (k < 0.82) wb.undo()
      else if (k < 0.88) wb.redo()
      else if (k < 0.92) cmd.sortRange(wb, id, { start: { row: r, col: 0 }, end: { row: Math.min(N - 3, r + 300), col: 2 } }, [{ col: 0 }])
      else if (k < 0.96) cmd.moveRange(wb, id, { start: { row: r, col: 0 }, end: { row: Math.min(N - 3, r + 5), col: 1 } }, id, { row: Math.max(0, r - 40), col: 0 })
      else cmd.insertCols(wb, id, 1, 1)
    }
    compare(step)
  }
}

describe('incremental column SUMs equal the full scan', () => {
  it('exact-safe data (integers and halves): the caches are used', () => {
    run(3, (r, c) => ((r * 7 + c) % 1000) + (r % 2) * 0.5)
    const wb = book(false, (r) => r)
    const id = wb.sheets[0].id
    cmd.deleteRows(wb, id, 0, 1)
    wb.undo()
    cmd.insertRows(wb, id, 50, 2)
    expect(wb.sheets[0].getValue(N + 2, 0)).toBe(((N - 1) * N) / 2)
    expect(getEngine(wb)!.rangeCache.size).toBeGreaterThan(0)
  })

  it('data that is not exact-safe (0.1, huge values) and errors', () => {
    run(4, (r, c) => (r % 97 === 5 ? 0.1 * r : r % 1013 === 7 && c === 1 ? 1e300 : r + c))
    run(5, (r, c) => (r === 4000 && c === 2 ? '#N/A' : r % 3 === 0 ? 'x' : (r * c) % 50))
  })
})

/**
 * Engine benchmark (not a regression test): the perf plan's mixed 200k x 20 scenario.
 * Skipped unless CELLAR_ENGINE_BENCH is set (e.g. CELLAR_ENGINE_BENCH=1 npx vitest run src/core/engine/engine.bench.test.ts).
 * CELLAR_ENGINE_BENCH=small runs 40k rows.
 *
 * Columns A..P values, Q = SUM(An:Pn), R = running total, S = VLOOKUP(An, lookup table, 2, FALSE),
 * T = Qn*2; totals and a SUMIF-copied-down block on a second sheet.
 */
import { appendFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, setLoadHint, type FormulaEngine } from '.'

const MODE = process.env.CELLAR_ENGINE_BENCH
const ROWS = MODE === 'small' ? 40_000 : 200_000

function build(rows: number): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < 16; c++) wb.setCell(s.id, r, c, { value: (r * 7 + c) % 1000 })
      const n = r + 1
      wb.setCell(s.id, r, 16, { value: null, formula: `SUM(A${n}:P${n})` })
      wb.setCell(s.id, r, 17, { value: null, formula: r === 0 ? 'Q1' : `R${r}+Q${n}` })
      wb.setCell(s.id, r, 18, { value: null, formula: `VLOOKUP(A${n},$X$1:$Y$1000,2,FALSE)` })
      wb.setCell(s.id, r, 19, { value: null, formula: `Q${n}*2` })
    }
    for (let r = 0; r < 1000; r++) {
      wb.setCell(s.id, r, 23, { value: r })
      wb.setCell(s.id, r, 24, { value: r * 3 })
    }
    wb.setCell(s.id, 0, 26, { value: null, formula: 'SUM(Q:Q)' })
    wb.setCell(s.id, 1, 26, { value: null, formula: 'SUM(S:S)' })
    wb.setCell(s.id, 2, 26, { value: null, formula: `MAX(R1:R${rows})` })
  })
  return wb
}

const time = (fn: () => void) => {
  const t0 = performance.now()
  fn()
  return performance.now() - t0
}

const report = (name: string, r: Record<string, string>) => {
  const line = `BENCH ${name} ${JSON.stringify(r)}
`
  process.stderr.write(line)
  appendFileSync(join(tmpdir(), 'cellar-engine-bench.log'), line)
}

const mem = () => {
  ;(globalThis as { gc?: () => void }).gc?.()
  return process.memoryUsage().heapUsed / 1048576
}

describe.skipIf(!MODE)(`engine bench (${ROWS} rows)`, { timeout: 600_000 }, () => {
  it('mixed scenario', async () => {
    const m0 = mem()
    const wb = build(ROWS)
    const s = wb.sheets[0]
    const m1 = mem()
    let eng!: FormulaEngine
    const rebuild = time(() => (eng = createEngine(wb)))
    const m2 = mem()
    const results: Record<string, string> = {}
    results.rebuild = `${rebuild.toFixed(0)}ms`
    results.heapModelMB = (m1 - m0).toFixed(0)
    results.heapEngineMB = (m2 - m1).toFixed(0)
    setLoadHint(wb, { trustCachedValues: true })
    results.trustedOpen = `${time(() => (eng = createEngine(wb))).toFixed(0)}ms`
    {
      let prev = performance.now()
      let worst = 0
      const gaps: number[] = []
      const t0 = prev
      await eng.rebuildAsync({ trustCachedValues: true, budgetMs: 8, onProgress: () => {
        const now = performance.now()
        worst = Math.max(worst, now - prev)
        gaps.push(now - prev)
        prev = now
      } })
      results.cooperativeOpen = `${(performance.now() - t0).toFixed(0)}ms total, longest slice ${worst.toFixed(1)}ms, p99 ${gaps.sort((a, b) => a - b)[Math.floor(gaps.length * 0.99)]?.toFixed(1)}ms, slices ${gaps.length}`
    }
    const last = s.getValue(ROWS - 1, 17) as number
    results.chainEdit = `${time(() => cmd.setCellInput(wb, s.id, 0, 0, '5000')).toFixed(1)}ms`
    expect(s.getValue(ROWS - 1, 17)).toBe(last + 5000)
    const oldP = s.getValue(ROWS - 1, 15) as number
    results.localEdit = `${time(() => cmd.setCellInput(wb, s.id, ROWS - 1, 15, '3')).toFixed(1)}ms`
    const expected = last + 5000 + 3 - oldP
    expect(s.getValue(ROWS - 1, 17)).toBe(expected)
    results.lookupEdit = `${time(() => cmd.setCellInput(wb, s.id, 5, 24, '7')).toFixed(1)}ms`
    expect(s.getValue(715, 18)).toBe(7) // A716 = 5005 % 1000 = 5
    results.fullRecalc = `${time(() => eng.recalculate(true)).toFixed(0)}ms`
    results.insertRow = `${time(() => cmd.insertRows(wb, s.id, 100, 1)).toFixed(0)}ms`
    results.undoInsert = `${time(() => wb.undo()).toFixed(0)}ms`
    results.deleteRow = `${time(() => cmd.deleteRows(wb, s.id, 100, 1)).toFixed(0)}ms`
    results.undoDelete = `${time(() => wb.undo()).toFixed(0)}ms`
    expect(s.getValue(ROWS - 1, 17)).toBe(expected)
    report('mixed', results)
  })

  it('SUMIF / COUNTIF copied down 20k rows', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const N = 20_000
    wb.withoutHistory(() => {
      for (let r = 0; r < N; r++) {
        wb.setCell(s.id, r, 0, { value: `k${r % 500}` })
        wb.setCell(s.id, r, 1, { value: r % 97 })
        wb.setCell(s.id, r, 2, { value: null, formula: `SUMIF($A$1:$A$${N},A${r + 1},$B$1:$B$${N})` })
        wb.setCell(s.id, r, 3, { value: null, formula: `COUNTIF($A$1:$A$${N},A${r + 1})` })
        wb.setCell(s.id, r, 4, { value: null, formula: `MATCH(A${r + 1},$A$1:$A$${N},0)` })
      }
    })
    const results: Record<string, string> = {}
    results.build = `${time(() => createEngine(wb)).toFixed(0)}ms`
    expect(s.getValue(0, 3)).toBe(N / 500)
    results.editCriteriaRange = `${time(() => cmd.setCellInput(wb, s.id, 7, 1, '1000')).toFixed(1)}ms`
    report('sumif', results)
  })
})

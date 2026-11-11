/**
 * Engine performance regressions on a large sheet: full rebuild, a single edit feeding a long
 * dependency chain, and inserting a row. Thresholds are generous (CI machines vary); they catch
 * accidental O(n^2) or full-rebuild work rather than small slowdowns.
 *
 * Set CELLAR_PERF=big to run the 200k x 20 (800k formulas) scenario from the perf review.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine } from '.'

const BIG = process.env.CELLAR_PERF === 'big'
const ROWS = BIG ? 200_000 : 40_000

function build(rows: number): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < 16; c++) wb.setCell(s.id, r, c, { value: (r * 7 + c) % 1000 })
      const n = r + 1
      wb.setCell(s.id, r, 16, { value: null, formula: `A${n}+B${n}` })
      wb.setCell(s.id, r, 17, { value: null, formula: `Q${n}*2` })
      wb.setCell(s.id, r, 18, { value: null, formula: `SUM(A${n}:D${n})` })
      wb.setCell(s.id, r, 19, { value: null, formula: r === 0 ? 'Q1' : `T${r}+Q${n}` })
    }
  })
  return wb
}

const time = (fn: () => void) => {
  const t0 = performance.now()
  fn()
  return performance.now() - t0
}

describe(`engine performance (${ROWS} rows x 20 cols, ${ROWS * 4} formulas)`, { timeout: 120_000 }, () => {
  const wb = build(ROWS)
  const s = wb.sheets[0]
  // Thresholds scale with the sheet; the big run uses the review's targets.
  const scale = ROWS / 200_000
  let rebuildMs = 0

  it('rebuilds (parse + dependency graph + full recalc) quickly', () => {
    rebuildMs = time(() => createEngine(wb))
    console.log(`rebuild: ${rebuildMs.toFixed(0)}ms`)
    expect(s.getValue(ROWS - 1, 19)).toBeGreaterThan(0)
    expect(rebuildMs).toBeLessThan(Math.max(1500, 5000 * scale * 2))
  })

  it('recalculates a single edit feeding the whole chain quickly', () => {
    const before = s.getValue(ROWS - 1, 19) as number
    const ms = time(() => cmd.setCellInput(wb, s.id, 0, 0, '1001'))
    console.log(`single edit through ${ROWS}-cell chain: ${ms.toFixed(0)}ms`)
    expect(s.getValue(ROWS - 1, 19)).toBe(before + 1001 - 0)
    expect(ms).toBeLessThan(Math.max(300, 150 * scale * 3))
    const local = time(() => cmd.setCellInput(wb, s.id, ROWS - 1, 5, '3'))
    console.log(`single edit, no dependents: ${local.toFixed(1)}ms`)
    expect(local).toBeLessThan(50)
  })

  it('inserts a row without re-tokenizing / rebuilding everything twice', () => {
    const last = s.getValue(ROWS - 1, 19)
    const evals = wb.engine && 'evaluations' in wb.engine ? (wb.engine.evaluations as number) : 0
    const ms = time(() => cmd.insertRows(wb, s.id, 100, 1))
    console.log(`insert row: ${ms.toFixed(0)}ms`)
    // Cached values move with their cells: nothing on this sheet needs re-evaluating.
    expect((wb.engine as unknown as { evaluations: number }).evaluations - evals).toBeLessThan(100)
    expect(s.getCell(ROWS, 19)?.formula).toBe(`T${ROWS}+Q${ROWS + 1}`)
    expect(s.getValue(ROWS, 19)).toBe(last)
    expect(ms).toBeLessThan(Math.max(1500, 2000 * scale * 3))
    const undo = time(() => wb.undo())
    console.log(`undo insert row: ${undo.toFixed(0)}ms`)
    expect(s.getCell(ROWS - 1, 19)?.formula).toBe(`T${ROWS - 1}+Q${ROWS}`)
  })
})

/**
 * Engine performance regressions on a large sheet: full rebuild, a single edit feeding a long
 * dependency chain, and inserting a row. Thresholds are generous (CI machines vary); they catch
 * accidental O(n^2) or full-rebuild work rather than small slowdowns.
 *
 * Load-robust: a timing over its limit is measured once more (after undoing the timed edit), and
 * the retry's limit is scaled by how much slower a fixed CPU workload runs now than the fastest
 * this process has seen (clamped to 1–4×). A real regression stays slow on the retry; a burst of
 * load from parallel test workers does not fail the suite.
 *
 * Set CELLAR_PERF=big to run the 200k x 20 (800k formulas) scenario from the perf review.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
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

/** Fixed CPU + allocation workload (~5–10 ms idle); its time tracks the machine's current load. */
function calibrationMs(): number {
  const t0 = performance.now()
  const m = new Map<number, number>()
  let acc = 0
  for (let i = 0; i < 200_000; i++) {
    m.set(i * 7, i)
    acc += Math.sqrt(i) * (m.get(((i * 13) % (i + 1)) * 7) ?? 1)
  }
  if (acc < 0) console.log(acc)
  return performance.now() - t0
}
let bestCalibration = Infinity
const loadFactor = () => {
  const now = Math.min(calibrationMs(), calibrationMs())
  bestCalibration = Math.min(bestCalibration, now)
  return Math.min(4, Math.max(1, now / bestCalibration))
}
for (let i = 0; i < 3; i++) loadFactor()

/**
 * Time `run`; if it exceeds `limit`, call `reset` (undo), and measure once more against the
 * limit scaled by the current load factor. Returns the accepted time.
 */
function budgeted(label: string, limit: number, run: () => void, reset?: () => void): number {
  let ms = time(run)
  if (ms >= limit) {
    reset?.()
    const factor = loadFactor()
    const retry = time(run)
    console.log(`${label}: ${ms.toFixed(0)}ms over ${limit}ms; retried under load x${factor.toFixed(2)}: ${retry.toFixed(0)}ms`)
    ms = retry
    expect(ms, `${label} (retry, limit scaled x${factor.toFixed(2)})`).toBeLessThan(limit * factor)
  }
  return ms
}

describe(`engine performance (${ROWS} rows x 20 cols, ${ROWS * 4} formulas)`, { timeout: 120_000 }, () => {
  const wb = build(ROWS)
  const s = wb.sheets[0]
  // Thresholds scale with the sheet; the big run uses the review's targets.
  const scale = ROWS / 200_000

  it('rebuilds (parse + dependency graph + full recalc) quickly', () => {
    const rebuildMs = budgeted('rebuild', Math.max(1500, 5000 * scale * 2), () => createEngine(wb))
    console.log(`rebuild: ${rebuildMs.toFixed(0)}ms`)
    expect(s.getValue(ROWS - 1, 19)).toBeGreaterThan(0)
  })

  it('recalculates a single edit feeding the whole chain quickly', () => {
    const before = s.getValue(ROWS - 1, 19) as number
    const ms = budgeted('single edit through chain', Math.max(300, 150 * scale * 3), () => cmd.setCellInput(wb, s.id, 0, 0, '1001'), () => wb.undo())
    console.log(`single edit through ${ROWS}-cell chain: ${ms.toFixed(0)}ms`)
    expect(s.getValue(ROWS - 1, 19)).toBe(before + 1001 - 0)
    const local = budgeted('single edit, no dependents', 50, () => cmd.setCellInput(wb, s.id, ROWS - 1, 5, '3'), () => wb.undo())
    console.log(`single edit, no dependents: ${local.toFixed(1)}ms`)
  })

  it('inserts a row without re-tokenizing / rebuilding everything twice', () => {
    const last = s.getValue(ROWS - 1, 19)
    const evaluations = () => (wb.engine && 'evaluations' in wb.engine ? (wb.engine.evaluations as number) : 0)
    let evals = evaluations()
    const ms = budgeted('insert row', Math.max(1500, 2000 * scale * 3), () => {
      evals = evaluations()
      cmd.insertRows(wb, s.id, 100, 1)
    }, () => wb.undo())
    console.log(`insert row: ${ms.toFixed(0)}ms`)
    // Cached values move with their cells: nothing on this sheet needs re-evaluating.
    expect(evaluations() - evals).toBeLessThan(100)
    expect(s.getCell(ROWS, 19)?.formula).toBe(`T${ROWS}+Q${ROWS + 1}`)
    expect(s.getValue(ROWS, 19)).toBe(last)
    const undo = time(() => wb.undo())
    console.log(`undo insert row: ${undo.toFixed(0)}ms`)
    expect(s.getCell(ROWS - 1, 19)?.formula).toBe(`T${ROWS - 1}+Q${ROWS}`)
  })
})

/**
 * Safety-net triage F (seed 72): a 4,098-row running total crossing the 4096-row storage block,
 * with an OFFSET formula at the top of the summed column, made every later edit take ~2.3 s
 * (v1 ~170 ms on this machine). Fixed by the sum cache / physical map work; edits that feed the
 * chain now take ~100 ms (groups off) and ~20 ms (groups on).
 */
describe('running total across the 4096-row block with an OFFSET at its top (triage F)', { timeout: 60_000 }, () => {
  it('keeps every edit well under 500 ms', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    const n = 4098
    for (let r = 0; r < n; r += Math.floor(n / 24)) cmd.setCellInput(wb, s.id, r, 0, String(r % 20))
    cmd.setCellInput(wb, s.id, 0, 1, '=SUM($A$1:A1)')
    fillDown(wb, s.id, { start: { row: 0, col: 1 }, end: { row: n - 1, col: 1 } })
    budgeted('OFFSET at the top of the chain', 500, () => cmd.setCellInput(wb, s.id, 0, 0, '=SUM(OFFSET(C$5,0,0,3,2))'), () => wb.undo())
    const total = () => s.getValue(n - 1, 1) as number
    const base = total()
    for (let i = 1; i <= 3; i++) {
      budgeted('edit inside the chain', 500, () => cmd.setCellInput(wb, s.id, 19, 0, String(100 * i)), () => wb.undo())
      budgeted('edit the OFFSET target', 500, () => cmd.setCellInput(wb, s.id, 5, 2, String(i)), () => wb.undo())
      budgeted('unrelated edit', 50, () => cmd.setCellInput(wb, s.id, 9, 25, String(i)), () => wb.undo())
      budgeted('insert row', 500, () => cmd.insertRows(wb, s.id, 10, 1), () => wb.undo())
      wb.undo()
    }
    // A20 (empty before) ends at 300; C6 = 3 feeds A1 through the OFFSET.
    expect(s.getValue(0, 0)).toBe(3)
    expect(total()).toBe(base + 300 + 3)
  })
})

/**
 * Diff fast-tier seeds 590 / 697: 4,092–4,094-row formula runs crossing the 4096-row block
 * (a running total and a same-row product) beside OFFSET / INDIRECT readers, a non-dyadic value
 * in the summed column (the sum cache cannot be exact: every member scans), then edits, band edits
 * at the block boundary and their undo. Those seeds took 17–39 s, all of it in the diff harness
 * (now fixed); the engine's own ops take ~0.2–0.45 s per seed. This guards the engine side.
 */
describe('4,096-row runs beside OFFSET / INDIRECT readers (diff seeds 590 / 697)', { timeout: 60_000 }, () => {
  it('keeps every op well under 300 ms', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    const id = s.id
    const n = 4094
    const t0 = performance.now()
    for (let r = 0; r < n; r += 170) cmd.setCellInput(wb, id, r, 0, String(r % 19))
    cmd.setCellInput(wb, id, 2, 0, '0.19')
    cmd.setCellInput(wb, id, 8, 5, '=AND(COUNTIF(E$2:G2,"=apple"),0.19&SUM(OFFSET(G4,0,0,2,3)))')
    cmd.setCellInput(wb, id, 3, 4, '=INDIRECT("F"&9)')
    cmd.setCellInput(wb, id, 0, 1, '=SUM($A$1:A1)')
    budgeted('fill a running total down 4,094 rows', 1000, () => fillDown(wb, id, { start: { row: 0, col: 1 }, end: { row: n - 1, col: 1 } }))
    cmd.setCellInput(wb, id, 0, 2, '=A1*2')
    budgeted('fill a product down 4,092 rows', 1000, () => fillDown(wb, id, { start: { row: 0, col: 2 }, end: { row: n - 3, col: 2 } }))
    const total = () => s.getValue(n - 1, 1) as number
    const base = total()
    for (let i = 1; i <= 2; i++) {
      budgeted('formula into the summed column', 300, () => cmd.setCellInput(wb, id, 6, 0, '=AND(UNIQUE($G1:$G$1),A10)'), () => wb.undo())
      budgeted('undo it', 300, () => wb.undo(), () => wb.redo())
      budgeted('edit inside the chain', 300, () => cmd.setCellInput(wb, id, 3000, 0, String(i)), () => wb.undo())
      budgeted('edit the OFFSET target', 300, () => cmd.setCellInput(wb, id, 3, 6, String(i)), () => wb.undo())
      budgeted('insert rows at the block boundary', 300, () => cmd.insertRows(wb, id, 4095, 2), () => wb.undo())
      budgeted('undo the insert', 300, () => wb.undo(), () => wb.redo())
      budgeted('delete rows across the run end', 300, () => cmd.deleteRows(wb, id, n - 2, 3), () => wb.undo())
      budgeted('undo the delete', 300, () => wb.undo(), () => wb.redo())
      wb.undo() // the OFFSET target edit
      wb.undo() // the chain edit
    }
    expect(Math.abs(total() - base)).toBeLessThan(1e-9)
    expect(s.getValue(n - 3, 2)).toBe(2 * ((s.getValue(n - 3, 0) as number) ?? 0))
    const ms = performance.now() - t0
    console.log(`4,096-row runs + OFFSET / INDIRECT: ${ms.toFixed(0)}ms in all`)
    expect(ms).toBeLessThan(10_000)
  })
})

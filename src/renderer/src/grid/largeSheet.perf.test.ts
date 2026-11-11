/**
 * Large-sheet regression tests: the operations that run on every edit / keypress / frame must not
 * scan the whole sheet. Thresholds are deliberately generous (CI machines vary); they catch
 * accidental O(cells) work, not small slowdowns. 100k rows x 10 columns = 1M cells.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { buildAxes } from './layout'
import { drawGrid, LIGHT_THEME } from './render'
import { CfEvaluator } from './cf'
import { currentRegion, findDataEdge } from './selection'
import { selectionStats, statsCost, statsJob, SYNC_BUDGET } from '../statusbar/selectionStats'
import { addSparklines } from '@core/commands/sparklines'
import { buildScene } from '@core/charts/scene'
import type { ChartData } from '@core/charts/data'

const ROWS = 100_000
const COLS = 10

function bigWorkbook(): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < ROWS; r++) for (let c = 0; c < COLS; c++) wb.setCell(s.id, r, c, { value: c < 8 ? (r * 7 + c) % 1000 : `t${r % 100}` })
  })
  return wb
}

const time = (fn: () => unknown) => {
  const t0 = performance.now()
  fn()
  return performance.now() - t0
}

function fakeCtx(): CanvasRenderingContext2D {
  const noop = () => {}
  const base: Record<string | symbol, unknown> = { measureText: (s: string) => ({ width: s.length * 7 }), createLinearGradient: () => ({ addColorStop: noop }) }
  return new Proxy(base, {
    get: (t, p) => (p in t ? t[p] : noop),
    set: (t, p, v) => ((t[p] = v), true)
  }) as unknown as CanvasRenderingContext2D
}

describe('large sheet (1M cells)', () => {
  const wb = bigWorkbook()
  const s = wb.sheets[0]

  it('usedRange is O(1) after edits', () => {
    expect(s.usedRange()).toEqual({ start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: COLS - 1 } })
    cmd.setCellInput(wb, s.id, 5, 3, '42')
    cmd.setCellInput(wb, s.id, ROWS + 10, 2, 'x')
    let used = null
    const ms = time(() => {
      for (let i = 0; i < 1000; i++) used = s.usedRange()
    })
    expect(used).toEqual({ start: { row: 0, col: 0 }, end: { row: ROWS + 10, col: COLS - 1 } })
    expect(ms).toBeLessThan(50)
    // Deleting the edge cell shrinks it again (lazy rescan).
    wb.undo()
    expect(s.usedRange()!.end.row).toBe(ROWS - 1)
  })

  it('Ctrl+A current region covers the whole block quickly', () => {
    let region = null
    const ms = time(() => (region = currentRegion(s, { row: 50, col: 3 })))
    expect(region).toEqual({ start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: COLS - 1 } })
    expect(ms).toBeLessThan(1500)
  })

  it('Ctrl+Arrow jumps without scanning every cell', () => {
    const hidden = { rowHidden: () => false, colHidden: () => false }
    let target = null
    const ms = time(() => {
      target = findDataEdge(s, { row: 0, col: 2 }, 1, 0, hidden)
      findDataEdge(s, { row: ROWS - 1, col: 15 }, -1, 0, hidden)
      findDataEdge(s, { row: 10, col: 9 }, 0, 1, hidden)
    })
    expect(target).toEqual({ row: ROWS - 1, col: 2 })
    expect(ms).toBeLessThan(800)
  })

  it('selection stats: exact, and big selections are time-sliced', () => {
    const col = [{ start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 0 } }]
    const st = selectionStats(s, col)
    expect(st.count).toBe(ROWS)
    const all = [{ start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } }]
    expect(statsCost(s, all)).toBeGreaterThan(SYNC_BUDGET)
    const job = statsJob(s, all)
    let slices = 0
    const ms = time(() => {
      while (!job.step(50_000)) slices++
    })
    expect(slices).toBeGreaterThan(5)
    expect(job.stats.count).toBe(ROWS * COLS)
    expect(job.stats.numCount).toBe(ROWS * 8)
    expect(ms).toBeLessThan(3000)
  })

  it('a grid frame deep in the sheet stays cheap', () => {
    const { rows, cols } = buildAxes(s, 1, 1)
    const ctx = fakeCtx()
    const cf = new CfEvaluator(wb, s)
    addSparklines(wb, s.id, 'line', `A${ROWS / 2}:H${ROWS / 2 + 39}`, { start: { row: ROWS / 2 - 1, col: 11 }, end: { row: ROWS / 2 + 38, col: 11 } })
    const vp = { geom: { rows, cols, zoom: 1, headerW: 50, headerH: 20, frozenRows: 1, frozenCols: 1 }, width: 1600, height: 1000, scrollX: 0, scrollY: rows.offset(ROWS / 2) }
    const sel = { active: { row: 0, col: 0 }, ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] }
    const frame = () => drawGrid(ctx, { wb, sheet: s, vp, theme: LIGHT_THEME, selection: sel, showFormulas: false, editingCell: null, cf, now: 0, filterButtons: null })
    frame()
    const ms = time(() => {
      for (let i = 0; i < 10; i++) {
        vp.scrollY += 777
        frame()
      }
    })
    expect(ms / 10).toBeLessThan(60)
  })

  it('a 100k-point chart scene is bounded', () => {
    const n = 100_000
    const data: ChartData = { categories: Array.from({ length: n }, (_, i) => String(i)), series: [{ name: 's', values: Array.from({ length: n }, (_, i) => Math.sin(i / 100)), color: '#4472C4', type: 'line', secondary: false }], numericCategories: true }
    let shapes = 0
    const ms = time(() => (shapes = buildScene({ id: 'c', type: 'line', series: [{ values: 'A1:A2' }], anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } }, data, 480, 288).shapes.length))
    expect(shapes).toBeLessThan(500)
    expect(ms).toBeLessThan(1500)
  })
})

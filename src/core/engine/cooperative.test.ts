/** rebuildAsync: a large graph built in short slices, with edits made meanwhile. */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, getEngine, setLoadHint, type BuildProgress } from '.'

function big(rows: number): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) {
      wb.setCell(s.id, r, 0, { value: r })
      wb.setCell(s.id, r, 1, { value: null, formula: `A${r + 1}*2` })
      wb.setCell(s.id, r, 2, { value: null, formula: r ? `C${r}+B${r + 1}` : 'B1' })
    }
  })
  return wb
}

describe('cooperative rebuild', () => {
  it('builds in short slices, reports progress and applies edits made during the build', async () => {
    const rows = 30_000
    const wb = big(rows)
    const s = wb.sheets[0]
    const progress: BuildProgress[] = []
    const eng = createEngine(wb, {})
    // second build, cooperative, from the cached values just computed
    let longest = 0
    let slices = 0
    const orig = performance.now.bind(performance)
    void orig
    const p = eng.rebuildAsync({ trustCachedValues: true, budgetMs: 8, onProgress: (x) => progress.push(x) })
    // an edit while building: queued, applied afterwards
    cmd.setCellInput(wb, s.id, 0, 0, '1000')
    let t = performance.now()
    const tick = setInterval(() => {
      const now = performance.now()
      longest = Math.max(longest, now - t)
      t = now
      slices++
    }, 0)
    await p
    clearInterval(tick)
    expect(progress.length).toBeGreaterThan(3)
    expect(progress.at(-1)!.phase).toBe('done')
    expect(progress.some((x) => x.phase === 'graph')).toBe(true)
    expect(slices).toBeGreaterThan(1)
    // the queued edit was applied and propagated through the chain
    expect(s.getValue(0, 1)).toBe(2000)
    const sum = (n: number) => (n * (n - 1)) / 2
    expect(s.getValue(rows - 1, 2)).toBe(2 * (sum(rows) - 0 + 1000))
    // (a stall detector, tolerant of a loaded machine: slices are ~8-10 ms on a dev machine; the
    // relative bound in the next test is the precise one)
    expect(longest).toBeLessThan(250)
  })

  it('never blocks the event loop for long, in any phase (untrusted build, 120k formulas)', async () => {
    const wb = big(60_000)
    const eng = createEngine(wb, {})
    let longest = 0
    let t = performance.now()
    const tick = setInterval(() => {
      const now = performance.now()
      longest = Math.max(longest, now - t)
      t = now
    }, 0)
    const t0 = performance.now()
    await eng.rebuildAsync({ trustCachedValues: false, budgetMs: 4 })
    const total = performance.now() - t0
    clearInterval(tick)
    // Every phase is sliced. Machine-independent check: the longest pause is a small share of the
    // whole build (~6% on a dev machine: 13 of 200 ms; one unsliced phase, e.g. the cycle
    // detection, is ~18%), with a floor for timer and GC noise.
    expect(longest).toBeLessThan(Math.max(20, 0.12 * total))
    expect(wb.sheets[0].getValue(59_999, 1)).toBe(119_998)
  })

  it('createEngine with a cooperative load hint returns at once and resolves whenReady', async () => {
    const wb = big(5_000)
    createEngine(wb)
    const values = wb.sheets[0].getValue(4_999, 2)
    const wb2 = big(5_000)
    // copy cached values as an importer would leave them
    for (let r = 0; r < 5_000; r++) for (const c of [1, 2]) wb2.sheets[0].getCell(r, c)!.value = wb.sheets[0].getValue(r, c)
    setLoadHint(wb2, { trustCachedValues: true, cooperative: true })
    const eng = createEngine(wb2)
    await eng.whenReady
    expect(wb2.sheets[0].getValue(4_999, 2)).toBe(values)
    cmd.setCellInput(wb2, wb2.sheets[0].id, 0, 0, '7')
    expect(wb2.sheets[0].getValue(4_999, 2)).toBe((values as number) + 14)
    expect(getEngine(wb2)).toBe(eng)
  })
})

describe('cancelBuild', () => {
  it('keeps edits made during the build: the state says cancelled, and the next recalculate makes the graph valid', async () => {
    const rows = 2_000
    const wb = big(rows)
    const s = wb.sheets[0]
    const eng = createEngine(wb)
    const p = eng.rebuildAsync({ trustCachedValues: true, budgetMs: 8 })
    expect(eng.buildState).toBe('building')
    cmd.setCellInput(wb, s.id, 0, 0, '123')
    eng.cancelBuild()
    await p
    expect(eng.buildState).toBe('cancelled')
    eng.recalculate()
    expect(eng.buildState).toBe('ready')
    expect(s.getValue(0, 1)).toBe(246)
    const sum = (n: number) => (n * (n - 1)) / 2
    expect(s.getValue(rows - 1, 2)).toBe(2 * (sum(rows) + 123))
  })

  it('an edit after the cancel rebuilds and applies the queued edits too', async () => {
    const wb = big(1_000)
    const s = wb.sheets[0]
    const eng = createEngine(wb)
    const p = eng.rebuildAsync({ trustCachedValues: true, budgetMs: 8 })
    cmd.setCellInput(wb, s.id, 0, 0, '123')
    eng.cancelBuild()
    await p
    cmd.setCellInput(wb, s.id, 1, 0, '10')
    expect(eng.buildState).toBe('ready')
    expect(s.getValue(0, 1)).toBe(246)
    expect(s.getValue(1, 1)).toBe(20)
    expect(s.getValue(1, 2)).toBe(266)
  })

  it('a rebuild that supersedes a running trusted build still applies its queued edits', async () => {
    const wb = big(1_000)
    const s = wb.sheets[0]
    const eng = createEngine(wb)
    void eng.rebuildAsync({ trustCachedValues: true, budgetMs: 8 })
    cmd.setCellInput(wb, s.id, 0, 0, '5')
    eng.rebuild({ trustCachedValues: true })
    expect(eng.buildState).toBe('ready')
    expect(s.getValue(0, 1)).toBe(10)
    expect(s.getValue(1, 2)).toBe(12)
  })
})

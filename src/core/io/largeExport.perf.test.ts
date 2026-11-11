/**
 * Large-save regression test (generous thresholds): the streaming writer must keep memory bounded
 * and the event loop responsive, and produce a workbook that opens again.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { exportXlsx, importXlsx } from './xlsx'

describe('large export', () => {
  it('saves 400k cells cooperatively', async () => {
    const ROWS = 40_000
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.loadWithoutRollback(() => {
      for (let r = 0; r < ROWS; r++) {
        for (let c = 0; c < 7; c++) wb.setCell(s.id, r, c, { value: r * 10 + c })
        wb.setCell(s.id, r, 7, { value: `row ${r}` })
        wb.setCell(s.id, r, 8, { value: 2 * r, formula: `A${r + 1}*2` })
        wb.setCell(s.id, r, 9, { value: r % 2 === 0 })
      }
    })
    let last = performance.now()
    let longest = 0
    let ticks = 0
    let on = true
    const probe = () => {
      const now = performance.now()
      longest = Math.max(longest, now - last)
      last = now
      ticks++
      if (on) setTimeout(probe, 0)
    }
    setTimeout(probe, 0)
    const t0 = performance.now()
    const bytes = await exportXlsx(wb)
    on = false
    const ms = performance.now() - t0
    expect(ms).toBeLessThan(30_000)
    expect(ticks).toBeGreaterThan(20)
    expect(longest).toBeLessThan(1500)
    const back = await importXlsx(bytes)
    const t = back.sheets[0]
    expect(t.cells.size).toBe(ROWS * 10)
    expect(t.getValue(ROWS - 1, 7)).toBe(`row ${ROWS - 1}`)
    expect(t.getCell(ROWS - 1, 8)?.formula).toBe(`A${ROWS}*2`)
    expect(t.getValue(1, 9)).toBe(false)
  }, 120_000)
})

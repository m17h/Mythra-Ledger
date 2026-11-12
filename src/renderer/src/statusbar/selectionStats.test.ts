import { afterEach, describe, expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { MAX_COLS, parseRange } from '@core/model/address'
import { selectionStats, statsJob } from './selectionStats'

afterEach(() => vi.restoreAllMocks())
describe('sub-millisecond statistics jobs', () => {
  it('reads dense typed cells without calling the promoting Map.get facade', () => {
    const sheet = new Workbook().sheets[0]
    sheet.loadColumns(0, [{ col: 0, tags: new Uint8Array(2000).fill(2), nums: new Float64Array(2000).fill(3) }])
    const get = vi.spyOn(sheet.cells, 'get').mockImplementation(() => { throw new Error('promoted') })
    expect(selectionStats(sheet, [parseRange('A1:A2000')!]).sum).toBe(6000)
    expect(get).not.toHaveBeenCalled()
  })
  it('can pause inside a very wide row and resume without duplicates or omissions', () => {
    const sheet = new Workbook().sheets[0]
    for (let col = 0; col < MAX_COLS; col++) sheet.cells.set(col, { value: col })
    const range = [parseRange('A1:XFD1')!]
    const job = statsJob(sheet, range)
    let calls = 0
    vi.spyOn(performance, 'now').mockImplementation(() => ++calls / 10)
    expect(job.step(Infinity, 0.75)).toBe(false)
    expect(job.stats.count).toBeLessThan(200)
    // A cell budget can also end in the middle of a row.
    while (!job.step(13)) { /* drain */ }
    expect(job.stats).toEqual(selectionStats(sheet, range))
    expect(job.stats.count).toBe(MAX_COLS)
  })

  it('checks deadlines while scanning sparse storage and deduplicates overlaps/hidden cells', () => {
    const sheet = new Workbook().sheets[0]
    for (let row = 0; row < 100; row++) sheet.cells.set(row * MAX_COLS, { value: row })
    sheet.cells.set(99 * MAX_COLS + 100, { value: 'text' })
    sheet.hiddenRows.add(5)
    const ranges = [parseRange('A1:CZ100')!, parseRange('A1:A10')!]
    const job = statsJob(sheet, ranges)
    let calls = 0
    vi.spyOn(performance, 'now').mockImplementation(() => ++calls / 10)
    expect(job.step(Infinity, 0.3)).toBe(false)
    while (!job.step(7)) { /* drain */ }
    expect(job.stats).toEqual(selectionStats(sheet, ranges))
    expect(job.stats.count).toBe(100)
    expect(job.stats.numCount).toBe(99)
    expect(job.stats.sum).toBe(4945)
  })
})

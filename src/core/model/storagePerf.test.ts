/**
 * Coarse performance guards for the store (relative bounds, so a loaded machine does not flake):
 * a regression that makes a per-cell path superlinear (e.g. a registry every get touches) shows up
 * as a factor of tens, far past these limits.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { SNAP_NUM } from './sheet'

const ms = (fn: () => void): number => {
  const best: number[] = []
  for (let k = 0; k < 3; k++) {
    const t = performance.now()
    fn()
    best.push(performance.now() - t)
  }
  return Math.min(...best)
}

function typedSheet(rows: number, cols: number) {
  const wb = new Workbook()
  const s = wb.sheets[0]
  const tags = new Uint8Array(rows).fill(SNAP_NUM)
  for (let c = 0; c < cols; c++) s.loadColumns(0, [{ col: c, tags, nums: Float64Array.from({ length: rows }, (_, i) => i * cols + c) }])
  return s
}

describe('store performance guards', () => {
  it('snapshotBlock of a full 4096 x 20 typed block costs about a peek pass', () => {
    const s = typedSheet(4096, 20)
    let sink = 0
    const peek = ms(() => {
      for (let r = 0; r < 4096; r++) for (let c = 0; c < 20; c++) sink += s.cells.peek(r * 16384 + c) ? 1 : 0
    })
    const snap = ms(() => {
      sink += s.snapshotBlock(0).keys.length
    })
    expect(sink).toBeGreaterThan(0)
    expect(snap).toBeLessThan(Math.max(25, 10 * peek))
  })

  it('get over many typed cells stays linear (promotion is cheap)', () => {
    const rows = 100_000
    const s = typedSheet(rows, 4)
    let sink = 0
    const peek = ms(() => {
      for (let r = 0; r < rows; r++) for (let c = 0; c < 4; c++) sink += s.cells.peek(r * 16384 + c) ? 1 : 0
    })
    const t = performance.now()
    for (let r = 0; r < rows; r++) for (let c = 0; c < 4; c++) sink += s.getCell(r, c) ? 1 : 0
    const get = performance.now() - t
    expect(sink).toBeGreaterThan(0)
    expect(get).toBeLessThan(Math.max(150, 15 * peek))
  })
})

describe('single-column range iteration is lazy', () => {
  it('the first cell of a 1M-row column comes without walking the column', () => {
    const s = typedSheet(1_000_000, 1)
    const t = performance.now()
    const it = s.cellsInRange({ start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 0 } })
    const first = it.next()
    const firstMs = performance.now() - t
    expect(first.value?.[0]).toEqual({ row: 0, col: 0 })
    let n = 1
    for (const _ of it) n++
    expect(n).toBe(1_000_000)
    expect(firstMs).toBeLessThan(20)
  })

  it('yields the same cells in row order after rows were reordered', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    for (let r = 0; r < 50; r += 3) wb.setCell(s.id, r, 2, { value: r })
    wb.insertBand(s.id, 'row', 10, 5)
    wb.deleteBand(s.id, 'row', 0, 2)
    const rows = [...s.cellsInRange({ start: { row: 0, col: 2 }, end: { row: 1_048_575, col: 2 } })].map(([a, c]) => [a.row, c.value])
    const expected: [number, unknown][] = []
    s.cells.forEachInColumn(2, (row, c) => expected.push([row, c.value]))
    expect(rows).toEqual(expected)
    expect(rows.length).toBe(16) // 17 cells, one deleted with row 1
  })
})

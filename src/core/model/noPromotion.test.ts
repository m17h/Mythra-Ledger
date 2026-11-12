import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import type { Sheet } from './sheet'
import * as cmd from '../commands'

const objects = (s: Sheet) => {
  let n = 0
  s.cells.forEachObject(() => n++)
  return n
}

function numeric(rows = 400, cols = 20) {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) wb.setCell(s.id, r, c, { value: r * cols + c })
  })
  return { wb, s }
}

describe('read paths keep typed cells typed', () => {
  it('dense cellsInRange, no-op writes, clipboard snapshots and sort keys promote nothing', () => {
    const { wb, s } = numeric()
    expect(objects(s)).toBe(0)
    for (let i = 0; i < 50; i++) for (const [, c] of s.cellsInRange({ start: { row: 0, col: 0 }, end: { row: 39, col: 19 } })) void c.value
    expect(objects(s)).toBe(0)
    wb.setCell(s.id, 3, 3, { value: 63 }) // same data: a no-op
    cmd.setCellInput(wb, s.id, 4, 4, '84') // same data again
    expect(objects(s)).toBe(0)
    const clip = cmd.snapshotRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 99, col: 19 } })
    expect(clip.cells[1][1]?.value).toBe(21)
    cmd.pasteRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 99, col: 19 } }, clip, 'values') // writes identical data
    expect(objects(s)).toBe(0)
    cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 399, col: 19 } }, [{ col: 0, descending: true }])
    expect(s.getValue(0, 0)).toBe(399 * 20)
    expect(objects(s)).toBe(0)
  })

  it('cellsInRange snapshots of typed cells do not write through', () => {
    const { s } = numeric(10, 2)
    for (const [, c] of s.cellsInRange({ start: { row: 0, col: 0 }, end: { row: 9, col: 1 } })) (c as { value: unknown }).value = 'changed'
    expect(s.getValue(0, 0)).toBe(0)
  })
})

describe('cells handed out by get keep their identity', () => {
  it('writing a promoted cell back keeps it the stored object', () => {
    const { s } = numeric(4, 1)
    const c = s.getCell(2, 0)!
    s.cells.set(2 * 16384, c) // e.g. an importer re-storing what it read
    expect(s.getCell(2, 0)).toBe(c)
    c.value = 99
    s.cells.noteWrite(2 * 16384)
    expect(s.getValue(2, 0)).toBe(99)
  })

  it('sorting moves promoted cells as themselves', () => {
    const { wb, s } = numeric(6, 1)
    const c = s.getCell(5, 0)!
    cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 5, col: 0 } }, [{ col: 0, descending: true }])
    expect(s.getCell(0, 0)).toBe(c)
    wb.undo()
    expect(s.getCell(5, 0)).toBe(c)
  })
})

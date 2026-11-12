import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { SNAP_NUM } from './sheet'
import { MAX_COLS, MAX_ROWS } from './address'

describe('coordinates are validated before storage is touched', () => {
  it('setCell / style / notes outside the sheet throw instead of aliasing another cell', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, 1, 0, { value: 'A2' })
    expect(() => wb.setCell(s.id, 0, MAX_COLS, { value: 'x' })).toThrow(RangeError)
    expect(() => wb.setCell(s.id, -1, 0, { value: 'x' })).toThrow(RangeError)
    expect(() => wb.setCell(s.id, MAX_ROWS, 0, { value: 'x' })).toThrow(RangeError)
    expect(() => wb.setCell(s.id, 0.5, 0, { value: 'x' })).toThrow(RangeError)
    expect(() => wb.setCellStyleId(s.id, 0, MAX_COLS, 1)).toThrow(RangeError)
    expect(() => wb.setComment(s.id, 0, MAX_COLS, { author: 'a', text: 'x' })).toThrow(RangeError)
    expect(() => wb.setHyperlink(s.id, 0, -1, { target: 'x' } as never)).toThrow(RangeError)
    expect(() => wb.setRowHeight(s.id, MAX_ROWS, 30)).toThrow(RangeError)
    expect(() => wb.setColStyle(s.id, -1, 1)).toThrow(RangeError)
    expect(s.getValue(1, 0)).toBe('A2')
    expect(s.getCell(0, MAX_COLS)).toBeUndefined()
    expect(s.comments.size).toBe(0)
  })

  it('a failed insert at a negative index does not lose the row it would push off', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, MAX_ROWS - 1, 0, { value: 'last' })
    expect(() => wb.insertBand(s.id, 'row', -1, 1)).toThrow(RangeError)
    expect(() => s.insertLines('row', -1, new Int32Array(1))).toThrow(RangeError)
    expect(() => s.removeLines('col', MAX_COLS, 1, new Int32Array(1))).toThrow(RangeError)
    expect(s.getValue(MAX_ROWS - 1, 0)).toBe('last')
    expect(s.cells.size).toBe(1)
  })

  it('loadColumns / loadCells reject overflowing input before loading anything', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const tags = new Uint8Array([SNAP_NUM, SNAP_NUM])
    const nums = new Float64Array([1, 2])
    expect(() => s.loadColumns(0, [{ col: 0, tags, nums }, { col: MAX_COLS, tags, nums }])).toThrow(RangeError)
    expect(() => s.loadColumns(MAX_ROWS - 1, [{ col: 0, tags, nums }])).toThrow(RangeError)
    expect(() => s.loadCells([0, -5], [{ value: 1 }, { value: 2 }])).toThrow(RangeError)
    expect(s.cells.size).toBe(0)
    s.loadColumns(MAX_ROWS - 2, [{ col: MAX_COLS - 1, tags, nums }])
    expect(s.getValue(MAX_ROWS - 1, MAX_COLS - 1)).toBe(2)
  })
})

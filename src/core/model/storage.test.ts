import { describe, expect, it } from 'vitest'
import { Workbook, type ChangeSet } from './workbook'
import { CellMap, Order, SNAP_ERR, SNAP_NUM, SNAP_SPILLED, SNAP_STR, SNAP_TRUE, Sheet } from './sheet'
import { cellKey, MAX_COLS, MAX_ROWS } from './address'
import * as cmd from '../commands'
import type { Cell } from './types'

describe('Order (permanent line ids)', () => {
  it('starts as the identity and keeps ids through insert / remove / move', () => {
    const o = new Order(10)
    expect(o.isIdentity).toBe(true)
    expect(o.id(3)).toBe(3)
    const fresh = o.allocate(2)
    const dropped = o.insert(2, fresh)
    expect([...dropped]).toEqual([8, 9])
    expect([...o.slice(0, 10)]).toEqual([0, 1, 10, 11, 2, 3, 4, 5, 6, 7])
    expect(o.pos(2)).toBe(4)
    expect(o.pos(9)).toBe(-1)
    const removed = o.remove(2, 2, dropped)
    expect([...removed]).toEqual([10, 11])
    expect([...o.slice(0, 10)]).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8, 9])
    expect(o.pos(10)).toBe(-1)
    o.move(0, 2, 5)
    expect([...o.slice(0, 10)]).toEqual([2, 3, 4, 5, 6, 0, 1, 7, 8, 9])
    for (let i = 0; i < 10; i++) expect(o.pos(o.id(i))).toBe(i)
  })
})

describe('structural edits are id operations', () => {
  it('insert/delete rows keep cells, styles and notes on their lines through undo/redo', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.transact('seed', () => {
      for (let r = 0; r < 50; r++) wb.setCell(s.id, r, 1, { value: r })
      wb.setRowHeight(s.id, 10, 33)
      wb.setRowHidden(s.id, 11, true)
      wb.setComment(s.id, 12, 1, { text: 'note' })
    })
    const id10 = s.rowId(10)
    const seen: ChangeSet[] = []
    wb.on((cs) => seen.push(cs))
    cmd.insertRows(wb, s.id, 5, 3)
    expect(s.getValue(13, 1)).toBe(10)
    expect(s.rowHeight(13)).toBe(33)
    expect(s.hiddenRows.has(14)).toBe(true)
    expect(s.comments.get(cellKey(15, 1))?.text).toBe('note')
    expect(s.rowPos(id10)).toBe(13)
    const ins = seen[0].structural.find((c) => c.kind === 'insertRows')!
    expect(ins.kind === 'insertRows' && ins.ids?.length).toBe(3)
    cmd.deleteRows(wb, s.id, 10, 5)
    expect(s.rowPos(id10)).toBe(-1)
    expect(s.getValue(10, 1)).toBe(12)
    expect(s.cells.size).toBe(45)
    wb.undo()
    expect(s.rowPos(id10)).toBe(13)
    expect(s.getValue(13, 1)).toBe(10)
    expect(s.cells.size).toBe(50)
    wb.undo()
    expect(s.getValue(10, 1)).toBe(10)
    expect(s.rowHeight(10)).toBe(33)
    expect(s.usedRange()).toEqual({ start: { row: 0, col: 1 }, end: { row: 49, col: 1 } })
    wb.redo()
    wb.redo()
    expect(s.getValue(10, 1)).toBe(12)
  })

  it('keeps an exact bounding box through edge deletes', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.transact('x', () => {
      wb.setCell(s.id, 2, 2, { value: 1 })
      wb.setCell(s.id, 9, 7, { value: 1 })
      wb.setCell(s.id, 5, 4, { value: 1 })
    })
    cmd.deleteRows(wb, s.id, 9, 1)
    expect(s.usedRange()).toEqual({ start: { row: 2, col: 2 }, end: { row: 5, col: 4 } })
    cmd.deleteCols(wb, s.id, 0, 3)
    expect(s.usedRange()).toEqual({ start: { row: 5, col: 1 }, end: { row: 5, col: 1 } })
    wb.undo()
    wb.undo()
    expect(s.usedRange()).toEqual({ start: { row: 2, col: 2 }, end: { row: 9, col: 7 } })
  })
})

describe('columnar cell store', () => {
  it('behaves like a Map with logical keys (random operations)', () => {
    const m = new CellMap()
    const ref = new Map<number, Cell>()
    let seed = 7
    const rnd = (n: number) => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n)
    for (let i = 0; i < 20000; i++) {
      const k = cellKey(rnd(9000), rnd(40))
      const op = rnd(10)
      if (op < 6) {
        const kind = rnd(5)
        const cell: Cell =
          kind === 0 ? { value: rnd(100) - 50.5 } : kind === 1 ? { value: 's' + rnd(30), styleId: rnd(3) || undefined } : kind === 2 ? { value: rnd(2) === 0 } : kind === 3 ? { value: null, formula: 'A1' } : { value: null, styleId: 4 }
        if (cell.styleId === undefined) delete cell.styleId
        m.set(k, cell)
        ref.set(k, cell)
      } else if (op < 9) {
        expect(m.delete(k)).toBe(ref.delete(k))
      } else {
        expect(m.get(k)).toEqual(ref.get(k))
      }
    }
    expect(m.size).toBe(ref.size)
    const sorted = [...ref].sort((a, b) => a[0] - b[0])
    expect([...m]).toEqual(sorted)
    let minR = Infinity, maxR = -1, minC = Infinity, maxC = -1
    for (const k of ref.keys()) {
      const r = Math.floor(k / MAX_COLS), c = k % MAX_COLS
      minR = Math.min(minR, r); maxR = Math.max(maxR, r); minC = Math.min(minC, c); maxC = Math.max(maxC, c)
    }
    expect(m.bounds()).toEqual({ start: { row: minR, col: minC }, end: { row: maxR, col: maxC } })
  })

  it('get() hands out a stable mutable object; peek()/valueAt() do not', () => {
    const m = new CellMap()
    m.set(5, { value: 3 })
    const p = m.peek(5)!
    p.value = 99
    expect(m.valueAt(0, 5)).toBe(3)
    const c = m.get(5)!
    expect(m.get(5)).toBe(c)
    c.value = 4
    expect(m.valueAt(0, 5)).toBe(4)
    expect(m.writeValue(5, 8)).toBe(true)
    expect(m.get(5)!.value).toBe(8)
    expect(m.writeValue(6, 1)).toBe(false)
  })
})

describe('incremental-save APIs', () => {
  it('blockRevision moves with writes in its band and with structural edits at or above it', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const r0 = s.blockRevision(0)
    const r2 = s.blockRevision(2)
    wb.setCell(s.id, 10, 0, { value: 1 })
    expect(s.blockRevision(0)).toBeGreaterThan(r0)
    expect(s.blockRevision(2)).toBe(r2)
    s.cells.writeValue(cellKey(10, 0), 5)
    const after = s.blockRevision(0)
    cmd.insertRows(wb, s.id, 9000, 1)
    expect(s.blockRevision(0)).toBe(after)
    expect(s.blockRevision(2)).toBeGreaterThan(r2)
  })

  it('snapshotBlock is a typed row-major copy and loadColumns reads it back', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.transact('x', () => {
      wb.setCell(s.id, 4100, 2, { value: 'hi', styleId: 3 })
      wb.setCell(s.id, 4097, 5, { value: 1.5 })
      wb.setCell(s.id, 4097, 1, { value: true })
      wb.setCell(s.id, 4098, 0, { value: null, formula: 'B4098*2' })
      wb.setCell(s.id, 4099, 0, { value: { type: 'error', code: '#N/A' } })
    })
    s.cells.set(cellKey(4099, 1), { value: 7, spillParent: { row: 4098, col: 0 } })
    const snap = s.snapshotBlock(1)
    const rows = [...snap.keys].map((k) => [Math.floor(k / MAX_COLS) + 4096, k % MAX_COLS])
    expect(rows).toEqual([[4097, 1], [4097, 5], [4098, 0], [4099, 0], [4099, 1], [4100, 2]])
    expect([...snap.tags]).toEqual([SNAP_TRUE, SNAP_NUM, 6, SNAP_ERR, SNAP_NUM, SNAP_STR])
    expect(snap.formulas[2]).toBe('B4098*2')
    expect(snap.strings[snap.nums[3]]).toBe('#N/A')
    expect(snap.strings[snap.nums[5]]).toBe('hi')
    expect(snap.styles[5]).toBe(3)
    expect(snap.flags[4]).toBe(SNAP_SPILLED)
    expect(s.snapshotBlock(0).keys.length).toBe(0)

    const t = new Sheet('t', 'T')
    t.loadColumns(4096, [
      { col: 1, tags: Uint8Array.from([0, SNAP_TRUE]) },
      { col: 2, tags: Uint8Array.from([0, 0, 0, 0, SNAP_STR]), strs: [, , , , 'hi'], styles: Uint32Array.from([0, 0, 0, 0, 3]) },
      { col: 0, tags: Uint8Array.from([0, 0, 6, SNAP_ERR]), strs: [, , , '#N/A'], formulas: [, , 'B4098*2'] }
    ])
    expect(t.getCell(4097, 1)).toEqual({ value: true })
    expect(t.getCell(4100, 2)).toEqual({ value: 'hi', styleId: 3 })
    expect(t.getCell(4098, 0)).toEqual({ value: null, formula: 'B4098*2' })
    expect(t.getValue(4099, 0)).toEqual({ type: 'error', code: '#N/A' })
  })

  it('bulkLoadCells refuses a workbook with history', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.bulkLoadCells(s.id, [cellKey(0, 0), cellKey(1, 0)], [{ value: 1 }, { value: 2 }])
    expect(s.getValue(1, 0)).toBe(2)
    wb.setCell(s.id, 2, 0, { value: 3 })
    expect(() => wb.bulkLoadCells(s.id, [0], [{ value: 1 }])).toThrow()
    expect(MAX_ROWS >> 12).toBe(Sheet.BLOCKS)
  })
})

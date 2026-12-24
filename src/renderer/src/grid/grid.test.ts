import { describe, expect, it } from 'vitest'
import { Axis } from '@core/model/axis'
import { cellRect, hitTest, scrollToReveal, visibleSpan, type Viewport } from './layout'
import { currentRegion, extendTo, findDataEdge, moveWithinSelection, selectionFocus, single, stepOverMerge, expandForMerges } from './selection'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'

describe('Axis', () => {
  const ax = new Axis(1_048_576, 20, [[2, 40], [5, 0], [6, 0]])
  it('computes offsets with overrides', () => {
    expect(ax.offset(0)).toBe(0)
    expect(ax.offset(2)).toBe(40)
    expect(ax.offset(3)).toBe(80)
    expect(ax.offset(7)).toBe(80 + 40 + 0 + 0) // rows 3,4 = 40; 5,6 hidden
    expect(ax.total).toBe(1_048_576 * 20 + 20 - 40)
  })
  it('finds index at pixel and skips hidden', () => {
    expect(ax.indexAt(0)).toBe(0)
    expect(ax.indexAt(39)).toBe(1)
    expect(ax.indexAt(41)).toBe(2)
    expect(ax.indexAt(79)).toBe(2)
    expect(ax.indexAt(120)).toBe(7)
    expect(ax.indexAt(1e12)).toBe(1_048_575)
    expect(ax.step(4, 1)).toBe(7)
    expect(ax.step(7, -1)).toBe(4)
  })
  it('is fast for huge counts', () => {
    const big = new Axis(1_048_576, 20, Array.from({ length: 5000 }, (_, i) => [i * 100, 30] as [number, number]))
    const t = performance.now()
    for (let i = 0; i < 10000; i++) big.indexAt(i * 1000)
    expect(performance.now() - t).toBeLessThan(500)
  })
})

function vp(scrollX = 0, scrollY = 0, frozenRows = 0, frozenCols = 0): Viewport {
  return {
    geom: { rows: new Axis(1000, 20, []), cols: new Axis(100, 64, []), zoom: 1, headerW: 40, headerH: 20, frozenRows, frozenCols },
    width: 800,
    height: 400,
    scrollX,
    scrollY
  }
}

describe('layout', () => {
  it('maps cells to rects and back', () => {
    const v = vp(64, 40)
    const r = cellRect(v, 5, 3)
    expect(r).toEqual({ x: 40 + 3 * 64 - 64, y: 20 + 5 * 20 - 40, w: 64, h: 20 })
    const h = hitTest(v, r.x + 5, r.y + 5)
    expect(h.zone).toBe('cell')
    expect([h.row, h.col]).toEqual([5, 3])
  })
  it('handles frozen panes', () => {
    const v = vp(0, 200, 2, 1)
    expect(cellRect(v, 0, 0).y).toBe(20)
    expect(cellRect(v, 2, 0).y).toBe(20 + 40 - 200 + 0)
    const h = hitTest(v, 45, 25)
    expect([h.row, h.col]).toEqual([0, 0])
    const h2 = hitTest(v, 45, 20 + 40 + 1)
    expect(h2.row).toBe(12)
    const span = visibleSpan(v)
    expect(span.rows.first).toBe(12)
  })
  it('detects header zones and resize handles', () => {
    const v = vp()
    expect(hitTest(v, 10, 10).zone).toBe('corner')
    const h = hitTest(v, 40 + 64 - 1, 10)
    expect(h.zone).toBe('colHeader')
    expect(h.resizeCol).toBe(0)
    expect(hitTest(v, 10, 20 + 20 + 1).resizeRow).toBe(0)
  })
  it('scrolls to reveal', () => {
    const v = vp()
    expect(scrollToReveal(v, 50, 0).scrollY).toBe(51 * 20 - (400 - 20))
    expect(scrollToReveal({ ...v, scrollY: 500 }, 3, 0).scrollY).toBe(60)
  })
})

describe('selection math', () => {
  const wb = new Workbook()
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2, 3, null, 5], [1], [1], [null], [1]])
  it('ctrl+arrow finds data edges', () => {
    expect(findDataEdge(s, { row: 0, col: 0 }, 0, 1)).toEqual({ row: 0, col: 2 })
    expect(findDataEdge(s, { row: 0, col: 2 }, 0, 1)).toEqual({ row: 0, col: 4 })
    expect(findDataEdge(s, { row: 0, col: 4 }, 0, 1)).toEqual({ row: 0, col: 16383 })
    expect(findDataEdge(s, { row: 0, col: 0 }, 1, 0)).toEqual({ row: 2, col: 0 })
    expect(findDataEdge(s, { row: 2, col: 0 }, 1, 0)).toEqual({ row: 4, col: 0 })
    expect(findDataEdge(s, { row: 4, col: 0 }, -1, 0)).toEqual({ row: 2, col: 0 })
    expect(findDataEdge(s, { row: 10, col: 10 }, -1, 0)).toEqual({ row: 0, col: 10 })
  })
  it('extends and reports focus', () => {
    const sel = extendTo(single({ row: 2, col: 2 }), { row: 0, col: 4 })
    expect(sel.ranges[0]).toEqual(parseRange('C1:E3'))
    expect(selectionFocus(sel)).toEqual({ row: 0, col: 4 })
  })
  it('moves within a selection with wrap', () => {
    const sel = { active: { row: 0, col: 0 }, ranges: [parseRange('A1:B2')!] }
    const a = moveWithinSelection(sel, 'down')!
    expect(a.active).toEqual({ row: 1, col: 0 })
    const b = moveWithinSelection(a, 'down')!
    expect(b.active).toEqual({ row: 0, col: 1 })
    const c = moveWithinSelection(sel, 'right')!
    expect(c.active).toEqual({ row: 0, col: 1 })
    const d = moveWithinSelection({ ...sel, active: { row: 1, col: 1 } }, 'right')!
    expect(d.active).toEqual({ row: 0, col: 0 })
    expect(moveWithinSelection(single({ row: 0, col: 0 }), 'down')).toBeNull()
  })
  it('handles merges', () => {
    const merges = [parseRange('B2:C3')!]
    expect(expandForMerges(merges, parseRange('A1:B2')!)).toEqual(parseRange('A1:C3'))
    expect(stepOverMerge(merges, { row: 1, col: 1 }, 0, 1)).toEqual({ row: 1, col: 3 })
    expect(stepOverMerge(merges, { row: 1, col: 0 }, 0, 1)).toEqual({ row: 1, col: 1 })
  })
  it('finds the current region', () => {
    expect(currentRegion(s, { row: 1, col: 0 })).toEqual(parseRange('A1:C3'))
    expect(currentRegion(s, { row: 20, col: 20 })).toBeNull()
  })
})

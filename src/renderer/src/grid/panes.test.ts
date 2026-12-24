import { beforeEach, describe, expect, it } from 'vitest'
import { createEngine } from '@core/engine'
import { Axis } from '@core/model/axis'
import { Workbook } from '@core/model/workbook'
import type { SplitPanes } from '@core/model/types'
import { cmd } from '../host/cmd'
import { activeSheet, useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { gridCtl, paneCtls, type GridController } from './controller'
import { buildAxes, keepFirst, type Viewport } from './layout'
import { linesOf } from './sheetLines'
import { activePane, activatePane, forgetVisited, frozenFromSplit, joinPanes, lowestScroll, moveSplit, nextPane, paneIds, removeSplit, savedScroll, scrolled, toggleSplit, type PaneId, type PanePlace } from './panes'

/** Columns are 64 px and rows 20 px, headings 36 by 20. */
const viewport = (scrollX = 0, scrollY = 0): Viewport => {
  const f = activeSheet().props.freeze
  return { geom: { ...buildAxes(activeSheet(), 1, 1), zoom: 1, headerW: 36, headerH: 20, frozenRows: f?.rows ?? 0, frozenCols: f?.cols ?? 0 }, width: 900, height: 600, scrollX, scrollY }
}
const mount = (id: PaneId, x = 0, y = 0) => { const c = { viewport: () => viewport(x, y), focus: () => {}, reveal: () => {}, clientRect: () => null, redraw: () => {}, scrollTo: () => {} } as GridController; paneCtls.set(id, c); return c }
const split = () => activeSheet().props.split
const place = (id: PaneId, s: SplitPanes): PanePlace => ({ id, right: id[1] === 'r', bottom: id[0] === 'b', split: s })
const select = (row: number, col: number) => { const at = { row, col }; useDoc.getState().setSelection({ active: at, ranges: [{ start: at, end: at }] }) }

beforeEach(() => {
  const wb = new Workbook()
  createEngine(wb); useDoc.getState().setWorkbook(wb, null)
  useUi.setState({ scroll: {}, panes: {} })
  paneCtls.clear(); gridCtl.current = mount('tl')
  forgetVisited()
})

describe('split panes', () => {
  it('split at the active cell, above it or beside it alone, and in the middle from the first cell', () => {
    select(8, 3); toggleSplit()
    expect(split()).toEqual({ x: 36 + 3 * 64, y: 20 + 8 * 20, to: { row: 8, col: 3 } })
    toggleSplit()
    expect(split()).toBeUndefined()
    select(8, 0); toggleSplit()
    expect(split()).toEqual({ y: 180, to: { row: 8, col: 0 } })
    toggleSplit(); select(0, 2); toggleSplit()
    expect(split()).toEqual({ x: 164, to: { row: 0, col: 2 } })
    toggleSplit(); select(0, 0); toggleSplit()
    expect(split()).toMatchObject({ to: { row: 14, col: 6 } })
  })

  it('is no undo step', () => {
    const wb = useDoc.getState().workbook
    select(4, 4); toggleSplit()
    expect(wb.canUndo).toBe(false)
  })

  it('and frozen panes exclude each other, one becoming the other in the same place', () => {
    const { workbook } = useDoc.getState()
    cmd.setSheetView(workbook, activeSheet().id, { freeze: { rows: 2, cols: 1 } })
    toggleSplit()
    expect(activeSheet().props.freeze).toBeUndefined()
    expect(split()).toEqual({ x: 100, y: 60, to: { row: 2, col: 1 } })
    expect(frozenFromSplit(activeSheet())).toEqual({ rows: 2, cols: 1 })
    cmd.setSheetView(workbook, activeSheet().id, { freeze: { rows: 2, cols: 1 } })
    expect(split()).toBeUndefined()
  })

  it('taking one bar away keeps the other, and what the active pane showed', () => {
    select(8, 3); toggleSplit()
    for (const id of ['tl', 'tr', 'bl', 'br'] as const) mount(id, id[1] === 'r' ? 640 : 0, id[0] === 'b' ? 400 : 0)
    removeSplit('x')
    expect(split()).toEqual({ y: 180, to: { row: 8, col: 3 } })
    const { scroll, panes } = useUi.getState(), id = activeSheet().id
    expect(scroll[id]).toMatchObject({ x: 640, y: 0, y2: 160 })
    expect(panes[id]).toBe('bl')
    removeSplit()
    expect(split()).toBeUndefined()
    expect(useUi.getState().scroll[id].y).toBe(400)
  })

  it('a dropped bar goes to the nearest line between cells, and at the edge away', () => {
    moveSplit('x', 36 + 64 * 3 + 20, 900)
    expect(split()).toEqual({ x: 36 + 64 * 3, to: { row: 0, col: 3 } })
    moveSplit('x', 36 + 64 * 5 - 20, 900)
    expect(split()?.x).toBe(36 + 64 * 5)
    moveSplit('y', 20 + 60, 600)
    expect(split()).toMatchObject({ x: 36 + 64 * 5, y: 80 })
    moveSplit('y', 5, 600)
    expect(split()).toMatchObject({ x: 36 + 64 * 5 })
    expect(split()?.y).toBeUndefined()
    moveSplit('x', 880, 900)
    expect(split()).toBeUndefined()
    // A box that is let go where it was makes none.
    moveSplit('x', 890, 900)
    expect(split()).toBeUndefined()
  })

  it('F6 goes round the panes once and then on', () => {
    select(8, 3); toggleSplit()
    for (const id of ['tl', 'tr', 'bl', 'br'] as const) mount(id)
    const at = () => activePane(activeSheet()), went: string[] = [at()]
    while (nextPane(false)) went.push(at())
    expect(went).toEqual(['br', 'bl', 'tl', 'tr'])
    expect(nextPane(true)).toBe(true)
    expect(at()).toBe('tl')
    expect(gridCtl.current).toBe(paneCtls.get('tl'))
    toggleSplit(); forgetVisited()
    expect(nextPane(false)).toBe(false)
  })

  it('panes beside each other scroll together, and start where the file says', () => {
    const s: SplitPanes = { x: 228, y: 180, to: { row: 39, col: 8 } }, lines = linesOf(activeSheet()), moved: string[] = []
    const off = paneIds(s).map((id) => joinPanes({ place: place(id, s), follow: (x, y) => { if (x !== undefined || y !== undefined) moved.push(`${id}:${x ?? '-'},${y ?? '-'}`) }, y: () => (id[0] === 'b' ? 800 : 0) }))
    scrolled(place('br', s), 10, 20)
    expect(moved.sort()).toEqual(['bl:-,20', 'tr:10,-'])
    expect(lowestScroll(0)).toBe(800)
    off.forEach((f) => f())
    expect(lowestScroll(0)).toBe(0)
    expect(savedScroll(activeSheet(), place('br', s), lines)).toEqual({ x: 512, y: 780 })
    expect(savedScroll(activeSheet(), place('tl', s), lines)).toEqual({ x: 0, y: 0 })
  })

  it('a row that grows above what a pane shows does not push it away', () => {
    const plain = new Axis(1000, 20, []), grown = new Axis(1000, 20, [[2, 100]])
    // Row 41 with 5 px of it scrolled away.
    expect(keepFirst(plain, grown, 0, 805)).toBe(885)
    expect(keepFirst(grown, plain, 0, 885)).toBe(805)
    // At the top, and for rows that are shown themselves, nothing moves.
    expect([keepFirst(plain, grown, 0, 0), keepFirst(plain, grown, 0, 20), keepFirst(plain, new Axis(1000, 20, [[60, 100]]), 0, 805)]).toEqual([0, 20, 805])
    // A frozen row that grows takes room, but the first row below it stays the first.
    expect(keepFirst(plain, grown, 3, 100)).toBe(100)
    expect(keepFirst(plain, new Axis(1000, 20, [[5, 100]]), 3, 100)).toBe(180)
    // The first row itself is hidden, or gets lower than what was scrolled away of it.
    expect(keepFirst(plain, new Axis(1000, 20, [[40, 0]]), 0, 805)).toBe(800)
    expect(keepFirst(plain, new Axis(1000, 20, [[40, 3]]), 0, 815)).toBe(802)
  })

  it('a pane that no longer exists is not the active one', () => {
    const props = { split: { y: 100 } } as never
    expect(activePane({ id: 'x', props }, 'tr')).toBe('bl')
    expect(activePane({ id: 'x', props }, 'tl')).toBe('tl')
    expect(activePane({ id: 'x', props: {} as never }, 'br')).toBe('tl')
    activatePane(activeSheet().id, 'tl')
  })
})

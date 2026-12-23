import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import type { RowColGroup } from '@core/model/types'
import { buildAxes, type Viewport } from './layout'
import { outlineLayout } from './outlineLayout'

let version = 0
function setup(o: { zoom?: number; frozen?: number; scrollY?: number; height?: number } = {}) {
  const wb = new Workbook()
  const sheet = wb.sheets[0]
  const vp = (): Viewport => {
    const zoom = o.zoom ?? 1
    return { geom: { ...buildAxes(sheet, zoom, ++version), zoom, headerW: 36, headerH: 20, frozenRows: o.frozen ?? 0, frozenCols: 0 }, width: 600, height: o.height ?? 420, scrollX: 0, scrollY: o.scrollY ?? 0 }
  }
  const rows = (groups?: RowColGroup[]) => outlineLayout(vp(), 'row', groups ?? sheet.props.rowGroups, sheet.hiddenRows, !!sheet.props.summaryAbove)
  return { wb, sheet, rows, h: sheet.props.defaultRowHeight }
}

describe('outline gutter layout', () => {
  it('has no gutter without groups', () => {
    expect(setup().rows()).toBeNull()
  })

  it('draws a bracket to the button at the summary row, dots beside the detail rows', () => {
    const { wb, sheet, rows, h } = setup()
    cmd.groupLines(wb, sheet.id, 'row', 1, 3)
    const l = rows()!
    expect(l.levels).toBe(2)
    expect(l.thickness).toBe(2 * l.slot + 4)
    expect(l.panes).toHaveLength(1)
    const p = l.panes[0]
    expect(p.pos).toBe(20)
    expect(p.bars).toMatchObject([{ from: h, to: 4.5 * h, tick: 'from' }])
    expect(p.buttons).toMatchObject([{ collapsed: false, at: 4.5 * h }])
    expect(p.dots.map((d) => d.at)).toEqual([1.5 * h, 2.5 * h, 3.5 * h])
  })

  it('puts the button above when summary rows are above, and below for a group from row 1', () => {
    const { wb, sheet, rows, h } = setup()
    cmd.setOutlineSettings(wb, sheet.id, { summaryAbove: true })
    cmd.groupLines(wb, sheet.id, 'row', 1, 3)
    expect(rows()!.panes[0].buttons[0].at).toBe(0.5 * h)
    expect(rows()!.panes[0].bars[0]).toMatchObject({ from: 0.5 * h, to: 4 * h, tick: 'to' })
    cmd.groupLines(wb, sheet.id, 'row', 0, 0)
    expect(rows()!.panes[0].buttons[0].at).toBe(4.5 * h)
  })

  it('shows + for a collapsed group and nothing for the groups inside it', () => {
    const { wb, sheet, rows, h } = setup()
    cmd.groupLines(wb, sheet.id, 'row', 1, 5)
    cmd.groupLines(wb, sheet.id, 'row', 2, 3)
    expect(rows()!.panes[0].buttons.map((b) => [b.group.level, b.at / h])).toEqual([[1, 6.5], [2, 4.5]])
    // no dot where the inner group's button is
    expect(rows()!.panes[0].dots.map((d) => [d.at / h, d.level])).toEqual([[1.5, 1], [2.5, 2], [3.5, 2], [5.5, 1]])
    cmd.setGroupCollapsed(wb, sheet.id, 'row', { start: 1, end: 5, level: 1 }, true)
    const p = rows()!.panes[0]
    expect(p.buttons).toMatchObject([{ collapsed: true, at: 1.5 * h, group: { level: 1 } }])
    expect(p.bars).toEqual([])
    expect(p.dots).toEqual([])
  })

  it('splits at the freeze line and follows scrolling', () => {
    const o = { frozen: 3, scrollY: 0 }
    const { wb, sheet, rows, h } = setup(o)
    cmd.groupLines(wb, sheet.id, 'row', 1, 8)
    o.scrollY = 2 * h
    const [top, main] = rows()!.panes
    expect(top).toMatchObject({ pos: 20, size: 3 * h })
    expect(top.bars).toMatchObject([{ from: h, tick: 'from' }]) // runs on past the pane, which clips it
    expect(top.buttons).toEqual([])
    expect(main.pos).toBe(20 + 3 * h)
    expect(main.bars[0].tick).toBeNull()
    expect(main.buttons[0].at).toBe((9.5 - 3 - 2) * h)
  })

  it('scales with zoom and leaves out groups off screen', () => {
    const a = setup({ zoom: 2 })
    cmd.groupLines(a.wb, a.sheet.id, 'row', 1, 3)
    expect(a.rows()!.slot).toBe(24)
    expect(a.rows()!.panes[0].buttons[0].at).toBe(4.5 * 2 * a.h)
    const b = setup({ scrollY: 100_000 })
    cmd.groupLines(b.wb, b.sheet.id, 'row', 1, 3)
    expect(b.rows()!.panes[0]).toMatchObject({ bars: [], buttons: [], dots: [] })
  })

  it('works for columns', () => {
    const { wb, sheet } = setup()
    cmd.groupLines(wb, sheet.id, 'col', 0, 1)
    const vp: Viewport = { geom: { ...buildAxes(sheet, 1, ++version), zoom: 1, headerW: 36, headerH: 20, frozenRows: 0, frozenCols: 0 }, width: 600, height: 400, scrollX: 0, scrollY: 0 }
    const l = outlineLayout(vp, 'col', sheet.props.colGroups, sheet.hiddenCols, false)!
    expect(l.panes[0].pos).toBe(36)
    expect(l.panes[0].buttons[0].at).toBe(2.5 * sheet.props.defaultColWidth)
  })
})

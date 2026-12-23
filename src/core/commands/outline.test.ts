import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { applyAutoFilter } from './filter'
import { createEngine } from '../engine'
import { groupsFromFile, groupsToFile, normalizeGroups, outlineLevels } from '../model/outline'
import { parseAddress, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'

const R = (a: string) => parseRange(a)!
const A = (a: string) => parseAddress(a)!

function book(rows: (string | number | null)[][] = []) {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0]
  if (rows.length) cmd.setRangeInputs(wb, s.id, A('A1'), rows)
  return { wb, s, id: s.id, hidden: () => [...s.hiddenRows].sort((a, b) => a - b), v: (a: string) => s.getValue(A(a).row, A(a).col), f: (a: string) => s.getCell(A(a).row, A(a).col)?.formula }
}
const snap = (wb: Workbook) => JSON.stringify(wb.sheets.map((s) => ({ p: s.props, c: [...s.cells].sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, c.value, c.formula, c.styleId]), r: [...s.hiddenRows].sort(), h: [...s.hiddenCols].sort() })))
function undoable(wb: Workbook, fn: () => void) {
  const before = snap(wb)
  fn()
  const after = snap(wb)
  wb.undo(); expect(snap(wb)).toBe(before)
  wb.redo(); expect(snap(wb)).toBe(after)
}

describe('group / ungroup', () => {
  it('nests groups, merges neighbours and stops at eight levels', () => {
    const t = book()
    undoable(t.wb, () => cmd.groupLines(t.wb, t.id, 'row', 1, 8))
    cmd.groupLines(t.wb, t.id, 'row', 2, 4)
    cmd.groupLines(t.wb, t.id, 'row', 9, 10)
    expect(t.s.props.rowGroups).toEqual([{ start: 1, end: 10, level: 1 }, { start: 2, end: 4, level: 2 }])
    undoable(t.wb, () => cmd.ungroupLines(t.wb, t.id, 'row', 3, 3))
    expect(t.s.props.rowGroups).toEqual([{ start: 1, end: 10, level: 1 }, { start: 2, end: 2, level: 2 }, { start: 4, end: 4, level: 2 }])
    for (let i = 0; i < 6; i++) cmd.groupLines(t.wb, t.id, 'col', 0, 1)
    cmd.groupLines(t.wb, t.id, 'col', 0, 1)
    expect(() => cmd.groupLines(t.wb, t.id, 'col', 1, 1)).toThrow('eight levels')
    expect(() => cmd.ungroupLines(t.wb, t.id, 'row', 40, 41)).toThrow('Nothing to ungroup')
  })
  it('collapses, expands, level buttons, details by summary line', () => {
    const t = book()
    cmd.groupLines(t.wb, t.id, 'row', 1, 6)
    cmd.groupLines(t.wb, t.id, 'row', 2, 3)
    undoable(t.wb, () => cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 2, end: 3, level: 2 }, true))
    expect(t.hidden()).toEqual([2, 3])
    undoable(t.wb, () => cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 1, end: 6, level: 1 }, true))
    expect(t.hidden()).toEqual([1, 2, 3, 4, 5, 6])
    cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 1, end: 6, level: 1 }, false)
    expect(t.hidden()).toEqual([2, 3])
    undoable(t.wb, () => cmd.showOutlineLevel(t.wb, t.id, 'row', 1))
    expect(t.hidden().length).toBe(6)
    cmd.showOutlineLevel(t.wb, t.id, 'row', 3)
    expect(t.hidden()).toEqual([])
    cmd.setDetail(t.wb, t.id, R('A8:A8'), false)
    expect(t.hidden().length).toBe(6)
    expect(cmd.hasDetail(t.s, R('A8:A8'), true)).toBe(true)
    cmd.setDetail(t.wb, t.id, R('A8:A8'), true)
    cmd.setDetail(t.wb, t.id, R('A3:A3'), false)
    expect(t.hidden()).toEqual([2, 3])
    expect(() => cmd.setDetail(t.wb, t.id, R('A30:A30'), true)).toThrow('summary')
  })
  it('ungrouping or clearing a collapsed group shows its rows; inserted rows stay grouped', () => {
    const t = book()
    cmd.groupLines(t.wb, t.id, 'row', 1, 4)
    cmd.insertRows(t.wb, t.id, 2, 2)
    expect(t.s.props.rowGroups).toEqual([{ start: 1, end: 6, level: 1 }])
    cmd.setDetail(t.wb, t.id, R('A3:A3'), false)
    undoable(t.wb, () => cmd.clearOutline(t.wb, t.id))
    expect([t.hidden(), t.s.props.rowGroups]).toEqual([[], []])
  })
  it('a filter and a collapsed group share rows without undoing each other', () => {
    const t = book([['h'], ['a'], ['b'], ['a'], ['b'], ['a']])
    cmd.groupLines(t.wb, t.id, 'row', 3, 4)
    applyAutoFilter(t.wb, t.id, { range: R('A1:A6'), columns: { 0: { values: ['a'] } } })
    expect(t.hidden()).toEqual([2, 4])
    cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 3, end: 4, level: 1 }, true)
    expect(t.hidden()).toEqual([2, 3, 4])
    cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 3, end: 4, level: 1 }, false)
    expect(t.hidden()).toEqual([2, 4])
    cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 3, end: 4, level: 1 }, true)
    applyAutoFilter(t.wb, t.id, undefined)
    expect(t.hidden()).toEqual([3, 4])
  })
  it('file form: levels per line and the collapsed mark on the summary line, both ways', () => {
    const t = book()
    cmd.groupLines(t.wb, t.id, 'row', 1, 6)
    cmd.groupLines(t.wb, t.id, 'row', 2, 3)
    cmd.setGroupCollapsed(t.wb, t.id, 'row', { start: 2, end: 3, level: 2 }, true)
    for (const before of [false, true]) {
      const f = groupsToFile(t.s.props.rowGroups, before, t.s.hiddenRows)
      expect([...f.marked]).toEqual([before ? 1 : 4])
      expect(groupsFromFile(f.levels, f.marked, t.s.hiddenRows, before)).toEqual(t.s.props.rowGroups)
    }
    // a legacy flat list means the same thing
    expect(normalizeGroups([{ start: 1, end: 1, level: 1 }, { start: 2, end: 3, level: 2 }, { start: 4, end: 6, level: 1 }])).toEqual([{ start: 1, end: 6, level: 1 }, { start: 2, end: 3, level: 2 }])
    expect(outlineLevels(t.s.props.rowGroups).get(3)).toBe(2)
  })
})

describe('Auto Outline', () => {
  it('finds nested row totals and column totals', () => {
    const t = book([[1, 2, '=SUM(A1:B1)'], [1, 2, '=SUM(A2:B2)'], ['=SUM(A1:A2)', '=SUM(B1:B2)', '=SUM(A3:B3)'], [1, 2, '=SUM(A4:B4)'], [1, 2, '=SUM(A5:B5)'], ['=SUM(A4:A5)', '=SUM(B4:B5)', '=SUM(A6:B6)'], ['=A3+A6', '=B3+B6', '=C3+C6']])
    undoable(t.wb, () => cmd.autoOutline(t.wb, t.id))
    expect(t.s.props.rowGroups).toEqual([{ start: 0, end: 5, level: 1 }, { start: 0, end: 1, level: 2 }, { start: 3, end: 4, level: 2 }])
    expect(t.s.props.colGroups).toEqual([{ start: 0, end: 1, level: 1 }])
    expect(t.s.props.summaryAbove).toBeUndefined()
  })
  it('totals above their rows, running totals ignored', () => {
    const t = book([['=SUM(A2:A3)'], [1], [2]])
    cmd.autoOutline(t.wb, t.id)
    expect([t.s.props.summaryAbove, t.s.props.rowGroups]).toEqual([true, [{ start: 1, end: 2, level: 1 }]])
    const u = book([[1], ['=A1+1'], ['=A2+1']])
    expect(() => cmd.autoOutline(u.wb, u.id)).toThrow('Cannot create an outline')
    expect(u.s.props.rowGroups).toEqual([])
  })
})

describe('Subtotal', () => {
  const data = [['Region', 'Item', 'Qty'], ['East', 'a', 1], ['East', 'b', 2], ['west', 'a', 3], ['West', 'a', 4], ['North', 'b', 5]]
  it('adds rows, grand total and outline; Remove All takes them away', () => {
    const t = book([...data, [], ['note', '=C6']])
    const before = snap(t.wb)
    let r = R('A1:C6')
    undoable(t.wb, () => { r = cmd.addSubtotals(t.wb, t.id, R('A1:C6'), { groupBy: 0, fn: 'sum', columns: [2], pageBreaks: true }) })
    expect(['A4', 'A7', 'A9', 'A10'].map(t.v)).toEqual(['East Total', 'west Total', 'North Total', 'Grand Total'])
    expect(['C4', 'C7', 'C9', 'C10'].map(t.f)).toEqual(['SUBTOTAL(9,C2:C3)', 'SUBTOTAL(9,C5:C6)', 'SUBTOTAL(9,C8)', 'SUBTOTAL(9,C2:C9)'])
    expect([t.v('C10'), t.f('B12')]).toEqual([15, 'C8'])
    expect(t.s.props.rowGroups).toEqual([{ start: 1, end: 8, level: 1 }, { start: 1, end: 2, level: 2 }, { start: 4, end: 5, level: 2 }, { start: 7, end: 7, level: 2 }])
    expect(t.s.props.print?.rowBreaks).toEqual([4, 7])
    cmd.showOutlineLevel(t.wb, t.id, 'row', 2)
    expect(t.v('C10')).toBe(15) // collapsed rows still count
    cmd.showOutlineLevel(t.wb, t.id, 'row', 3)
    // replace: average instead
    undoable(t.wb, () => { r = cmd.addSubtotals(t.wb, t.id, r, { groupBy: 0, fn: 'average', columns: [2] }) })
    expect([t.v('A4'), t.v('C7'), t.v('A10')]).toEqual(['East Average', 3.5, 'Grand Average'])
    undoable(t.wb, () => { r = cmd.removeSubtotals(t.wb, t.id, r)! })
    expect(r).toEqual(R('A1:C6'))
    expect(JSON.parse(snap(t.wb))[0].c).toEqual(JSON.parse(before)[0].c)
    expect(t.s.props.rowGroups).toEqual([])
  })
  it('nested subtotals, above the data, and a second function', () => {
    const t = book(data)
    let r = cmd.addSubtotals(t.wb, t.id, R('A1:C6'), { groupBy: 0, fn: 'sum', columns: [2], summaryBelow: false })
    expect(['A2', 'A3', 'A6'].map(t.v)).toEqual(['Grand Total', 'East Total', 'west Total'])
    expect([t.f('C2'), t.f('C3'), t.s.props.summaryAbove]).toEqual(['SUBTOTAL(9,C3:C10)', 'SUBTOTAL(9,C4:C5)', true])
    cmd.showOutlineLevel(t.wb, t.id, 'row', 2)
    cmd.showOutlineLevel(t.wb, t.id, 'row', 3)
    r = cmd.addSubtotals(t.wb, t.id, r, { groupBy: 0, fn: 'sum', columns: [2] })
    r = cmd.addSubtotals(t.wb, t.id, r, { groupBy: 1, fn: 'sum', columns: [2], replace: false })
    expect(['B3', 'B5', 'A6', 'B9'].map(t.v)).toEqual(['a Total', 'b Total', 'East Total', 'a Total'])
    expect([t.v('A14'), t.v('C14')]).toEqual(['Grand Total', 15])
    expect(Math.max(...t.s.props.rowGroups.map((g) => g.level))).toBe(3)
  })
  it('totalling the grouping column adds a label column; tables are refused', () => {
    const t = book(data)
    const r = cmd.addSubtotals(t.wb, t.id, R('A1:C6'), { groupBy: 0, fn: 'count', columns: [0] })
    expect([t.v('A4'), t.v('B4'), t.v('B10'), r]).toEqual(['East Count', 2, 5, R('A1:D10')])
    const again = cmd.addSubtotals(t.wb, t.id, r, { groupBy: 1, fn: 'count', columns: [1] })
    expect([t.v('A4'), again]).toEqual(['East Count', R('A1:D10')])
    const u = book(data)
    cmd.createTable(u.wb, u.id, R('A1:C6'))
    expect(() => cmd.addSubtotals(u.wb, u.id, R('A1:C6'), { groupBy: 0, fn: 'sum', columns: [2] })).toThrow('Convert the table')
  })
})

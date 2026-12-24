import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { applyAutoFilter, dynamicDates, filterMenuChoices } from './filter'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { dateToSerial, nowSerial, serialToParts } from '../model/dates'
import type { ColumnFilter, SortKey } from '../model/types'
import { BUILTIN_THEMES } from '../model/themes'
import { Workbook } from '../model/workbook'

const R = (a: string) => parseRange(a)!

function book(rows: (string | number | null)[][]) {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows)
  return { wb, s, col: (c = 0, from = 1) => Array.from({ length: rows.length - from }, (_, i) => s.getValue(i + from, c)) }
}

describe('filter criteria', () => {
  const setup = () => {
    const b = book([['n'], [1], [2], [3], [4], [null]])
    cmd.formatRange(b.wb, b.s.id, R('A2'), { fill: { color: '#ff0000' }, font: { color: '#00B050' } })
    b.wb.setSheetProp(b.s.id, 'conditionalFormats', [
      { id: 'a', ranges: [R('A2:A5')], priority: 1, rules: [{ type: 'cellIs', operator: 'equal', values: ['3'], style: { fill: { color: '#FF0000' } } }] },
      { id: 'b', ranges: [R('A2:A5')], priority: 2, rules: [{ type: 'iconSet', iconSet: '3Arrows' }] }
    ])
    const visible = (f: ColumnFilter) => {
      applyAutoFilter(b.wb, b.s.id, { range: R('A1:A6'), columns: { 0: f } })
      return [1, 2, 3, 4, 5].filter((r) => !b.s.hiddenRows.has(r))
    }
    return { ...b, visible }
  }
  it('colours are the displayed ones, conditional formats included; icons too', () => {
    const { visible } = setup()
    expect(visible({ color: { by: 'cell', color: '#FF0000' } })).toEqual([1, 3])
    expect(visible({ color: { by: 'cell' } })).toEqual([2, 4, 5])
    expect(visible({ color: { by: 'font', color: '#00b050' } })).toEqual([1])
    expect(visible({ color: { by: 'font' } })).toEqual([2, 3, 4, 5])
    expect(visible({ icon: { set: '3Arrows', id: 2 } })).toEqual([3, 4])
    expect(visible({ icon: { set: '3Arrows' } })).toEqual([5])
  })
  it('above and below average store the average, and undo restores rows and criteria', () => {
    const { visible, s, wb } = setup()
    expect(visible({ dynamic: { type: 'aboveAverage' } })).toEqual([3, 4])
    expect(s.props.autoFilter!.columns[0].dynamic).toEqual({ type: 'aboveAverage', value: 2.5 })
    expect(visible({ dynamic: { type: 'belowAverage' } })).toEqual([1, 2])
    wb.undo()
    expect([...s.hiddenRows].sort()).toEqual([1, 2, 5])
  })
  it('relative dates, periods and date groups', () => {
    const today = Math.floor(nowSerial())
    const { year } = serialToParts(today)
    const { wb, s } = book([['d'], [today], [today - 1], [today + 1], [dateToSerial(year - 1, 3, 5)], [dateToSerial(year - 1, 3, 9)], [dateToSerial(year - 2, 7, 1)], ['x'], [null]])
    cmd.formatRange(wb, s.id, R('A2:A9'), { numberFormat: 'yyyy-mm-dd' })
    const visible = (f: ColumnFilter) => {
      applyAutoFilter(wb, s.id, { range: R('A1:A9'), columns: { 0: f } })
      return [1, 2, 3, 4, 5, 6, 7, 8].filter((r) => !s.hiddenRows.has(r))
    }
    expect(visible({ dynamic: { type: 'today' } })).toEqual([1])
    expect(visible({ dynamic: { type: 'yesterday' } })).toEqual([2])
    expect(visible({ dynamic: { type: 'tomorrow' } })).toEqual([3])
    expect(visible({ dynamic: { type: 'lastYear' } })).toEqual(expect.arrayContaining([4, 5]))
    expect(visible({ dynamic: { type: 'M3' } })).toEqual(expect.arrayContaining([4, 5]))
    expect(visible({ dynamic: { type: 'Q3' } })).toContain(6)
    expect(visible({ dateGroups: [{ year: year - 1, month: 3, day: 9 }, { year: year - 2 }], values: ['x', ''] })).toEqual([5, 6, 7, 8])
    const c = filterMenuChoices(wb, s, { range: R('A1:A9'), columns: {} }, 0)
    expect([c.kind, c.values.map((v) => v.text), c.days.filter((d) => d.year < year - 1 || d.month === 3).length]).toEqual(['date', ['x', ''], expect.any(Number)])
  })
  it('relative ranges follow the calendar', () => {
    const at = (y: number, m: number, d: number) => dateToSerial(y, m, d)
    const wed = at(2026, 12, 23)
    expect(dynamicDates('thisWeek', wed)).toEqual([at(2026, 12, 20), at(2026, 12, 27)])
    expect(dynamicDates('nextMonth', wed)).toEqual([at(2027, 1, 1), at(2027, 2, 1)])
    expect(dynamicDates('nextQuarter', wed)).toEqual([at(2027, 1, 1), at(2027, 4, 1)])
    expect(dynamicDates('lastQuarter', wed)).toEqual([at(2026, 7, 1), at(2026, 10, 1)])
    expect(dynamicDates('yearToDate', wed)).toEqual([at(2026, 1, 1), wed + 1])
    expect(dynamicDates('M3', wed)).toBeNull()
  })
  it('the menu lists only what the other columns leave visible', () => {
    const { wb, s } = book([['a', 'b'], ['x', 1], ['y', 2], ['x', 3]])
    const af = { range: R('A1:B4'), columns: { 0: { values: ['x'] }, 1: { values: ['1'] } } }
    applyAutoFilter(wb, s.id, af)
    expect(filterMenuChoices(wb, s, af, 1).values.map((v) => v.text)).toEqual(['1', '3'])
    expect(filterMenuChoices(wb, s, af, 0).values.map((v) => v.text)).toEqual(['x'])
  })
})

describe('sorting', () => {
  const sorted = (rows: (string | number | null)[][], keys: SortKey[], o: cmd.SortOptions = {}, prepare?: (b: ReturnType<typeof book>) => void) => {
    const b = book([['h'], ...rows])
    prepare?.(b)
    cmd.sortRange(b.wb, b.s.id, { start: { row: 0, col: 0 }, end: { row: rows.length, col: rows[0].length - 1 } }, keys, true, o)
    return b
  }
  it('by custom list: listed values in list order, others after them, blanks last', () => {
    expect(sorted([['low'], [null], ['zeta'], ['High'], ['beta'], ['Medium']], [{ col: 0, customList: 'High, Medium, Low' }]).col()).toEqual(['High', 'Medium', 'low', 'beta', 'zeta', null])
    expect(sorted([['Mar'], ['Jan'], ['Feb']], [{ col: 0, customList: cmd.CUSTOM_LISTS[2], descending: true }]).col()).toEqual(['Mar', 'Feb', 'Jan'])
  })
  it('case sensitive puts small letters first', () => {
    expect(sorted([['B'], ['a'], ['A'], ['b']], [{ col: 0 }], { caseSensitive: true }).col()).toEqual(['a', 'A', 'b', 'B'])
    expect(sorted([['B'], ['a'], ['A'], ['b']], [{ col: 0 }]).col()).toEqual(['a', 'A', 'B', 'b'])
  })
  it('by colour on top or on bottom, keeping the order of the rest', () => {
    const paint = (b: ReturnType<typeof book>) => cmd.formatRange(b.wb, b.s.id, R('A3'), { fill: { color: '#FFFF00' }, font: { color: '#FF0000' } })
    expect(sorted([[1], [2], [3]], [{ col: 0, by: 'cellColor', color: '#FFFF00' }], {}, paint).col()).toEqual([2, 1, 3])
    expect(sorted([[1], [2], [3]], [{ col: 0, by: 'fontColor', color: '#FF0000', descending: true }], {}, paint).col()).toEqual([1, 3, 2])
    const b = sorted([[1], [2], [3]], [{ col: 0, by: 'cellColor', color: '#FFFF00' }], {}, paint)
    expect(b.wb.styles.get(b.s.styleIdAt(1, 0)).fill?.color).toBe('#FFFF00')
    b.wb.undo()
    expect(b.col()).toEqual([1, 2, 3])
  })
  it('hidden rows keep their place, so a filter stays right', () => {
    const b = book([['v', 'k'], [5, 'x'], [9, 'y'], [3, 'x'], [1, 'x']])
    const range = R('A1:B5')
    applyAutoFilter(b.wb, b.s.id, { range, columns: { 1: { values: ['x'] } } })
    cmd.sortList(b.wb, b.s.id, { range, header: true, keys: [{ col: 0 }] })
    expect(b.col()).toEqual([1, 9, 3, 5])
    expect([...b.s.hiddenRows]).toEqual([2])
    expect(b.s.props.autoFilter!.sort).toEqual([{ col: 0 }])
    b.wb.undo()
    expect([b.col(), b.s.props.autoFilter!.sort]).toEqual([[5, 9, 3, 1], undefined])
  })
  it('left to right moves columns with their formulas, formats and notes', () => {
    const b = book([['c', 'a', 'b'], [3, 1, 2]])
    cmd.setCellInput(b.wb, b.s.id, 2, 0, '=A2*10')
    cmd.formatRange(b.wb, b.s.id, R('A1'), { font: { bold: true } })
    b.wb.setComment(b.s.id, 0, 0, { text: 'note' })
    cmd.sortList(b.wb, b.s.id, { range: R('A1:C3'), header: false, keys: [{ col: 0 }], leftToRight: true })
    expect([0, 1, 2].map((c) => b.s.getValue(0, c))).toEqual(['a', 'b', 'c'])
    expect([b.s.getCell(2, 2)?.formula, b.s.getValue(2, 2), b.s.comments.has(2)]).toEqual(['C2*10', 30, true])
    expect(b.wb.styles.get(b.s.styleIdAt(0, 2)).font?.bold).toBe(true)
    expect(b.s.props.sortState).toEqual({ range: R('A1:C3'), keys: [{ col: 0 }], leftToRight: true })
    cmd.insertRows(b.wb, b.s.id, 0, 2)
    expect(b.s.props.sortState).toMatchObject({ range: R('A3:C5'), keys: [{ col: 2 }] })
    b.wb.undo(); b.wb.undo()
    expect([b.s.getCell(2, 0)?.formula, b.s.comments.has(0), b.s.props.sortState]).toEqual(['A2*10', true, undefined])
  })
})

describe('colours of the theme in filters and sorts', () => {
  it('a picked colour follows a change of theme, in filters and in sorts of a table', () => {
    const b = book([['n'], [1], [2], [3]])
    cmd.formatRange(b.wb, b.s.id, R('A3'), { fill: { color: 'theme:accent1' } })
    const shown = b.wb.color('theme:accent1')!
    applyAutoFilter(b.wb, b.s.id, { range: R('A1:A4'), columns: { 0: { color: { by: 'cell', color: shown } } } })
    expect(b.s.props.autoFilter!.columns[0]!.color!.color).toBe('theme:accent1')
    cmd.setTheme(b.wb, BUILTIN_THEMES.find((t) => t.colors.accent1 !== b.wb.theme.colors.accent1)!)
    expect(b.wb.color('theme:accent1')).not.toBe(shown)
    applyAutoFilter(b.wb, b.s.id, { ...b.s.props.autoFilter! })
    expect([1, 2, 3].filter((r) => !b.s.hiddenRows.has(r))).toEqual([2])

    const t = book([['n'], [1], [2], [3]])
    const id = cmd.createTable(t.wb, t.s.id, R('A1:A4'))
    cmd.formatRange(t.wb, t.s.id, R('A4'), { font: { color: 'theme:accent2' } })
    cmd.sortList(t.wb, t.s.id, { range: R('A2:A4'), header: false, tableId: id, keys: [{ col: 0, descending: false, by: 'fontColor', color: t.wb.color('theme:accent2') }] })
    expect(t.col()).toEqual([3, 1, 2])
    expect(t.s.props.tables[0].filter!.sort).toEqual([{ col: 0, descending: false, by: 'fontColor', color: 'theme:accent2' }])
    t.wb.undo()
    expect([t.col(), t.s.props.tables[0].filter]).toEqual([[1, 2, 3], undefined])
  })
  it('a table without a header row remembers its sort too', () => {
    const t = book([['n', 'm'], [2, 5], [1, 6]])
    const id = cmd.createTable(t.wb, t.s.id, R('A1:B3'))
    cmd.setTableOptions(t.wb, id, { headerRow: false })
    cmd.sortList(t.wb, t.s.id, { range: t.s.props.tables[0].range, header: false, tableId: id, keys: [{ col: 0, descending: false }] })
    expect(t.s.props.tables[0].filter).toEqual({ columns: {}, sort: [{ col: 0, descending: false }] })
    expect(t.col()).toEqual([1, 2])
  })
})

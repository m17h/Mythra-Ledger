import { describe, expect, it } from 'vitest'
import { autoFill, extendSeries, fillDown, isDateFormat, type FillItem } from './fill'
import { Workbook } from '../model/workbook'
import { parseRange } from '../model/address'
import { dateToSerial, serialToParts } from '../model/dates'
import * as cmd from './index'

const v = (...xs: (string | number)[]): FillItem[] => xs.map((value) => ({ value }))
const vals = (items: FillItem[]) => items.map((i) => i.value)

describe('extendSeries', () => {
  it('copies a single number in auto mode, increments in series mode', () => {
    expect(vals(extendSeries(v(5), 3))).toEqual([5, 5, 5])
    expect(vals(extendSeries(v(5), 3, { mode: 'series' }))).toEqual([6, 7, 8])
  })
  it('extends linear numeric series', () => {
    expect(vals(extendSeries(v(1, 2), 3))).toEqual([3, 4, 5])
    expect(vals(extendSeries(v(10, 8), 2))).toEqual([6, 4])
    expect(vals(extendSeries(v(0.1, 0.2), 2))).toEqual([0.3, 0.4])
  })
  it('extends backwards', () => {
    expect(vals(extendSeries(v(3, 4), 2, { backwards: true }))).toEqual([2, 1])
  })
  it('uses least-squares trend for non-linear input', () => {
    expect(vals(extendSeries(v(1, 3, 4), 1))).toEqual([5.6666666667])
  })
  it('handles weekday and month names preserving case', () => {
    expect(vals(extendSeries(v('Mon'), 3))).toEqual(['Tue', 'Wed', 'Thu'])
    expect(vals(extendSeries(v('Saturday'), 2))).toEqual(['Sunday', 'Monday'])
    expect(vals(extendSeries(v('JAN'), 2))).toEqual(['FEB', 'MAR'])
    expect(vals(extendSeries(v('jan', 'mar'), 2))).toEqual(['may', 'jul'])
    expect(vals(extendSeries(v('Mon'), 1, { backwards: true }))).toEqual(['Sun'])
  })
  it('increments text with trailing numbers', () => {
    expect(vals(extendSeries(v('Item 1'), 2))).toEqual(['Item 2', 'Item 3'])
    expect(vals(extendSeries(v('Week 1', 'Week 3'), 2))).toEqual(['Week 5', 'Week 7'])
    expect(vals(extendSeries(v('file001'), 1))).toEqual(['file002'])
  })
  it('cycles quarters Q1..Q4 like Excel (Q, Qtr, Quarter; any case)', () => {
    expect(vals(extendSeries(v('Q1', 'Q2', 'Q3', 'Q4'), 5))).toEqual(['Q1', 'Q2', 'Q3', 'Q4', 'Q1'])
    expect(vals(extendSeries(v('Q3'), 3))).toEqual(['Q4', 'Q1', 'Q2'])
    expect(vals(extendSeries(v('Q1', 'Q3'), 3))).toEqual(['Q1', 'Q3', 'Q1'])
    expect(vals(extendSeries(v('Qtr1'), 4))).toEqual(['Qtr2', 'Qtr3', 'Qtr4', 'Qtr1'])
    expect(vals(extendSeries(v('Qtr 4'), 2))).toEqual(['Qtr 1', 'Qtr 2'])
    expect(vals(extendSeries(v('Quarter 2'), 3))).toEqual(['Quarter 3', 'Quarter 4', 'Quarter 1'])
    expect(vals(extendSeries(v('q4'), 1))).toEqual(['q1'])
    expect(vals(extendSeries(v('Q1'), 2, { backwards: true }))).toEqual(['Q4', 'Q3'])
    // Not quarters: other prefixes, numbers outside 1..4 and words merely starting with Q keep counting.
    expect(vals(extendSeries(v('Q5'), 2))).toEqual(['Q6', 'Q7'])
    expect(vals(extendSeries(v('Qty 4'), 1))).toEqual(['Qty 5'])
    expect(vals(extendSeries(v('Item 4'), 1))).toEqual(['Item 5'])
  })
  it('cycles month and weekday names past the end of the year/week', () => {
    expect(vals(extendSeries(v('Nov', 'Dec'), 2))).toEqual(['Jan', 'Feb'])
    expect(vals(extendSeries(v('December'), 1))).toEqual(['January'])
    expect(vals(extendSeries(v('Fri', 'Sat'), 2))).toEqual(['Sun', 'Mon'])
  })
  it('repeats plain text cycles', () => {
    expect(vals(extendSeries(v('a', 'b'), 3))).toEqual(['a', 'b', 'a'])
  })
  it('copy mode repeats', () => {
    expect(vals(extendSeries(v(1, 2), 3, { mode: 'copy' }))).toEqual([1, 2, 1])
  })
  it('steps dates by day, and by month when days match', () => {
    const d1 = dateToSerial(2025, 1, 31)
    const out = extendSeries([{ value: d1, format: 'm/d/yyyy' }], 2)
    expect(vals(out)).toEqual([d1 + 1, d1 + 2])
    const m1 = dateToSerial(2025, 1, 15)
    const m2 = dateToSerial(2025, 2, 15)
    const next = extendSeries([{ value: m1, format: 'm/d/yyyy' }, { value: m2, format: 'm/d/yyyy' }], 2)
    expect(next.map((i) => serialToParts(i.value as number).month)).toEqual([3, 4])
  })
  it('detects date formats', () => {
    expect(isDateFormat('m/d/yyyy')).toBe(true)
    expect(isDateFormat('d-mmm-yy')).toBe(true)
    expect(isDateFormat('0.00')).toBe(false)
    expect(isDateFormat('"Day" 0')).toBe(false)
    expect(isDateFormat('h:mm')).toBe(false)
  })
})

describe('autoFill command', () => {
  it('fills a column down with a series and is undoable', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1], [2]])
    autoFill(wb, s.id, parseRange('A1:A2')!, parseRange('A1:A5')!)
    expect([2, 3, 4].map((r) => s.getValue(r, 0))).toEqual([3, 4, 5])
    wb.undo()
    expect(s.getValue(4, 0)).toBe(null)
  })
  it('fills up and left', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 4, col: 4 }, [['Item 5']])
    autoFill(wb, s.id, parseRange('E5')!, parseRange('E3:E5')!)
    expect(s.getValue(3, 4)).toBe('Item 4')
    expect(s.getValue(2, 4)).toBe('Item 3')
    autoFill(wb, s.id, parseRange('E5')!, parseRange('C5:E5')!, { mode: 'copy' })
    expect(s.getValue(4, 2)).toBe('Item 5')
  })
  it('fills a quarter series down and undo removes it', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Q1'], ['Q2'], ['Q3'], ['Q4']])
    autoFill(wb, s.id, parseRange('A1:A4')!, parseRange('A1:A8')!)
    expect([4, 5, 6, 7].map((r) => s.getValue(r, 0))).toEqual(['Q1', 'Q2', 'Q3', 'Q4'])
    wb.undo()
    expect([4, 5, 6, 7].map((r) => s.getValue(r, 0))).toEqual([null, null, null, null])
    expect(s.getValue(3, 0)).toBe('Q4')
  })
  it('fillDown copies the first row', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['x', 7]])
    fillDown(wb, s.id, parseRange('A1:B3')!)
    expect(s.getValue(2, 0)).toBe('x')
    expect(s.getValue(2, 1)).toBe(7)
  })
})

import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { applyAutoFilter, testCustom } from './filter'
import { parseRange } from '../model/address'
import { tableAutoFilter } from '../model/tables'
import { Workbook } from '../model/workbook'

const R = (a: string) => parseRange(a)!

describe('several filters on one sheet', () => {
  it('each table filters on its own; a row is shown only when every filter lets it', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a', 'b', null, 'c', 'd'], [1, 'x', null, 1, 'p'], [2, 'y', null, 2, 'q'], [3, 'x', null, 3, 'p'], [4, 'y', null, 4, 'q']])
    const one = cmd.createTable(wb, s.id, R('A1:B5'))
    const two = cmd.createTable(wb, s.id, R('D1:E5'))
    const t = (id: string) => s.props.tables.find((x) => x.id === id)!
    const hidden = () => [...s.hiddenRows].sort()
    applyAutoFilter(wb, s.id, { ...tableAutoFilter(t(one)), columns: { 1: { values: ['x'] } } }, 'Filter', one)
    expect(hidden()).toEqual([2, 4])
    applyAutoFilter(wb, s.id, { ...tableAutoFilter(t(two)), columns: { 3: { custom: [{ operator: 'lessThan', value: '3' }] } } }, 'Filter', two)
    expect(hidden()).toEqual([2, 3, 4])
    expect(t(two).filter).toEqual({ columns: { 0: { custom: [{ operator: 'lessThan', value: '3' }] } } })
    applyAutoFilter(wb, s.id, undefined, 'Clear', one)
    expect([hidden(), t(one).filter]).toEqual([[3, 4], undefined])
    wb.undo()
    expect(hidden()).toEqual([2, 3, 4])
    expect(s.props.autoFilter).toBeUndefined()
  })
  it('equals understands wildcards', () => {
    expect([testCustom('equals', 'b*', 'Bee', 'Bee'), testCustom('equals', 'b?', 'Bee', 'Bee'), testCustom('notEqual', '*e', 'Bee', 'Bee'), testCustom('equals', 'a~*(1)', 'a*(1)', 'a*(1)')]).toEqual([true, false, false, true])
  })
})

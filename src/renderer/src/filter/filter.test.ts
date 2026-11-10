import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import { applyAutoFilter, computeFilteredRows, distinctValues, testCustom } from './logic'
import { adjustDecimals, presetFor } from '../format/numfmt'

describe('autofilter logic', () => {
  const wb = new Workbook()
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Name', 'Qty'], ['apple', 5], ['pear', 12], ['plum', 3], ['apple', 20]])
  const range = parseRange('A1:B5')!
  it('filters by values', () => {
    const hidden = computeFilteredRows(wb, s, { range, columns: { 0: { values: ['apple'] } } })
    expect([...hidden].sort()).toEqual([2, 3])
  })
  it('filters by custom conditions and top10', () => {
    expect([...computeFilteredRows(wb, s, { range, columns: { 1: { custom: [{ operator: 'greaterThan', value: '4' }] } } })]).toEqual([3])
    expect([...computeFilteredRows(wb, s, { range, columns: { 0: { custom: [{ operator: 'beginsWith', value: 'p' }] } } })].sort()).toEqual([1, 4])
    expect([...computeFilteredRows(wb, s, { range, columns: { 1: { top10: { top: true, percent: false, value: 2 } } } })].sort()).toEqual([1, 3])
    expect(testCustom('contains', 'pp', 'apple', 'apple')).toBe(true)
  })
  it('lists distinct values', () => {
    expect(distinctValues(wb, s, range, 0).map((d) => [d.text, d.count])).toEqual([['apple', 2], ['pear', 1], ['plum', 1]])
  })
  it('applies as one undoable step', () => {
    applyAutoFilter(wb, s.id, { range, columns: { 0: { values: ['pear'] } } })
    expect([...s.hiddenRows].sort()).toEqual([1, 3, 4])
    expect(s.props.autoFilter?.columns[0].values).toEqual(['pear'])
    wb.undo()
    expect(s.hiddenRows.size).toBe(0)
  })
})

describe('number format helpers', () => {
  it('adjusts decimals', () => {
    expect(adjustDecimals('General', 1, 3.14)).toBe('0.000')
    expect(adjustDecimals(undefined, -1, 3.14)).toBe('0.0')
    expect(adjustDecimals('0.00', 1, 0)).toBe('0.000')
    expect(adjustDecimals('0.0', -1, 0)).toBe('0')
    expect(adjustDecimals('0', 1, 0)).toBe('0.0')
    expect(adjustDecimals('#,##0', 2, 0)).toBe('#,##0.00')
    expect(adjustDecimals('0.00%', -1, 0)).toBe('0.0%')
    expect(adjustDecimals('"$"#,##0.00', 1, 0)).toBe('"$"#,##0.000')
    expect(adjustDecimals('0.00E+00', -1, 0)).toBe('0.0E+00')
  })
  it('identifies presets', () => {
    expect(presetFor('m/d/yyyy')?.id).toBe('shortDate')
    expect(presetFor('0.0%')?.id).toBe('percent')
    expect(presetFor(undefined)?.id).toBe('general')
  })
})

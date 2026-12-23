import { describe, expect, it } from 'vitest'
import { listFunctions } from '@core/engine'
import type { PivotDef } from '@core/pivot/types'
import { callAtCaret, listNavIndex, placeField, previewText, removeFrom, searchFunctions, keepValueRefs, placeChip, VALUES_CHIP, valuesChipAt } from './logic'

describe('Insert Function search', () => {
  const all = listFunctions()
  it('ranks names before description matches', () => {
    expect(searchFunctions(all, 'sum')[0].name).toBe('SUM')
    expect(searchFunctions(all, 'SUMIF').map((f) => f.name).slice(0, 3)).toContain('SUMIFS')
    const pay = searchFunctions(all, 'loan payment').map((f) => f.name)
    expect(pay[0]).toBe('PMT')
    expect(searchFunctions(all, 'zzzzqqq')).toEqual([])
    expect(searchFunctions(all, '  ')).toBe(all)
  })
})

describe('Insert Function list keyboard navigation', () => {
  const names = ['ABS', 'ACOS', 'AND', 'BASE', 'COS', 'COUNT', 'SUM', 'SUMIF', 'TAN', 'VALUE', 'XOR']
  it('moves with arrows, Home/End and pages, clamped to the list', () => {
    expect(listNavIndex('ArrowDown', 0, names)).toBe(1)
    expect(listNavIndex('ArrowDown', 10, names)).toBe(10)
    expect(listNavIndex('ArrowUp', 0, names)).toBe(0)
    expect(listNavIndex('ArrowUp', 5, names)).toBe(4)
    expect(listNavIndex('Home', 7, names)).toBe(0)
    expect(listNavIndex('End', 2, names)).toBe(10)
    expect(listNavIndex('PageDown', 1, names, 4)).toBe(5)
    expect(listNavIndex('PageDown', 9, names, 4)).toBe(10)
    expect(listNavIndex('PageUp', 3, names, 4)).toBe(0)
    expect(listNavIndex('ArrowDown', -1, names)).toBe(0)
  })
  it('jumps to the next item by first letter, wrapping, and ignores other keys', () => {
    expect(listNavIndex('s', 0, names)).toBe(6)
    expect(listNavIndex('S', 6, names)).toBe(7)
    expect(listNavIndex('s', 7, names)).toBe(6)
    expect(listNavIndex('a', 2, names)).toBe(0)
    expect(listNavIndex('q', 0, names)).toBeNull()
    expect(listNavIndex(' ', 0, names)).toBeNull()
    expect(listNavIndex('Tab', 0, names)).toBeNull()
    expect(listNavIndex('ArrowDown', 0, [])).toBeNull()
  })
})

describe('callAtCaret', () => {
  it('finds the innermost call and splits its arguments', () => {
    const t = '=IF(A1>0,SUM(B1:B3,4),"x")'
    expect(callAtCaret(t, t.indexOf('B1'))).toEqual({ name: 'SUM', start: 9, end: 21, args: ['B1:B3', '4'] })
    expect(callAtCaret(t, 2)).toEqual({ name: 'IF', start: 1, end: t.length, args: ['A1>0', 'SUM(B1:B3,4)', '"x"'] })
    expect(callAtCaret('=VLOOKUP(A1,', 12)).toEqual({ name: 'VLOOKUP', start: 1, end: 12, args: ['A1', ''] })
    expect(callAtCaret('=SUM()', 5)).toEqual({ name: 'SUM', start: 1, end: 6, args: [] })
    expect(callAtCaret('=A1+B1', 3)).toBeNull()
  })
})

describe('previewText', () => {
  it('formats values like Excel’s argument previews', () => {
    expect(previewText(0.05 / 12)).toBe('0.004166666667')
    expect(previewText(599.999992242461)).toBe('599.9999922')
    expect(previewText('hi')).toBe('"hi"')
    expect(previewText(true)).toBe('TRUE')
    expect(previewText({ type: 'error', code: '#N/A' })).toBe('#N/A')
    expect(previewText([[1, 2], [3, 4]])).toBe('{1,2;3,4}')
    expect(previewText(undefined)).toBe('')
  })
})

describe('pivot field placement', () => {
  const p: PivotDef = {
    id: 'p', name: 'P', source: { sheetId: 's', range: { start: { row: 0, col: 0 }, end: { row: 5, col: 3 } } }, location: { row: 0, col: 0 },
    rows: [{ field: 'Region', sort: 'desc' }], cols: [], values: [{ field: 'Sales', agg: 'sum' }], filters: [{ field: 'Qtr', selected: ['Q1'] }]
  }
  it('moves a field between Rows/Columns/Filters keeping its settings and uniqueness', () => {
    expect(placeField(p, 'Region', 'cols', 0, 'rows', 0)).toMatchObject({ rows: [], cols: [{ field: 'Region', sort: 'desc' }] })
    expect(placeField(p, 'Qtr', 'rows', 0, null, -1)).toMatchObject({ rows: [{ field: 'Qtr' }, { field: 'Region', sort: 'desc' }], filters: [] })
    expect(placeField(p, 'Qtr', 'filters', 0, 'filters', 0).filters).toEqual([{ field: 'Qtr', selected: ['Q1'] }])
  })
  it('adds value fields (duplicates allowed) and reorders', () => {
    const two = placeField(p, 'Sales', 'values', 1, null, -1, 'count')
    expect(two.values).toEqual([{ field: 'Sales', agg: 'sum' }, { field: 'Sales', agg: 'count' }])
    const q = { ...p, ...two } as PivotDef
    expect(placeField(q, 'Sales', 'values', 0, 'values', 1).values).toEqual([{ field: 'Sales', agg: 'count' }, { field: 'Sales', agg: 'sum' }])
    expect(removeFrom(q, 'values', 0)).toEqual({ values: [{ field: 'Sales', agg: 'count' }] })
  })
  it('moves the Values chip, and fields around it', () => {
    const q = { ...p, rows: [{ field: 'Region' }, { field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }, { field: 'Units', agg: 'sum' }] } as PivotDef
    expect(valuesChipAt(p, 'cols')).toBe(-1)
    expect([valuesChipAt(q, 'cols'), valuesChipAt(q, 'rows')]).toEqual([0, -1])
    expect(placeChip(q, VALUES_CHIP, 'rows', 1, 'cols', -1)).toEqual({ valuesOn: 'rows', valuesAt: 1 })
    expect(placeChip(q, VALUES_CHIP, 'filters', 0, 'cols', -1)).toBeNull()
    const r = { ...q, valuesOn: 'rows', valuesAt: 1 } as PivotDef
    // Region | Values | Product: a field put before the chip moves it along, one taken away before it as well.
    expect(placeChip(r, 'Year', 'rows', 1, null, -1)).toMatchObject({ rows: [{ field: 'Region' }, { field: 'Year' }, { field: 'Product' }], valuesAt: 2 })
    expect(placeChip(r, 'Year', 'rows', 2, null, -1)).toMatchObject({ rows: [{ field: 'Region' }, { field: 'Year' }, { field: 'Product' }], valuesAt: 1 })
    expect(placeChip(r, 'Region', 'cols', 0, 'rows', 0)).toMatchObject({ rows: [{ field: 'Product' }], cols: [{ field: 'Region' }], valuesAt: 0 })
  })
  it('keeps sorts and filters on the value field they mean', () => {
    const [sales, units] = [{ field: 'Sales', agg: 'sum' as const }, { field: 'Units', agg: 'sum' as const }]
    const q = { ...p, rows: [{ field: 'Region', sortByValue: { value: 1, order: 'desc' }, valueFilter: { op: 'top', by: 1, value: 3, unit: 'items' } }], values: [sales, units] } as PivotDef
    expect(keepValueRefs(q, { values: [units, sales] }).rows).toMatchObject([{ sortByValue: { value: 0 }, valueFilter: { by: 0 } }])
    expect(keepValueRefs(q, { values: [sales] }).rows).toEqual([{ field: 'Region' }])
    expect(keepValueRefs(q, { values: [sales, { ...units, agg: 'max' }] }).rows).toBeUndefined()
  })
})

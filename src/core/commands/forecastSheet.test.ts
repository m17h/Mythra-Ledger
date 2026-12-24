import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { book, type TestBook } from '../engine/testutil'
import { parseRange } from '../model/address'
import { dateToSerial } from '../model/dates'

const R = (a: string) => parseRange(a)!

/** Two years by month: trend 3, a wave of 20 (scripts/excel/make-whatif.ps1). */
function sales(): TestBook {
  const cells: Record<string, string | number> = { A1: 'Month', B1: 'Sales' }
  for (let i = 0; i < 24; i++) { cells[`A${i + 2}`] = dateToSerial(2024, i + 1, 1); cells[`B${i + 2}`] = 100 + 3 * i + 20 * Number(Math.sin((2 * Math.PI * i) / 12).toFixed(6)) }
  const b = book(cells)
  cmd.formatRange(b.wb, b.sheetId, R('A2:A25'), { numberFormat: 'mmm yyyy' })
  return b
}

describe('forecast sheet', () => {
  it('starts from the data around the selection', () => {
    const b = sales()
    // (Excel finds a season only when it fits 2.5 times into the series: not a year in two.)
    expect(cmd.forecastSetup(b.wb, b.sheetId, R('B5'))).toMatchObject({ timeline: 'Sheet1!$A$1:$A$25', values: 'Sheet1!$B$1:$B$25', names: ['Month', 'Sales'], season: 1, last: dateToSerial(2025, 12, 1), end: dateToSerial(2026, 8, 1), isDate: true, format: 'mmm yyyy' })
    expect(() => cmd.forecastSetup(b.wb, b.sheetId, R('H20'))).toThrow(/Select a timeline/)
  })

  it('makes tables, formulas and a chart like Excel, one undo step', () => {
    const b = sales()
    const id = cmd.createForecastSheet(b.wb, b.sheetId, { timeline: 'A1:A25', values: 'B1:B25', end: dateToSerial(2026, 7, 1), season: 12, statistics: true })
    const s = b.wb.getSheet(id)!
    expect(b.wb.sheets.map((x) => x.name)).toEqual(['Sheet1 Forecast', 'Sheet1'])
    expect(s.props.tables.map((t) => [t.range.end.row, t.columns.map((c) => c.name)])).toEqual([[31, ['Month', 'Sales', 'Forecast(Sales)', 'Lower Confidence Bound(Sales)', 'Upper Confidence Bound(Sales)']], [7, ['Statistic', 'Value']]])
    expect(s.getCell(25, 2)?.formula).toBe('FORECAST.ETS(A26,$B$2:$B$25,$A$2:$A$25,12,1)')
    expect(s.getCell(25, 4)?.formula).toBe('C26+FORECAST.ETS.CONFINT(A26,$B$2:$B$25,$A$2:$A$25,0.95,12,1)')
    expect([2, 3, 4].map((c) => s.getValue(24, c))).toEqual([1, 1, 1].map(() => s.getValue(24, 1)))
    // Excel's answers for the same data
    ;[172, 185, 195.3205, 201, 201.3205, 197, 190].forEach((v, i) => { expect(s.getValue(25 + i, 2)).toBeCloseTo(v, 1); expect(s.getValue(25 + i, 0)).toBe(dateToSerial(2026, 1 + i, 1)) })
    expect(s.props.charts[0]).toMatchObject({ type: 'line', legend: 'bottom' })
    expect(s.props.charts[0].series.map((x) => x.values)).toEqual(['B', 'C', 'D', 'E'].map((c) => `'Sheet1 Forecast'!$${c}$2:$${c}$32`))
    b.wb.undo()
    expect(b.wb.sheets).toHaveLength(1)
    b.wb.redo()
    expect(b.wb.sheets[0].getValue(25, 2)).toBeCloseTo(172, 1)
  })

  it('starts earlier, without bounds, as columns, other steps, aggregates', () => {
    const b = sales()
    const s = b.wb.getSheet(cmd.createForecastSheet(b.wb, b.sheetId, { timeline: 'A:A', values: 'B:B', start: dateToSerial(2025, 6, 1), end: dateToSerial(2026, 2, 1), confidence: null, chart: 'column', aggregate: 7, missing: 'zeros' }))!
    expect(s.getCell(18, 2)?.formula).toBeUndefined()
    expect(s.getCell(19, 2)?.formula).toBe('FORECAST.ETS(A20,$B$2:$B$19,$A$2:$A$19,1,0,7)')
    expect(s.getValue(24, 1)).not.toBeNull()
    expect(s.getValue(26, 0)).toBe(dateToSerial(2026, 2, 1))
    expect(s.props.tables[0].columns).toHaveLength(3)
    const q = book({ A1: 45000, B1: 45007, C1: 45014, D1: 45021, A2: 1, B2: 2, C2: 3, D2: 4 })
    const f = q.wb.getSheet(cmd.createForecastSheet(q.wb, q.sheetId, { timeline: 'A1:D1', values: 'A2:D2', end: 45036 }))!
    expect([f.getValue(0, 0), f.getValue(5, 0), f.getValue(6, 0), f.getValue(7, 0)]).toEqual(['Timeline', 45028, 45035, null])
    expect(f.getValue(5, 2)).toBeCloseTo(5, 3)
  })

  it('refuses what cannot be forecast', () => {
    const b = sales(), make = (o: Partial<cmd.ForecastOptions>) => () => cmd.createForecastSheet(b.wb, b.sheetId, { timeline: 'A1:A25', values: 'B1:B25', ...o })
    expect(make({ timeline: 'A1:B25' })).toThrow(/one row or one column/)
    expect(make({ values: 'B1:B20' })).toThrow(/same size/)
    expect(make({ values: 'xx' })).toThrow(/not a valid reference/)
    expect(make({ end: 1 })).toThrow(/end after/)
    expect(make({ start: 1 })).toThrow(/at least two points/)
    expect(make({ confidence: 2 })).toThrow(/between 0% and 100%/)
    expect(make({ season: 1.5 })).toThrow(/whole number/)
    b.set('A5', 'x')
    expect(make({})).toThrow(/dates or numbers/)
    b.set('A5', 60000)
    expect(make({})).toThrow(/even step/)
    expect(b.wb.sheets).toHaveLength(1)
  })
})

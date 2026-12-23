import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { book } from '../engine/testutil'
import { parseRange } from '../model/address'

const R = (a: string) => parseRange(a)!

describe('what-if inputs as text', () => {
  it('data tables', () => {
    const b = book({ A1: 2, A2: '=A1*10', C2: 3, C3: 4, D1: '=A2' })
    expect(() => cmd.dataTableFromText(b.wb, b.sheetId, R('C1:D3'), '', '')).toThrow(cmd.BAD_INPUT_CELL)
    expect(() => cmd.dataTableFromText(b.wb, b.sheetId, R('C1:D3'), '', 'A1:A2')).toThrow(/single cell/)
    cmd.addSheet(b.wb, 'Other')
    expect(() => cmd.dataTableFromText(b.wb, b.sheetId, R('C1:D3'), '', 'Other!A1')).toThrow(/same sheet/)
    cmd.dataTableFromText(b.wb, b.sheetId, R('C1:D3'), '', '$A$1')
    expect([b.get('D2'), b.get('D3')]).toEqual([30, 40])
  })

  it('scenarios and their reports', () => {
    const b = book({ A1: 2, A2: 'x', A3: '=A1*10' })
    cmd.defineName(b.wb, { name: 'Input', formula: 'Sheet1!$A$1' })
    expect(cmd.scenarioFields(b.wb, b.sheetId, 'Input,A2')).toEqual([{ cell: '$A$1', name: 'Input', value: '2' }, { cell: '$A$2', value: 'x' }])
    cmd.saveScenario(b.wb, b.sheetId, null, { name: ' Big ', cells: '$A$1,$A$2', values: ['=5+5', 'y'], comment: 'c' })
    cmd.saveScenario(b.wb, b.sheetId, 'big', { name: 'Bigger', cells: 'A1', values: ['20'] })
    expect(b.wb.getSheet(b.sheetId)!.props.scenarios).toMatchObject([{ name: 'Bigger', cells: [{ row: 0, col: 0, value: 20 }] }])
    expect(() => cmd.saveScenario(b.wb, b.sheetId, null, { name: 'z', cells: 'A1:A2', values: ['1'] })).toThrow(/every changing cell/)
    expect(() => cmd.scenarioFields(b.wb, b.sheetId, 'Nope!A1')).toThrow(/not a valid reference/)
    const id = cmd.scenarioReport(b.wb, b.sheetId, 'summary', 'A3')
    expect(b.wb.getSheet(id)!.name).toBe('Scenario Summary')
    expect(b.wb.getSheet(cmd.scenarioReport(b.wb, b.sheetId, 'pivot', 'A3'))!.props.pivots).toHaveLength(1)
  })

  it('previews a forecast with the numbers of its sheet', () => {
    const cells: Record<string, number> = {}
    for (let i = 1; i <= 12; i++) { cells[`A${i}`] = i; cells[`B${i}`] = 10 + 2 * i + (i % 3) }
    const b = book(cells), o: cmd.ForecastOptions = { timeline: 'A1:A12', values: 'B1:B12', start: 9, end: 15 }
    const p = cmd.forecastPreview(b.wb, b.sheetId, o), s = b.wb.getSheet(cmd.createForecastSheet(b.wb, b.sheetId, o))!
    const col = (c: number) => p.times.map((_, i) => s.getValue(i + 1, c))
    expect([p.times, p.values, p.forecast, p.lower, p.upper]).toEqual([0, 1, 2, 3, 4].map(col))
  })
})

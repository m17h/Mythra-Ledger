import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { book } from '../engine/testutil'
import { parseRange } from '../model/address'

const R = (a: string) => parseRange(a)!
const data = () => book({ A1: 'Item', B1: 'Q1', C1: 'Q2', A2: 'Pear', B2: 1, C2: 2, A3: 'Fig', B3: 3, C3: 4 })

describe('quick analysis', () => {
  it('knows headings, labels and kind of data', () => {
    const b = data()
    expect(cmd.quickInfo(b.wb, b.sheetId, R('A1:C3'))).toEqual({ data: R('B2:C3'), header: true, labels: true, numeric: true, middle: 3 })
    expect(cmd.quickInfo(b.wb, b.sheetId, R('A2:A3'))).toMatchObject({ data: R('A2:A3'), numeric: false })
    expect(cmd.quickInfo(b.wb, b.sheetId, R('B2'))).toBeNull()
    expect(cmd.quickInfo(b.wb, b.sheetId, R('H1:J9'))).toBeNull()
  })

  it('totals below and to the right, one undo step each', () => {
    const b = data(), f = (a: string) => { const c = R(a).start; return b.wb.getSheet(b.sheetId)!.getCell(c.row, c.col)?.formula }
    cmd.quickTotals(b.wb, b.sheetId, R('A1:C3'), 'sum', 'below')
    expect([b.get('A4'), f('B4'), b.get('C4')]).toEqual(['Sum', 'SUM(B2:B3)', 6])
    expect(() => cmd.quickTotals(b.wb, b.sheetId, R('A1:C3'), 'count', 'below')).toThrow(/There is data in A4:C4/)
    b.wb.undo()
    expect(b.get('A4')).toBeNull()
    cmd.quickTotals(b.wb, b.sheetId, R('A1:C3'), 'percent', 'right')
    expect([b.get('D1'), f('D2'), b.get('D3')]).toEqual(['% Total', 'SUM(B2:C2)/SUM($B$2:$C$3)', 0.7])
    b.wb.undo()
    cmd.quickTotals(b.wb, b.sheetId, R('A1:C3'), 'running', 'right')
    expect([f('D3'), b.get('D2'), b.get('D3')]).toEqual(['SUM($B$2:C3)', 3, 10])
    b.wb.undo()
    cmd.quickTotals(b.wb, b.sheetId, R('A1:C3'), 'running', 'below')
    expect([b.get('B4'), b.get('C4')]).toEqual([4, 10])
  })

  it('formats and sparklines', () => {
    const b = data(), cfs = () => b.wb.getSheet(b.sheetId)!.props.conditionalFormats
    for (const k of ['dataBar', 'colorScale', 'iconSet', 'top10', 'duplicate', 'unique'] as const) cmd.quickFormat(b.wb, b.sheetId, R('A1:C3'), k)
    cmd.quickFormat(b.wb, b.sheetId, R('A1:C3'), 'greaterThan', '2')
    expect(cfs().map((c) => c.rules[0].type)).toEqual(['dataBar', 'colorScale', 'iconSet', 'top10', 'duplicateValues', 'duplicateValues', 'cellIs'])
    expect(cfs()[0].ranges).toEqual([R('B2:C3')])
    expect(() => cmd.quickFormat(b.wb, b.sheetId, R('A1:C3'), 'greaterThan')).toThrow(/number/)
    cmd.quickFormat(b.wb, b.sheetId, R('A1:C3'), 'clear')
    expect(cfs()).toEqual([])
    cmd.quickSparklines(b.wb, b.sheetId, R('A1:C3'), 'line')
    expect(b.wb.getSheet(b.sheetId)!.props.sparklines![0].sparklines.map((s) => [s.location, s.source])).toEqual([[{ row: 1, col: 3 }, 'Sheet1!B2:C2'], [{ row: 2, col: 3 }, 'Sheet1!B3:C3']])
  })
})

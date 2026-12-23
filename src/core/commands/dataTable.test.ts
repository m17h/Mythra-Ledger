import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { book, type TestBook } from '../engine/testutil'
import { parseAddress, parseRange, type RangeAddress } from '../model/address'

const R = (a: string): RangeAddress => parseRange(a)!
const A = (a: string) => parseAddress(a)!

/** A loan as in Excel's own example; the expected numbers below are Excel's. */
function loan(): TestBook {
  const b = book({ A1: 'Price', B1: 200000, A2: 'Rate', B2: 0.06, A3: 'Years', B3: 30, B4: '=-PMT(B2/12,B3*12,B1)' })
  b.fill('D1', [[null, '=B4', '=E1*2'], [0.05, null, null], [0.06, null, null], [0.07, null, null]])
  b.fill('D7', [['=B4', 100000, 200000, 300000], [15, null, null, null], [30, null, null, null]])
  b.fill('D12', [[null, 0.05, 0.06], ['=B4', null, null]])
  return b
}
const near = (got: unknown[][], want: number[][]) => got.forEach((r, i) => r.forEach((v, j) => expect(v as number).toBeCloseTo(want[i][j], 7)))
const COLUMN = [[1073.6432460242781, 2147.2864920485563], [1199.1010503055047, 2398.2021006110094], [1330.6049903583664, 2661.2099807167328]]
const BOTH = [[843.85682804845135, 1687.7136560969027, 2531.5704841453539], [599.55052515275236, 1199.1010503055047, 1798.651575458257]]

describe('data tables', () => {
  it('one-variable (column and row) and two-variable tables give the results of Excel', () => {
    const b = loan()
    cmd.createDataTable(b.wb, b.sheetId, R('D1:F4'), { col: A('B2') })
    cmd.createDataTable(b.wb, b.sheetId, R('D7:G9'), { row: A('B1'), col: A('B3') })
    cmd.createDataTable(b.wb, b.sheetId, R('D12:F13'), { row: A('B2') })
    near(b.range('E2:F4'), COLUMN)
    near(b.range('E8:G9'), BOTH)
    near(b.range('E13:F13'), [[1073.6432460242781, 1199.1010503055047]])
    const s = b.wb.sheets[0]
    expect(s.getCell(3, 5)).toMatchObject({ formula: 'TABLE(,B2)', arrayRange: R('E2:F4') })
    expect(s.getCell(7, 4)?.formula).toBe('TABLE(B1,B3)')
    // the input cells are untouched
    expect(b.range('B1:B3')).toEqual([[200000], [0.06], [30]])
  })

  it('follows the axis values, the formula and what it reads; one undo step', () => {
    const b = loan()
    cmd.createDataTable(b.wb, b.sheetId, R('D7:G9'), { row: A('B1'), col: A('B3') })
    b.set('B2', 0)
    expect(b.get('E8')).toBeCloseTo(100000 / 180, 8)
    b.set('E7', 180)
    expect(b.get('E8')).toBeCloseTo(1, 8)
    b.set('D8', 1)
    expect(b.get('E8')).toBeCloseTo(15, 8)
    b.set('D7', '=B1+B3')
    expect(b.range('E8:G9')).toEqual([[181, 200001, 300001], [210, 200030, 300030]])
    for (let i = 0; i < 4; i++) b.wb.undo()
    near(b.range('E8:G9'), BOTH)
    b.wb.undo()
    expect(b.range('E8:G9')).toEqual([[null, null, null], [null, null, null]])
    b.wb.redo()
    near(b.range('E8:G9'), BOTH)
  })

  it('reaches through other sheets, names, whole columns, lookups, spills and other data tables', () => {
    const b = book({ A1: 2, B1: '=Other!A1', C1: '=SUM(A:A)', D1: '=VLOOKUP(A1,Other!C1:D3,2,FALSE)', E1: '=SUM(G1#)', G1: '=SEQUENCE(A1)', F1: '=Twice' }, ['Other'])
    b.set('Other!A1', '=Sheet1!A1*10')
    b.fill('Other!C1', [[1, 'one'], [2, 'two'], [3, 'three']])
    cmd.defineName(b.wb, { name: 'Twice', formula: 'Sheet1!$A$1*2' } as never)
    b.fill('J1', [[null, '=B1', '=C1', '=D1', '=E1', '=F1'], [1], [3]])
    cmd.createDataTable(b.wb, b.sheetId, R('J1:O3'), { col: A('A1') })
    expect(b.range('K2:O3')).toEqual([[10, 1, 'one', 1, 2], [30, 3, 'three', 6, 6]])
    expect(b.get('G2')).toBe(2)
    // a table over a cell of that table
    b.fill('J10', [[null, '=K3'], [5]])
    cmd.createDataTable(b.wb, b.sheetId, R('J10:K11'), { col: A('J3') })
    expect(b.get('K11')).toBe(50)
  })

  it('a long chain of formulas and a circular one do not break a table', () => {
    const b = book({ A1: 1, C1: 7 })
    b.fill('B1', Array.from({ length: 3000 }, (_, i) => [i ? `=B${i}+1` : '=A1']))
    b.fill('E1', [[null, '=B3000'], [10], [20]])
    cmd.createDataTable(b.wb, b.sheetId, R('E1:F3'), { col: A('A1') })
    expect(b.range('F2:F3')).toEqual([[3009], [3019]])
  })

  it('"automatic except for data tables" keeps the results until F9', () => {
    const b = loan()
    cmd.createDataTable(b.wb, b.sheetId, R('D1:F4'), { col: A('B2') })
    b.wb.setWorkbookProps({ ...b.wb.props, calcMode: 'autoNoTable' })
    b.set('B1', 100000)
    near(b.range('E2:F4'), COLUMN)
    expect(b.get('B4')).toBeCloseTo(COLUMN[1][0] / 2, 8)
    b.eng.recalculate()
    near(b.range('E2:F4'), COLUMN.map((r) => r.map((v) => v / 2)))
    // a new table is calculated
    cmd.createDataTable(b.wb, b.sheetId, R('D12:F13'), { row: A('B2') })
    expect(b.get('E13')).toBeCloseTo(COLUMN[0][0] / 2, 7)
  })

  it('part of a table cannot change; the whole can be cleared', () => {
    const b = loan()
    cmd.createDataTable(b.wb, b.sheetId, R('D1:F4'), { col: A('B2') })
    const part = "You can't change part of a data table."
    expect(() => b.set('E3', 1)).toThrow(part)
    expect(() => cmd.clearRange(b.wb, b.sheetId, R('E3:E4'))).toThrow(part)
    expect(() => cmd.insertRows(b.wb, b.sheetId, 2, 1)).toThrow(part)
    expect(() => cmd.deleteCols(b.wb, b.sheetId, 5, 1)).toThrow(part)
    expect(() => cmd.createDataTable(b.wb, b.sheetId, R('D2:E4'), { col: A('B2') })).toThrow(part)
    cmd.clearRange(b.wb, b.sheetId, R('E2:F4'))
    expect(b.get('E2')).toBeNull()
  })

  it('a copy holds values, a cut moves the table', () => {
    const b = loan()
    cmd.createDataTable(b.wb, b.sheetId, R('D7:G9'), { row: A('B1'), col: A('B3') })
    cmd.pasteRange(b.wb, b.sheetId, R('J7'), cmd.snapshotRange(b.wb, b.sheetId, R('D7:G9')))
    near(b.range('K8:M9'), BOTH)
    expect(b.wb.sheets[0].getCell(7, 10)?.formula).toBeUndefined()
    cmd.moveRange(b.wb, b.sheetId, R('D7:G9'), b.sheetId, A('D20'))
    expect(b.wb.sheets[0].getCell(20, 4)).toMatchObject({ formula: 'TABLE(B1,B3)', arrayRange: R('E21:G22') })
    near(b.range('E21:G22'), BOTH)
    // moving an input cell takes the reference along
    cmd.moveRange(b.wb, b.sheetId, R('B1'), b.sheetId, A('H1'))
    expect(b.wb.sheets[0].getCell(20, 4)?.formula).toBe('TABLE(H1,B3)')
    near(b.range('E21:G22'), BOTH)
  })

  it('structural edits move the table and its inputs; a deleted input gives #REF! as in Excel', () => {
    const b = loan()
    cmd.createDataTable(b.wb, b.sheetId, R('D1:F4'), { col: A('B2') })
    cmd.insertRows(b.wb, b.sheetId, 0, 2)
    expect(b.wb.sheets[0].getCell(3, 4)).toMatchObject({ formula: 'TABLE(,B4)', arrayRange: R('E4:F6') })
    near(b.range('E4:F6'), COLUMN)
    cmd.renameSheet(b.wb, b.sheetId, 'Loan')
    near(b.range('E4:F6'), COLUMN)
    cmd.deleteCols(b.wb, b.sheetId, 1, 1)
    expect(b.wb.sheets[0].getCell(3, 3)?.formula).toBe('TABLE(,#REF!)')
    expect(b.get('D4')).toMatchObject({ code: '#REF!' })
    b.wb.undo()
    near(b.range('E4:F6'), COLUMN)
    const copy = cmd.duplicateSheet(b.wb, b.sheetId)
    expect(copy.getValue(3, 4)).toBeCloseTo(COLUMN[0][0], 7)
  })

  it('refuses what Excel refuses', () => {
    const b = loan()
    const make = (r: string, i: cmd.DataTableInputs) => () => cmd.createDataTable(b.wb, b.sheetId, R(r), i)
    expect(make('D1:F4', {})).toThrow('Input cell reference is not valid.')
    expect(make('D1:D4', { col: A('B2') })).toThrow('Selection is not valid')
    expect(make('D1:F4', { col: A('E3') })).toThrow('result cells')
    expect(make('D7:G9', { col: A('B2'), row: A('B2') })).toThrow('different')
    expect(() => b.set('Z1', '=TABLE(B1,B2)')).toThrow("That function isn't valid")
    expect(b.wb.undoLabel).not.toBe('Data table')
  })
})

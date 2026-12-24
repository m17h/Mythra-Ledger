import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { book } from '../engine/testutil'
import { formatAddress, parseRange } from '../model/address'
import type { Workbook } from '../model/workbook'
import type { PivotDef } from '../pivot/types'
import { regionOf, setUserRegion, US } from '../locale/region'
import * as cmd from './index'

const day = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569

let wb: Workbook
let sid: string
let id: string
const def = (): PivotDef => cmd.findPivot(wb, id)!.pivot
const home = () => cmd.findPivot(wb, id)!.sheetId
/** The report's cells as rows of values. */
const cells = (sheetId = home(), d = def()) => {
  const s = wb.getSheet(sheetId)!
  const { start, end } = d.output!
  const out: unknown[][] = []
  for (let r = start.row; r <= end.row; r++) out.push(Array.from({ length: end.col - start.col + 1 }, (_, i) => s.getValue(r, start.col + i)))
  return out
}
const cellOf = (value: unknown): [number, number] => {
  const s = wb.getSheet(home())!
  for (const [a, c] of s.cellsInRange(def().output!)) if (c.value === value) return [a.row, a.col]
  throw new Error(`no cell ${String(value)}`)
}
const make = (more: Partial<cmd.CreatePivotInput>) => {
  const p = cmd.createPivot(wb, { source: { sheetId: sid, range: parseRange('A1:E9')! }, newSheet: true, style: 'PivotStyleLight16', ...more })
  id = p.pivot.id
  return p
}

beforeEach(() => {
  const b = book({
    A1: 'Region', B1: 'Product', C1: 'Date', D1: 'Qty', E1: 'Sales',
    A2: 'East', B2: 'Apple', C2: day(2023, 1, 5), D2: 1, E2: 10,
    A3: 'West', B3: 'Apple', C3: day(2023, 2, 7), D3: 2, E3: 20,
    A4: 'East', B4: 'Pear', C4: day(2023, 5, 1), D4: 3, E4: 5,
    A5: 'West', B5: 'Pear', C5: day(2023, 11, 2), D5: 4, E5: 15,
    A6: 'East', B6: 'Fig', C6: day(2024, 1, 9), D6: 5, E6: 7,
    A7: 'West', B7: 'Fig', C7: day(2024, 2, 9), D7: 6, E7: 9,
    A8: 'East', B8: 'Apple', C8: day(2024, 7, 9), D8: 7, E8: 30,
    A9: 'West', B9: 'Pear', C9: day(2024, 8, 9), D9: 12, E9: 4
  })
  wb = b.wb
  sid = wb.sheets[0].id
  cmd.formatRange(wb, sid, parseRange('C2:C9')!, { numberFormat: 'm/d/yyyy' })
})

const sales = { field: 'Sales', agg: 'sum' as const }

describe('grouping', () => {
  it('groups a date field by several units and ungroups it, each one undo step', () => {
    make({ rows: [{ field: 'Date' }], values: [sales] })
    const before = cells()
    cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Date', units: ['years', 'quarters'] }])
    expect(def().rows.map((f) => f.field)).toEqual(['Years (Date)', 'Quarters (Date)'])
    expect(cells()).toEqual([
      ['Row Labels', 'Sum of Sales'], ['2023', 50], ['Qtr1', 30], ['Qtr2', 5], ['Qtr4', 15],
      ['2024', 50], ['Qtr1', 16], ['Qtr3', 34], ['Grand Total', 100]
    ])
    wb.undo()
    expect(cells()).toEqual(before)
    wb.redo()
    // Grouping again replaces the units.
    cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Quarters (Date)', units: ['months'] }])
    expect(def().rows.map((f) => f.field)).toEqual(['Months (Date)'])
    cmd.editPivot(wb, home(), id, [{ op: 'ungroup', field: 'Months (Date)' }])
    expect(def().rows).toEqual([{ field: 'Date' }])
    expect(def().groups).toBeUndefined()
    expect(cells()).toEqual(before)
  })
  it('groups numbers by start, end and step', () => {
    make({ rows: [{ field: 'Qty' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Qty', start: 1, end: 10, step: 5 }])
    expect(cells().slice(1)).toEqual([['1-5', 57], ['6-10', 39], ['>11', 4], ['Grand Total', 100]])
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Region', step: 5 }])).toThrow(/not numbers/)
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Qty', step: 0 }])).toThrow(/greater than 0/)
  })
  it('groups dates like Excel when the field is dropped in', () => {
    make({ values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'set', patch: { rows: [{ field: 'Date' }] } }, { op: 'autoGroup', field: 'Date' }])
    expect(def().rows.map((f) => f.field)).toEqual(['Years (Date)', 'Quarters (Date)', 'Months (Date)', 'Date'])
    expect(cells()).toEqual([['Row Labels', 'Sum of Sales'], ['2023', 50], ['2024', 50], ['Grand Total', 100]])
    // Text fields stay as they are.
    cmd.editPivot(wb, home(), id, [{ op: 'set', patch: { rows: [{ field: 'Region' }] } }, { op: 'autoGroup', field: 'Region' }])
    expect(def().rows).toEqual([{ field: 'Region' }])
  })
  it('groups selected items, renames the group, and takes it apart', () => {
    make({ rows: [{ field: 'Product' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'groupItems', field: 'Product', items: ['Apple', 'Pear'] }])
    expect(def().rows.map((f) => f.field)).toEqual(['Product2', 'Product'])
    expect(cells().slice(1)).toEqual([['Group1', 84], ['Apple', 60], ['Pear', 24], ['Fig', 16], ['Fig', 16], ['Grand Total', 100]])
    const [r, c] = cellOf('Group1')
    cmd.setCellInput(wb, home(), r, c, 'Tree fruit')
    expect(cells()[1]).toEqual(['Tree fruit', 84])
    cmd.editPivot(wb, home(), id, [{ op: 'groupItems', field: 'Product', items: ['Fig'], name: 'Other' }])
    expect(cells().map((x) => x[0])).toEqual(['Row Labels', 'Tree fruit', 'Apple', 'Pear', 'Other', 'Fig', 'Grand Total'])
    cmd.editPivot(wb, home(), id, [{ op: 'ungroup', field: 'Product2', items: ['Other'] }])
    expect(cells().map((x) => x[0])).toEqual(['Row Labels', 'Tree fruit', 'Apple', 'Pear', 'Fig', 'Fig', 'Grand Total'])
    cmd.editPivot(wb, home(), id, [{ op: 'ungroup', field: 'Product2' }])
    expect(def().rows).toEqual([{ field: 'Product' }])
  })
})

describe('calculations', () => {
  it('sums the fields of a calculated field first', () => {
    make({ rows: [{ field: 'Region' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'calcField', name: 'Price', formula: '=Sales/Qty' }, { op: 'set', patch: { values: [sales, { field: 'Price', agg: 'sum' }] } }])
    expect(cells()[1]).toEqual(['East', 52, 52 / 16])
    cmd.editPivot(wb, home(), id, [{ op: 'calcField', was: 'Price', name: 'Unit price', formula: 'Sales/Qty*2' }])
    expect(cells()[0][2]).toBe('Sum of Unit price')
    expect(cells()[1][2]).toBe(52 / 8)
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'calcField', name: 'Sales', formula: '1' }])).toThrow(/already exists/)
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'calcField', name: 'Bad', formula: 'Nope*2' }])).toThrow()
    const list = cmd.listPivotFormulas(wb, home(), id)
    expect(wb.getSheet(list)!.getValue(2, 2)).toBe('=Sales/Qty*2')
    wb.undo()
    cmd.editPivot(wb, home(), id, [{ op: 'removeCalcField', name: 'Unit price' }])
    expect(cells()[1]).toEqual(['East', 52])
  })
  it('works a calculated field out with zeros where there are no records', () => {
    const extra = { field: 'Extra', agg: 'sum' as const }
    make({ rows: [{ field: 'Date' }], cols: [{ field: 'Region' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'calcField', name: 'Extra', formula: '=Sales+1' }, { op: 'set', patch: { values: [extra] } }])
    expect(cells()[2].slice(1)).toEqual([11, 1, 11])
    cmd.editPivot(wb, home(), id, [{ op: 'calcField', was: 'Extra', name: 'Extra', formula: '=Sales/Qty' }])
    expect(cells()[2].slice(1)).toEqual([10, { type: 'error', code: '#DIV/0!' }, 10])
  })
  it('adds a calculated item', () => {
    make({ rows: [{ field: 'Product' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'calcItem', field: 'Product', name: 'Hard', formula: 'Apple+Pear' }])
    expect(cells().slice(1)).toEqual([['Apple', 60], ['Fig', 16], ['Pear', 24], ['Hard', 84], ['Grand Total', 184]])
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'groupItems', field: 'Product', items: ['Fig'] }])).not.toThrow()
    wb.undo()
    cmd.editPivot(wb, home(), id, [{ op: 'removeCalcItem', field: 'Product', name: 'Hard' }])
    expect(cells()).toHaveLength(5)
  })
})

describe('items', () => {
  it('collapses and expands from the cell, and moves and renames items', () => {
    make({ rows: [{ field: 'Region' }, { field: 'Product' }], values: [sales] })
    const [r, c] = cellOf('East')
    cmd.togglePivotItem(wb, home(), r, c)
    expect(cells().map((x) => x[0])).toEqual(['Row Labels', 'East', 'West', 'Apple', 'Fig', 'Pear', 'Grand Total'])
    cmd.togglePivotItem(wb, home(), r, c)
    expect(def().rows[0].collapsed).toBeUndefined()
    cmd.editPivot(wb, home(), id, [{ op: 'expand', field: 'Region', open: false }])
    expect(cells()).toHaveLength(4)
    cmd.editPivot(wb, home(), id, [{ op: 'expand', field: 'Region', open: true }, { op: 'moveItem', field: 'Product', item: 'Pear', to: 'first' }, { op: 'moveItem', field: 'Region', item: 'East', to: 'down' }])
    expect(cells().map((x) => x[0])).toEqual(['Row Labels', 'West', 'Pear', 'Apple', 'Fig', 'East', 'Pear', 'Apple', 'Fig', 'Grand Total'])
    const fig = cellOf('Fig')
    cmd.setCellInput(wb, home(), fig[0], fig[1], 'Figs')
    expect(cells().filter((x) => x[0] === 'Figs')).toHaveLength(2)
    // Typing another item's name moves that item here.
    const top = cellOf('Pear')
    cmd.setCellInput(wb, home(), top[0], top[1], 'Apple')
    expect(cells().slice(1, 5).map((x) => x[0])).toEqual(['West', 'Apple', 'Pear', 'Figs'])
  })
  it('renames fields by typing and refuses to change values', () => {
    make({ rows: [{ field: 'Region' }], values: [sales] })
    const at = def().location
    cmd.setCellInput(wb, home(), at.row, at.col, 'Area')
    cmd.setCellInput(wb, home(), at.row, at.col + 1, 'Turnover')
    expect(cells()[0]).toEqual(['Area', 'Turnover'])
    expect(() => cmd.setCellInput(wb, home(), at.row, at.col + 1, 'Sales')).toThrow(/already exists/)
    expect(() => cmd.setCellInput(wb, home(), at.row + 1, at.col + 1, '5')).toThrow(/PivotTable/)
    expect(cells()[1]).toEqual(['East', 52])
  })
  it('keeps or hides selected items and clears filters', () => {
    make({ rows: [{ field: 'Product' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'hideItems', field: 'Product', items: ['Pear'], only: true }])
    expect(cells().map((x) => x[0])).toEqual(['Row Labels', 'Pear', 'Grand Total'])
    cmd.editPivot(wb, home(), id, [{ op: 'clearFilters' }])
    expect(cells()).toHaveLength(5)
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'hideItems', field: 'Product', items: ['Pear', 'Fig', 'Apple'] }])).toThrow(/visible/)
  })
})

describe('sheets and places', () => {
  it('shows the source rows behind a value on a new sheet', () => {
    make({ rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [sales] })
    const [r, c] = cellOf(40) // East, Apple
    const n = wb.sheets.length
    const made = wb.getSheet(cmd.showPivotDetails(wb, home(), r, c))!
    expect(made.props.tables[0].range).toEqual(parseRange('A1:E3'))
    expect([made.getValue(1, 4), made.getValue(2, 4)]).toEqual([10, 30])
    expect(wb.styles.get(made.styleIdAt(1, 2)).numberFormat).toBe('m/d/yyyy')
    wb.undo()
    expect(wb.sheets).toHaveLength(n)
    expect(() => cmd.showPivotDetails(wb, home(), def().location.row, def().location.col)).toThrow(/Select a value/)
  })
  it('refuses to work on cells that show older data', () => {
    make({ rows: [{ field: 'Region' }], values: [sales] })
    const [r, c] = cellOf('East')
    cmd.setCellInput(wb, sid, 1, 0, 'North')
    expect(() => cmd.showPivotDetails(wb, home(), r, c + 1)).toThrow(/Refresh it first/)
  })
  it('moves a report, also to a new sheet', () => {
    make({ rows: [{ field: 'Region' }], values: [sales] })
    const before = cells()
    const from = home()
    cmd.movePivot(wb, from, id, { location: { row: 4, col: 3 } })
    expect(formatAddress(def().output!.start)).toBe('D5')
    expect(wb.getSheet(from)!.getValue(2, 0)).toBeNull()
    const place = cmd.movePivot(wb, from, id, { newSheet: true })
    expect(place.sheetId).not.toBe(from)
    expect(wb.getSheet(from)!.props.pivots).toEqual([])
    expect(cells()).toEqual(before)
    wb.undo()
    wb.undo()
    expect(home()).toBe(from)
    expect(cells()).toEqual(before)
  })
  it('makes a page for every item of a report filter', () => {
    make({ rows: [{ field: 'Product' }], values: [sales], filters: [{ field: 'Region' }] })
    const pages = cmd.showPivotPages(wb, home(), id, 'Region')
    expect(pages.map((p) => wb.getSheet(p)!.name)).toEqual(['East', 'West'])
    const west = wb.getSheet(pages[1])!.props.pivots![0]
    expect(west.filters[0].selected).toEqual(['West'])
    expect(cells(pages[1], west).at(-1)).toEqual(['Grand Total', 48])
    wb.undo()
    expect(wb.sheets).toHaveLength(2)
  })
  it('renames a PivotTable', () => {
    make({ rows: [{ field: 'Region' }], values: [sales] })
    cmd.editPivot(wb, home(), id, [{ op: 'rename', name: 'By region' }])
    expect(cmd.findPivot(wb, 'by region')?.pivot.id).toBe(id)
    make({ rows: [{ field: 'Product' }], values: [sales] })
    expect(() => cmd.editPivot(wb, home(), id, [{ op: 'rename', name: 'BY REGION' }])).toThrow(/already exists/)
  })
  it('says what a cell stands for', () => {
    make({ rows: [{ field: 'Region' }, { field: 'Product' }], cols: [{ field: 'Qty' }], values: [sales] })
    const [r, c] = cellOf('Apple')
    const s = home()
    expect(cmd.pivotCell(wb, s, r, c)).toMatchObject({ role: 'rowLabel', area: 'rows', field: 'Product', item: 'Apple' })
    expect(cmd.pivotCell(wb, s, r - 1, c)).toMatchObject({ field: 'Region', item: 'East', open: true })
    expect(cmd.pivotCell(wb, s, r, c + 1)).toMatchObject({ role: 'value', value: 0, rowItems: [{ field: 'Region', item: 'East' }, { field: 'Product', item: 'Apple' }], colItems: [{ field: 'Qty', item: '1' }] })
    expect(cmd.pivotCell(wb, sid, 0, 0)).toBeNull()
  })
})

describe('names of groups in the region of the user', () => {
  afterEach(() => void setUserRegion(US))
  it('show its signs, stay known by one name, and are found by either', () => {
    setUserRegion(regionOf('de-DE'))
    make({ rows: [{ field: 'Qty' }], values: [{ field: 'Sales', agg: 'sum' }] })
    cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Qty', start: 0.5, end: 4.5, step: 2 }])
    expect(cells().map((r) => r[0])).toEqual(expect.arrayContaining(['0,5-2,5', '2,5-4,5']))
    cmd.editPivot(wb, home(), id, [{ op: 'hideItems', field: 'Qty', items: ['0.5-2.5'] }])
    expect(cells().map((r) => r[0])).not.toContain('0,5-2,5')
    const s = wb.getSheet(home())!, name = `'${s.name}'!`, at = formatAddress({ row: def().output!.start.row, col: def().output!.start.col })
    for (const [i, x] of ['2,5-4,5', '2.5-4.5'].entries()) cmd.setCellInput(wb, sid, 20 + i, 0, `=GETPIVOTDATA("Sales",${name}${at},"Qty","${x}")`)
    expect([wb.getSheet(sid)!.getValue(20, 0), wb.getSheet(sid)!.getValue(21, 0)]).toEqual([20, 20])
    make({ rows: [{ field: 'Date' }], values: [{ field: 'Sales', agg: 'sum' }] })
    cmd.editPivot(wb, home(), id, [{ op: 'group', field: 'Date', units: ['days'], step: 200 }])
    expect(cells().map((r) => r[0])).toContain('05.01.2023 - 23.07.2023')
  })
})

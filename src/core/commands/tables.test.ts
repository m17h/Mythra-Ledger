import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { createEngine } from '../engine'
import { fromFileFormula, toFileFormula } from '../engine/fileformat'
import { localStructured, structuredRefFor, structuredToA1 } from '../engine/structured'
import { parseRange, parseAddress } from '../model/address'
import { tableStyle, tableCellStyle, TABLE_STYLE_GROUPS } from '../model/tableStyles'
import { themeColor } from '../model/theme'
import { tableAutoFilter } from '../model/tables'
import { Workbook } from '../model/workbook'
import type { CellValue } from '../model/types'

const R = (a: string) => parseRange(a)!
const A = (a: string) => parseAddress(a)!

function book(rows: (string | number | null)[][] = [['Item', 'Qty', 'Price'], ['a', 1, 10], ['b', 2, 20], ['c', 3, 30]], at = 'B2') {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, A(at), rows)
  const t = {
    wb,
    s,
    id: s.id,
    set: (a: string, v: string) => cmd.setCellInput(wb, s.id, A(a).row, A(a).col, v),
    v: (a: string): CellValue => s.getValue(A(a).row, A(a).col),
    f: (a: string) => s.getCell(A(a).row, A(a).col)?.formula,
    table: () => s.props.tables[0],
    names: () => s.props.tables[0].columns.map((c) => c.name),
    range: () => { const r = s.props.tables[0].range; return `${r.start.row},${r.start.col}:${r.end.row},${r.end.col}` }
  }
  return t
}

/** Everything a user could see, for "undo restores" checks. */
const snap = (wb: Workbook) => JSON.stringify({ names: wb.names, sheets: wb.sheets.map((s) => ({ p: s.props, c: [...s.cells].sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, c.value, c.formula, c.styleId]), h: [...s.hiddenRows].sort(), n: [...s.comments] })) })

/** Run `fn`, then check that undo takes everything back and redo brings it again, `steps` undo steps in all. */
function undoable(wb: Workbook, fn: () => void, steps = 1) {
  const before = snap(wb)
  fn()
  const after = snap(wb)
  for (let i = 0; i < steps; i++) wb.undo()
  expect(snap(wb)).toBe(before)
  for (let i = 0; i < steps; i++) wb.redo()
  expect(snap(wb)).toBe(after)
}

describe('create, convert, rename, resize', () => {
  it('creates a table with unique text headers and structured references work', () => {
    const t = book([['Item', 'Qty', 'qty', null, 2024], ['a', 1, 2, 3, 4]])
    undoable(t.wb, () => cmd.createTable(t.wb, t.id, R('B2:F3')))
    expect(t.names()).toEqual(['Item', 'Qty', 'qty2', 'Column1', '2024'])
    expect(t.v('D2')).toBe('qty2')
    expect(t.v('F2')).toBe('2024')
    t.set('H1', '=SUM(Table1[Qty])+Table1[[#Headers],[2024]]')
    expect(t.v('H1')).toBe(2025)
  })
  it('without headers inserts a header row above the data, only over the table', () => {
    const t = book([['a', 1], ['b', 2]])
    t.set('E2', 'beside'); t.set('H1', '=C3')
    undoable(t.wb, () => cmd.createTable(t.wb, t.id, R('B2:C3'), { headers: false }))
    expect([t.v('B2'), t.v('C2'), t.v('B3'), t.v('C4'), t.v('E2')]).toEqual(['Column1', 'Column2', 'a', 2, 'beside'])
    expect(t.range()).toBe('1,1:3,2')
    expect(t.f('H1')).toBe('C4')
  })
  it('refuses overlaps, unmerges, takes over the sheet filter', () => {
    const t = book()
    cmd.mergeCells(t.wb, t.id, R('B3:C3'))
    cmd.setSheetProps(t.wb, t.id, { autoFilter: { range: R('B2:D5'), columns: { 1: { values: ['a'] } } } })
    cmd.setHidden(t.wb, t.id, 'row', 3, 4, true)
    undoable(t.wb, () => cmd.createTable(t.wb, t.id, R('B2:D5')))
    expect(t.s.props.autoFilter).toBeUndefined()
    expect(t.s.props.merges).toEqual([])
    expect(t.s.hiddenRows.size).toBe(0)
    expect(() => cmd.createTable(t.wb, t.id, R('D5:E9'))).toThrow('overlap')
    expect(() => cmd.createTable(t.wb, t.id, R('G1:H2'), { name: 'Table1' })).toThrow('already exists')
    expect(() => cmd.createTable(t.wb, t.id, R('G1:H2'), { name: 'A1' })).toThrow('not a valid')
  })
  it('renames a table and every reference to it', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUM(Table1[Qty])+ROWS(Table1)&"Table1"')
    t.wb.setNames([{ name: 'Total', formula: 'SUM(Table1[Price])' }])
    undoable(t.wb, () => cmd.renameTable(t.wb, id, 'Sales'))
    expect(t.f('H1')).toBe('SUM(Sales[Qty])+ROWS(Sales)&"Table1"')
    expect(t.v('H1')).toBe('9Table1')
    expect(t.wb.names[0].formula).toBe('SUM(Sales[Price])')
    expect(() => cmd.renameTable(t.wb, id, 'total')).toThrow('already exists')
  })
  it('converts to a range: references become cells, the look stays', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUM(Table1[Qty])')
    t.set('E3', '=[@Qty]*2')
    cmd.autoExpandTables(t.wb, t.id, R('E3:E3'))
    const s2 = cmd.addSheet(t.wb, 'Other sheet')
    cmd.setCellInput(t.wb, s2.id, 0, 0, '=MAX(Table1[[#All],[Price]])')
    expect(t.names()).toEqual(['Item', 'Qty', 'Price', 'Column1'])
    undoable(t.wb, () => cmd.convertTableToRange(t.wb, id))
    expect(t.s.props.tables).toEqual([])
    expect(t.f('H1')).toBe('SUM($C$3:$C$5)')
    expect(t.f('E4')).toBe('$C4*2')
    expect(s2.getCell(0, 0)!.formula).toBe('MAX(Sheet1!$D$2:$D$5)')
    expect(t.wb.styles.get(t.s.styleIdAt(1, 1)).fill?.color).toBe('#4472C4')
    expect(t.wb.styles.get(t.s.styleIdAt(1, 1)).font).toMatchObject({ bold: true, color: '#FFFFFF' })
  })
  it('resizes: new headers, dropped columns become #REF!, the total row moves along', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUM(Table1[Price])'); t.set('H2', '=SUM(Table1[[Qty]:[Price]])')
    cmd.setTableOptions(t.wb, id, { totalsRow: true })
    undoable(t.wb, () => cmd.resizeTable(t.wb, id, R('B2:C8')))
    expect(t.names()).toEqual(['Item', 'Qty'])
    expect(t.f('H1')).toBe('SUM(#REF!)')
    expect(t.f('H2')).toBe('SUM(Table1[Qty])')
    expect(t.v('B8')).toBe('Total')
    expect(t.v('B6')).toBe(null)
    expect(() => cmd.resizeTable(t.wb, id, R('B3:C8'))).toThrow('headers must remain')
  })
})

describe('header and total cells', () => {
  it('typing a header renames the column and its references in the same step', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUM(Table1[Qty])'); t.set('H2', '=SUM(Table1[[Qty]:[Price]])')
    undoable(t.wb, () => t.set('C2', 'Units [x]'))
    expect(t.names()).toEqual(['Item', 'Units [x]', 'Price'])
    expect(t.f('H1')).toBe("SUM(Table1[Units '[x']])")
    expect([t.v('H1'), t.v('H2')]).toEqual([6, 66])
    t.set('C2', 'price')
    expect(t.names()).toEqual(['Item', 'price2', 'Price'])
    expect(t.v('C2')).toBe('price2')
    t.set('C2', '')
    expect(t.v('C2')).toBe('Column1')
    t.set('C2', '=1+1')
    expect([t.v('C2'), t.f('C2'), t.names()[1]]).toEqual(['2', undefined, '2'])
    expect(t.v('H1')).toBe(6)
  })
  it('swapping two headers by paste swaps the references', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUM(Table1[Qty])')
    cmd.setRangeInputs(t.wb, t.id, A('C2'), [['Price', 'Qty']])
    expect(t.names()).toEqual(['Item', 'Price', 'Qty'])
    expect(t.f('H1')).toBe('SUM(Table1[Price])')
    expect(t.v('H1')).toBe(6)
  })
  it('total row: defaults, functions, custom, typed cells, off and on again', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('C6', 'below')
    undoable(t.wb, () => cmd.setTableOptions(t.wb, id, { totalsRow: true }))
    expect([t.v('B6'), t.v('C6'), t.v('D6'), t.v('C7')]).toEqual(['Total', null, 60, 'below'])
    expect(t.f('D6')).toBe('SUBTOTAL(109,Table1[Price])')
    undoable(t.wb, () => cmd.setTotalsFunction(t.wb, id, 'Qty', 'average'))
    expect(t.f('C6')).toBe('SUBTOTAL(101,Table1[Qty])')
    expect(t.v('C6')).toBe(2)
    cmd.setTotalsFunction(t.wb, id, 'Item', 'custom', '=COUNTA([Item])*2')
    expect(t.v('B6')).toBe(6)
    t.set('D6', '=SUBTOTAL( 104, [Price])')
    expect(t.table().columns[2]).toEqual({ name: 'Price', totalsFunction: 'max' })
    t.set('D6', '=MIN([Price])')
    expect(t.table().columns[2]).toEqual({ name: 'Price', totalsFunction: 'custom', totalsFormula: 'MIN(Table1[Price])' })
    undoable(t.wb, () => cmd.setTableOptions(t.wb, id, { totalsRow: false }))
    expect([t.v('C6'), t.range()]).toEqual(['below', '1,1:4,3'])
    cmd.setTableOptions(t.wb, id, { totalsRow: true })
    expect([t.f('C6'), t.f('D6')]).toEqual(['SUBTOTAL(101,Table1[Qty])', 'MIN(Table1[Price])'])
  })
  it('header row off and on', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    undoable(t.wb, () => cmd.setTableOptions(t.wb, id, { headerRow: false }))
    expect([t.v('B2'), t.range()]).toEqual([null, '2,1:4,3'])
    undoable(t.wb, () => cmd.setTableOptions(t.wb, id, { headerRow: true }))
    expect([t.v('B2'), t.range()]).toEqual(['Item', '1,1:4,3'])
  })
})

describe('rows and columns', () => {
  it('inserts rows only in the table columns; references and calculated columns follow', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('E3', '=[@Qty]*[@Price]')
    cmd.autoExpandTables(t.wb, t.id, R('E3:E3'))
    t.set('G4', 'beside'); t.set('B7', 'below'); t.set('H1', '=C4'); t.set('H2', '=SUM(C3:C5)'); t.set('H3', '=B7')
    undoable(t.wb, () => cmd.insertTableRows(t.wb, id, 3, 2))
    expect(t.range()).toBe('1,1:6,4')
    expect([t.v('G4'), t.v('B9'), t.v('C6'), t.v('C4')]).toEqual(['beside', 'below', 2, null])
    expect([t.f('H1'), t.f('H2'), t.f('H3')]).toEqual(['C6', 'SUM(C3:C7)', 'B9'])
    expect([t.f('E4'), t.v('E4'), t.v('E6')]).toEqual(['Table1[@Qty]*Table1[@Price]', 0, 40])
    undoable(t.wb, () => cmd.deleteTableRows(t.wb, id, 3, 4))
    expect([t.f('H1'), t.f('H2'), t.f('H3'), t.range()]).toEqual(['C4', 'SUM(C3:C5)', 'B7', '1,1:4,4'])
    undoable(t.wb, () => cmd.deleteTableRows(t.wb, id, 0, 99))
    expect(t.range()).toBe('1,1:2,4')
    expect([t.v('B3'), t.f('E3'), t.v('H1')]).toEqual([null, 'Table1[@Qty]*Table1[@Price]', { kind: 'error', code: '#REF!' }].map((x) => (typeof x === 'object' && x ? expect.anything() : x)))
  })
  it('refuses to shift another table apart but moves one lying wholly below', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    cmd.setRangeInputs(t.wb, t.id, A('B8'), [['x', 'y', 'z'], [1, 2, 3]])
    cmd.createTable(t.wb, t.id, R('B8:D9'))
    cmd.insertTableRows(t.wb, id, 3, 1)
    expect(t.s.props.tables[1].range).toEqual(R('B9:D10'))
    cmd.setRangeInputs(t.wb, t.id, A('D14'), [['p', 'q'], [1, 2]])
    cmd.createTable(t.wb, t.id, R('D14:E15'))
    const before = snap(t.wb)
    expect(() => cmd.insertTableRows(t.wb, id, 3, 1)).toThrow('shift cells in a table')
    expect(snap(t.wb)).toBe(before)
  })
  it('inserts and deletes columns, with unique headers and #REF! for what is gone', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('F3', 'beside'); t.set('B7', 'below'); t.set('H1', '=SUM(Table1[Qty])'); t.set('H9', '=F3')
    undoable(t.wb, () => cmd.insertTableColumns(t.wb, id, 2, 1))
    expect(t.names()).toEqual(['Item', 'Column1', 'Qty', 'Price'])
    expect([t.v('C2'), t.v('G3'), t.v('B7'), t.f('H9'), t.v('H1')]).toEqual(['Column1', 'beside', 'below', 'G3', 6])
    undoable(t.wb, () => cmd.deleteTableColumns(t.wb, id, 3, 3))
    expect(t.names()).toEqual(['Item', 'Column1', 'Price'])
    expect([t.f('H1'), t.v('F3')]).toEqual(['SUM(#REF!)', 'beside'])
  })
  it('Tab in the last cell: a row at the end, above the total row', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    cmd.setTableOptions(t.wb, id, { totalsRow: true })
    undoable(t.wb, () => expect(cmd.appendTableRow(t.wb, id)).toEqual({ row: 5, col: 1 }))
    expect([t.v('B7'), t.v('D7'), t.range()]).toEqual(['Total', 60, '1,1:6,3'])
    t.set('D6', '5')
    expect(t.v('D7')).toBe(65)
  })
})

describe('sheet edits', () => {
  it('sheet columns inserted / deleted / dragged keep headers and references right', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUM(Table1[Qty])')
    undoable(t.wb, () => cmd.insertCols(t.wb, t.id, 2, 1))
    expect([t.names(), t.v('C2')]).toEqual([['Item', 'Column1', 'Qty', 'Price'], 'Column1'])
    undoable(t.wb, () => cmd.moveLines(t.wb, t.id, 'col', 3, 1, 1))
    expect(t.names()).toEqual(['Qty', 'Item', 'Column1', 'Price'])
    expect([t.v('B2'), t.v('I1')]).toEqual(['Qty', 6])
    undoable(t.wb, () => cmd.deleteCols(t.wb, t.id, 1, 1))
    expect(t.f('H1')).toBe('SUM(#REF!)')
  })
  it('sheet rows: inserted ones get calculated columns, a deleted header does not eat data', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('E3', '=[@Qty]*2')
    cmd.autoExpandTables(t.wb, t.id, R('E3:E3'))
    undoable(t.wb, () => cmd.insertRows(t.wb, t.id, 3, 1))
    expect(t.f('E4')).toBe('Table1[@Qty]*2')
    undoable(t.wb, () => cmd.deleteRows(t.wb, t.id, 1, 1))
    expect([t.table().headerRow, t.range()]).toEqual([false, '1,1:4,4'])
  })
  it('cutting a whole table moves it; a duplicated sheet gets its own copy', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('F2', '=SUM(Table1[Qty])')
    undoable(t.wb, () => cmd.moveRange(t.wb, t.id, R('B2:D5'), t.id, A('B10')))
    expect([t.range(), t.v('F2'), t.v('B10'), t.v('B2')]).toEqual(['9,1:12,3', 6, 'Item', null])
    let copy!: ReturnType<typeof cmd.duplicateSheet>
    undoable(t.wb, () => { copy = cmd.duplicateSheet(t.wb, t.id) })
    copy = t.wb.sheets[1]
    expect(copy.props.tables[0].name).toBe('Table2')
    expect(copy.getCell(1, 5)!.formula).toBe('SUM(Table2[Qty])')
    cmd.setCellInput(t.wb, copy.id, 10, 2, '100')
    expect([copy.getValue(1, 5), t.v('F2')]).toEqual([105, 6])
  })
})

describe('automatic growth', () => {
  it('typing below adds a row as its own undo step, with formats, formulas and rules', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('E3', '=[@Qty]*[@Price]')
    cmd.autoExpandTables(t.wb, t.id, R('E3:E3'))
    cmd.formatRange(t.wb, t.id, R('D3:D5'), { numberFormat: '0.00' })
    t.wb.setSheetProp(t.id, 'dataValidations', [{ id: 'v', ranges: [R('C3:C5')], type: 'whole', formulas: ['1'], operator: 'greaterThan' }] as never)
    const typed = snap(t.wb)
    t.set('C6', '4')
    const edited = snap(t.wb)
    expect(cmd.autoExpandTables(t.wb, t.id, R('C6:C6'))).toBe(true)
    expect(t.range()).toBe('1,1:5,4')
    expect([t.f('E6'), t.v('E6')]).toEqual(['Table1[@Qty]*Table1[@Price]', 0])
    expect(t.wb.styles.get(t.s.styleIdAt(5, 3)).numberFormat).toBe('0.00')
    expect(t.s.props.dataValidations[0].ranges).toEqual([R('C3:C6')])
    t.wb.undo(); expect(snap(t.wb)).toBe(edited)
    t.wb.undo(); expect(snap(t.wb)).toBe(typed)
  })
  it('typing to the right adds a column; existing cells are never swallowed', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('E2', 'Item')
    expect(cmd.autoExpandTables(t.wb, t.id, R('E2:E2'))).toBe(true)
    expect(t.names()).toEqual(['Item', 'Qty', 'Price', 'Item2'])
    expect(t.v('E2')).toBe('Item2')
    t.set('B6', 'was here')
    t.set('C6', 'x')
    expect(cmd.autoExpandTables(t.wb, t.id, R('C6:C6'))).toBe(false)
    t.set('B6', ''); t.set('F9', '1')
    expect(cmd.autoExpandTables(t.wb, t.id, R('F9:F9'))).toBe(false)
    expect(cmd.autoExpandTables(t.wb, t.id, R('C6:C6'), { expand: false })).toBe(false)
  })
  it('a pasted block running past the last row and column grows both ways; not with a total row', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    cmd.setRangeInputs(t.wb, t.id, A('D5'), [[1, 2], [3, 4]])
    expect(cmd.autoExpandTables(t.wb, t.id, R('D5:E6'))).toBe(true)
    expect(t.range()).toBe('1,1:5,4')
    cmd.setTableOptions(t.wb, id, { totalsRow: true })
    t.set('B8', 'under')
    expect(cmd.autoExpandTables(t.wb, t.id, R('B8:B8'))).toBe(false)
  })
  it('calculated columns fill once, follow an edit, and leave typed values alone', () => {
    const t = book()
    cmd.createTable(t.wb, t.id, R('B2:E5'))
    t.set('E4', '=C4*2')
    expect(cmd.autoExpandTables(t.wb, t.id, R('E4:E4'), { fill: false })).toBe(false)
    expect(cmd.autoExpandTables(t.wb, t.id, R('E4:E4'))).toBe(true)
    expect([t.f('E3'), t.f('E5'), t.table().columns[3].calculatedFormula]).toEqual(['C3*2', 'C5*2', 'C3*2'])
    t.set('E3', '=C3*3')
    cmd.autoExpandTables(t.wb, t.id, R('E3:E3'))
    expect(t.f('E5')).toBe('C5*3')
    t.set('E4', '7')
    t.set('E5', '=C5*9')
    expect(cmd.autoExpandTables(t.wb, t.id, R('E5:E5'))).toBe(false)
    expect([t.v('E4'), t.f('E3')]).toEqual([7, 'C3*3'])
  })
})

describe('filters and SUBTOTAL', () => {
  it('a table filter follows its columns and counts as a filter for SUBTOTAL(9)', () => {
    const t = book()
    const id = cmd.createTable(t.wb, t.id, R('B2:D5'))
    t.set('H1', '=SUBTOTAL(9,Table1[Qty])')
    cmd.setHidden(t.wb, t.id, 'row', 3, 3, true)
    expect(t.v('H1')).toBe(6) // hidden by hand: 1-11 count it
    t.wb.transact('filter', () => {
      t.wb.setSheetProp(t.id, 'tables', [{ ...t.table(), filter: { columns: { 0: { values: ['a', 'c'] } } } }])
      t.wb.setRowHidden(t.id, 3, false); t.wb.setRowHidden(t.id, 3, true); t.wb.setRowHidden(t.id, 50, true)
    })
    expect(t.v('H1')).toBe(4)
    cmd.insertCols(t.wb, t.id, 0, 1)
    expect(Object.keys(tableAutoFilter(t.table()).columns)).toEqual(['2'])
    cmd.insertTableColumns(t.wb, id, 2, 1)
    expect(Object.keys(t.table().filter!.columns)).toEqual(['1'])
    cmd.setTableOptions(t.wb, id, { filterButton: false })
    expect(t.table().filter).toBeUndefined()
    expect(t.s.hiddenRows.has(3)).toBe(false)
  })
})

describe('structured reference text', () => {
  const t = book()
  cmd.createTable(t.wb, t.id, R('B2:D5'), { name: 'T' })
  const def = t.table()
  it.each([
    ['C3:C5', null, 'T[Qty]'], ['C3:C5', 'E9', 'T[Qty]'], ['C3:C5', 'D4', '[Qty]'], ['C4', 'D4', '[@Qty]'], ['C4', 'F4', 'T[@Qty]'], ['C4', 'F5', null],
    ['B3:D5', null, 'T'], ['B2:D5', null, 'T[#All]'], ['B2:D2', null, 'T[#Headers]'], ['C2', null, 'T[[#Headers],[Qty]]'], ['C3:D5', null, 'T[[Qty]:[Price]]'],
    ['C4:D4', 'F4', 'T[@[Qty]:[Price]]'], ['C2:C5', null, 'T[[#All],[Qty]]'], ['C3:C4', null, null], ['C3:E5', null, null]
  ])('%s from %s = %s', (r, at, want) => {
    expect(structuredRefFor(def, R(r.includes(':') ? r : `${r}:${r}`), at ? A(at) : null)).toBe(want)
  })
  it('files use the long form; the editor hides the name inside the table', () => {
    expect(toFileFormula('T[@Qty]*T[@[Unit price]]+SUM(T[@])')).toBe('T[[#This Row],[Qty]]*T[[#This Row],[Unit price]]+SUM(T[#This Row])')
    expect(fromFileFormula('T[[#This Row],[Qty]]*T[[#This Row],[Unit price]]+SUM(T[#This Row])')).toBe('T[@Qty]*T[@[Unit price]]+SUM(T[@])')
    expect(localStructured('T[@Qty]*SUM(T[Qty],Other[Qty],T)', 'T')).toBe('[@Qty]*SUM([Qty],Other[Qty],T)')
  })
  it('turns references into cells', () => {
    expect(structuredToA1(def, { specials: ['#This Row'], col1: 'Qty' }, 3, undefined)).toBe('$C4')
    expect(structuredToA1(def, { specials: ['#Totals'], col1: 'Qty' }, 3, undefined)).toBe('#REF!')
  })
})

describe('table styles', () => {
  it('has all 60 built-in styles', () => {
    const names = TABLE_STYLE_GROUPS.flatMap((g) => g.names)
    expect(names.length).toBe(60)
    for (const n of names) expect(tableStyle(n), n).toBeTruthy()
    expect(tableStyle('Custom')).toBeUndefined()
  })
  it('matches Office theme tints and layers header, stripes and special columns', () => {
    // the colours Excel's palette shows
    expect([0.8, 0.6, 0.4, -0.25, -0.5].map((x) => themeColor('accent1', x))).toEqual(['#D9E1F2', '#B4C6E7', '#8EA9DB', '#305496', '#203764'])
    expect([0.8, 0.6, 0.4, -0.25].map((x) => themeColor('accent2', x))).toEqual(['#FCE4D6', '#F8CBAD', '#F4B084', '#C65911'])
    expect([themeColor('lt1', -0.15), themeColor('lt1', -0.35), themeColor('dk1', 0.45)]).toEqual(['#D9D9D9', '#A6A6A6', '#737373'])
    const def = tableStyle('TableStyleMedium2')!
    const t = { range: R('B2:D5'), headerRow: true, totalsRow: true, showBandedRows: true, showFirstColumn: true }
    expect(tableCellStyle(def, t, 1, 1)).toMatchObject({ fill: '#4472C4', color: '#FFFFFF', bold: true })
    expect(tableCellStyle(def, t, 2, 1)).toMatchObject({ fill: '#D9E1F2', bold: true })
    expect(tableCellStyle(def, t, 3, 2)!.fill).toBeUndefined()
    expect(tableCellStyle(def, t, 4, 2)).toMatchObject({ bold: true, top: { style: 'double' } })
    expect(tableCellStyle(def, t, 5, 2)).toBeNull()
  })
})

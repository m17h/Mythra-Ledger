import { beforeAll, describe, expect, it } from 'vitest'
import { parseAction, runAction } from '../actions'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { cellKey } from '../model/address'
import { Workbook } from '../model/workbook'
import { compareBooks, restoreCells, restoreSheet } from '.'

const at = (row: number, col: number) => ({ row, col })
const book = () => { const wb = new Workbook(); createEngine(wb); return wb }
const reopen = async (wb: Workbook) => { const again = await importXlsx(await exportXlsx(wb)); createEngine(again); return again }
const steps = (wb: Workbook, list: [string, Record<string, unknown>][]) => { runAction(wb, { action: parseAction({ name: 'x', steps: list.map(([tool, args]) => ({ tool, args })) }), values: {}, origin: 'user', author: 'Me' }, { activeSheetId: wb.sheets[0].id, selection: { active: at(0, 0), ranges: [] } }) }
const type = (wb: Workbook, sheet: string, cells: Record<string, string>) => { for (const [a, v] of Object.entries(cells)) { const c = a.charCodeAt(0) - 65; cmd.setCellInput(wb, wb.getSheetByName(sheet)!.id, Number(a.slice(1)) - 1, c, v) } }

/** With about everything a sheet can hold. */
function rich(): Workbook {
  const wb = book()
  steps(wb, [
    ['write_range', { range: 'A1:C4', values: [['City', 'Units', 'Date'], ['Basel', 3, '1/2/2026'], ['Rome', 4.25, '1/3/2026'], ['Oslo', 1e-7, 'x']] }],
    ['format_range', { range: 'A1:C1', style: { font: { bold: true, color: '#FF0000' }, fill: { color: '#EEEEEE' } } }],
    ['format_range', { range: 'B2:B4', style: { numberFormat: '#,##0.00', border: { bottom: { style: 'thin', color: '#000000' } } } }],
    ['table', { action: 'add', range: 'A1:C4', data: { name: 'Sales' } }],
    ['write_range', { range: 'E1:F1', values: [['=SUM(Sales[Units])*Rate', '=SEQUENCE(3)']] }],
    ['defined_name', { action: 'add', name: 'Rate', formula: '2' }],
    ['conditional_format', { action: 'add', range: 'B2:B4', rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['3'], style: { font: { bold: true } } }] }],
    ['data_validation', { action: 'add', range: 'A6', data: { type: 'list', formulas: ['Basel,Rome'] } }],
    ['comment', { action: 'add', range: 'A2', text: 'Check' }],
    ['hyperlink', { range: 'A3', target: 'https://example.com/' }],
    ['resize', { axis: 'col', from: 'B', to: 'B', size: 123 }],
    ['chart', { action: 'add', variant: 'bar', dataRange: 'A1:B4' }],
    ['freeze_panes', { rows: 1 }],
    ['sheet_operation', { action: 'add', name: 'Notes' }],
    ['write_range', { sheet: 'Notes', range: 'A1:A2', values: [['=Sheet1!B2'], [true]] }]
  ])
  return wb
}
let file: Uint8Array
beforeAll(async () => { file = await exportXlsx(rich()) })

describe('comparing versions', () => {
  it('finds nothing between a workbook and the file it was saved to', async () => {
    const wb = rich(), saved = await importXlsx(file)
    const none = { cells: 0, formats: 0, sheets: [], names: [], more: 0 }
    expect(compareBooks(saved, wb)).toEqual(none)
    expect(compareBooks(saved, await reopen(saved))).toEqual(none)
  })
  it('says which cells have other contents, not which results followed', async () => {
    const wb = rich(), saved = await importXlsx(file)
    type(wb, 'Sheet1', { B2: '30', A4: '', C3: '2/1/2026', H1: "'=1", F1: '=SEQUENCE(4)' })
    cmd.formatRange(wb, wb.sheets[0].id, { start: at(0, 0), end: at(0, 1) }, { font: { italic: true } })
    const d = compareBooks(saved, wb)
    expect(d).toMatchObject({ cells: 5, more: 0, names: [] })
    expect(d.sheets).toMatchObject([{ name: 'Sheet1', change: 'changed', cells: 5, formats: 2, changes: [
      { row: 0, col: 5, was: '=SEQUENCE(3)', now: '=SEQUENCE(4)' }, { row: 0, col: 7, now: "'=1" },
      { row: 1, col: 1, was: '3', now: '30' }, { row: 2, col: 2, was: '1/3/2026', now: '2/1/2026' }, { row: 3, col: 0, was: 'Oslo' }
    ] }])
    expect(compareBooks(saved, wb, 2)).toMatchObject({ cells: 5, more: 3, sheets: [{ changes: { length: 2 } }] })
  })
  it('knows sheets that were added, removed and renamed, and names', async () => {
    const wb = rich(), saved = await importXlsx(file)
    steps(wb, [['sheet_operation', { action: 'rename', sheet: 'Sheet1', name: 'Sales 2026' }], ['sheet_operation', { action: 'delete', sheet: 'Notes' }], ['sheet_operation', { action: 'add', name: 'Plan' }], ['write_range', { sheet: 'Plan', range: 'A1', values: [[5]] }], ['defined_name', { action: 'update', name: 'Rate', formula: '3' }]])
    const d = compareBooks(saved, wb)
    expect(d.names).toEqual(['Rate'])
    expect(compareBooks(await importXlsx(file), saved).cells).toBe(0)
    expect(d.sheets.map((s) => [s.name, s.was, s.change, s.cells])).toEqual([['Sales 2026', 'Sheet1', 'changed', 0], ['Plan', undefined, 'added', 1], ['Notes', undefined, 'removed', 2]])
  })
  it('of large sheets takes no time to speak of', () => {
    const a = new Workbook(), b = new Workbook(), rows = Array.from({ length: 20_000 }, (_, r) => [r, `t${r}`, r / 3, r % 2 === 0])
    for (const wb of [a, b]) cmd.setRangeInputs(wb, wb.sheets[0].id, at(0, 0), rows)
    cmd.setCellInput(b, b.sheets[0].id, 19_999, 1, 'other')
    const t = performance.now()
    expect(compareBooks(a, b).cells).toBe(1)
    expect(performance.now() - t).toBeLessThan(3000)
  })
})

describe('restoring from a version', () => {
  it('brings a sheet back as it was, as one undo step, and formulas elsewhere go on using it', async () => {
    const wb = rich(), from = await importXlsx(file), id = wb.sheets[0].id
    const tableId = wb.sheets[0].props.tables[0].id
    steps(wb, [['clear_range', { range: 'A1:F9', what: 'all' }], ['table', { action: 'remove', id: 'Sales' }], ['resize', { axis: 'col', from: 'B', to: 'B', size: 50 }], ['chart', { action: 'remove', id: wb.sheets[0].props.charts[0].id }], ['write_range', { range: 'J9', values: [['late']] }], ['defined_name', { action: 'remove', name: 'Rate' }]])
    const emptied = await exportXlsx(wb)
    expect(wb.getSheetByName('Notes')!.cells.get(cellKey(0, 0))!.value).toBe(0)
    expect(restoreSheet(wb, from, 'Sheet1')).toEqual({ sheetId: id, added: false, missing: [] })
    const s = wb.getSheet(id)!
    expect(compareBooks(from, wb)).toMatchObject({ cells: 0, formats: 0, sheets: [], names: [] })
    expect(s.props.tables).toMatchObject([{ name: 'Sales' }]); expect(tableId).toBeTruthy()
    expect(s.props.charts).toHaveLength(1); expect(s.props.conditionalFormats).toHaveLength(1); expect(s.props.dataValidations).toHaveLength(1)
    expect(s.colWidths.get(1)).toBe(from.sheets[0].colWidths.get(1))
    expect(s.comments.size).toBe(1); expect(s.hyperlinks.size).toBe(1)
    expect(s.cells.get(cellKey(0, 4))!.value).toBeCloseTo(14.5)
    expect(s.cells.get(cellKey(2, 5))!.value).toBe(3)
    expect(wb.getSheetByName('Notes')!.cells.get(cellKey(0, 0))!.value).toBe(3)
    const restored = await reopen(wb)
    expect(compareBooks(from, restored).cells).toBe(0)
    expect(wb.undo()).toBe(true)
    expect(compareBooks(await importXlsx(emptied), wb)).toMatchObject({ cells: 0, sheets: [] })
    expect(s.props.tables).toEqual([]); expect(s.comments.size).toBe(0)
    wb.redo()
    expect(compareBooks(from, wb).cells).toBe(0)
  })
  it('keeps the id of a table that is still there, for the query that fills it', async () => {
    const wb = rich(), from = await importXlsx(file), id = wb.sheets[0].props.tables[0].id
    restoreSheet(wb, from, 'Sheet1')
    expect(wb.sheets[0].props.tables[0].id).toBe(id)
  })
  it('adds a sheet that was deleted, at its place, and names sheets it can no longer read', async () => {
    const wb = rich(), from = await importXlsx(file)
    wb.removeSheet(wb.getSheetByName('Notes')!.id)
    steps(wb, [['sheet_operation', { action: 'rename', sheet: 'Sheet1', name: 'Other' }]])
    expect(restoreSheet(wb, from, 'Notes')).toMatchObject({ added: true, missing: [] })
    expect(wb.getSheetByName('Notes')!.cells.get(cellKey(0, 0))).toMatchObject({ formula: 'Other!B2', value: 3 })
    expect(wb.sheets.map((s) => s.name)).toEqual(['Other', 'Notes'])
    // A table of that name is on another sheet now.
    expect(restoreSheet(wb, from, 'Sheet1')).toMatchObject({ added: true, missing: [] })
    const [t] = wb.getSheetByName('Sheet1')!.props.tables
    expect(t.name).toBe('Sales_2')
    expect(() => restoreSheet(wb, from, 'Nowhere')).toThrow('no sheet “Nowhere”')
  })
  it('says which sheets its formulas read that are gone', async () => {
    const wb = rich(), from = await importXlsx(file)
    steps(wb, [['sheet_operation', { action: 'delete', sheet: 'Sheet1' }]])
    expect(restoreSheet(wb, from, 'Notes')).toMatchObject({ added: false, missing: ['Sheet1'] })
  })
  it('changes nothing on a protected sheet', async () => {
    const wb = rich(), from = await importXlsx(file)
    type(wb, 'Sheet1', { B2: '30' })
    cmd.setSheetProps(wb, wb.sheets[0].id, { protection: { enabled: true } })
    expect(() => restoreSheet(wb, from, 'Sheet1')).toThrow('protected sheet')
    expect(() => restoreCells(wb, from, [{ sheet: 'Sheet1', cells: [at(8, 8), at(1, 1)] }])).toThrow('protected sheet')
    expect(wb.sheets[0].cells.get(cellKey(1, 1))!.value).toBe(30)
  })
  it('takes over single cells, with their formats, also into a renamed sheet', async () => {
    const wb = rich(), from = await importXlsx(file)
    type(wb, 'Sheet1', { B2: '30', A4: '', H1: 'new', E1: '9' })
    cmd.clearRange(wb, wb.sheets[0].id, { start: at(1, 1), end: at(1, 1) }, 'formats')
    steps(wb, [['sheet_operation', { action: 'rename', sheet: 'Sheet1', name: 'S' }]])
    const d = compareBooks(from, wb).sheets[0]
    expect(d).toMatchObject({ name: 'S', was: 'Sheet1', cells: 4 })
    expect(restoreCells(wb, from, [{ sheet: d.name, was: d.was, cells: d.changes }])).toBe(4)
    expect(compareBooks(from, wb)).toMatchObject({ cells: 0, formats: 0 })
    expect(wb.sheets[0].cells.get(cellKey(0, 4))!.value).toBeCloseTo(14.5)
    wb.undo()
    expect(compareBooks(from, wb).cells).toBe(4)
    expect(() => restoreCells(wb, from, [{ sheet: 'Gone', cells: [at(0, 0)] }])).toThrow('no sheet “Gone”')
  })
  it('keeps links to other workbooks pointing at the same files', async () => {
    const old = book()
    type(old, 'Sheet1', { A1: "='C:\\data\\[One.xlsx]S'!A1", A2: "='C:\\data\\[Two.xlsx]S'!A1" })
    const wb = book()
    type(wb, 'Sheet1', { A1: "='C:\\data\\[Two.xlsx]S'!A1" })
    restoreSheet(wb, old, 'Sheet1')
    expect(compareBooks(old, wb).cells).toBe(0)
  })
})

describe('how a workbook is shown and what sizes follow', () => {
  it('is no difference between versions, and stays when a sheet is taken back', async () => {
    const wb = await importXlsx(file), id = wb.sheets[0].id
    cmd.setBookWindows(wb, [{ sheet: wb.sheets[1].id, sheets: { [id]: { top: at(20, 3), active: at(21, 4) } } }, { sheet: id, sheets: {}, hidden: true }])
    const saved = await reopen(wb), was = saved.props.windows
    expect(was).toHaveLength(2)
    expect(compareBooks(await importXlsx(file), saved)).toEqual({ cells: 0, formats: 0, sheets: [], names: [], more: 0 })
    restoreSheet(saved, await importXlsx(file), 'Sheet1')
    expect(saved.props.windows).toEqual(was)
    saved.undo()
    expect(saved.props.windows).toEqual(was)
  })
  it('a sheet taken back has its hidden rest and the widths that may grow again', () => {
    const then = book(), now = book(), a = then.sheets[0].id, b = now.sheets[0].id
    type(then, 'Sheet1', { A1: 'x' }); type(now, 'Sheet1', { A1: 'y' })
    then.setColWidth(a, 0, 90, true); then.setColWidth(a, 1, 90)
    now.setColWidth(b, 0, 90); now.setColWidth(b, 1, 90, true)
    cmd.setHidden(then, a, 'row', 5, 5, true); cmd.setHidden(then, a, 'row', 40, 1048575, true)
    cmd.setHidden(now, b, 'row', 3, 1048575, true)
    const s = now.sheets[0], look = () => [s.props.hiddenFrom, [...s.hiddenRows], [0, 1].map((c) => s.bestFit.has(c))]
    restoreSheet(now, then, 'Sheet1')
    expect(look()).toEqual([40, [5], [true, false]])
    now.undo()
    expect(look()).toEqual([3, [], [false, true]])
    // The other way round.
    restoreSheet(then, now, 'Sheet1')
    const t = then.sheets[0]
    expect([t.props.hiddenFrom, [...t.hiddenRows]]).toEqual([3, []])
  })
})

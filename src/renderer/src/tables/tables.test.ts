/** Table and outline UI logic without a DOM. Also runs with the document host on (vitest.dochost.config.ts). */
import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange, type RangeAddress } from '@core/model/address'
import * as core from '@core/commands'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { useSettings } from '../state/settings'
import { registerActions, runDocOp } from '../commands/actions'
import { isEnabled, run } from '../commands/registry'
import { moveAfterCommit, selectCell, selectRange } from '../commands/nav'
import { docQuery } from '../host/route'
import { beginEdit, commitEdit, pointAt } from '../editing/session'
import { applyGroup, filterState, registerTableActions } from './tableActions'
import { insertItems, tableItems } from './tableMenu'
import { shownText } from './tableModel'
import { pointText, structuredCompletion, structuredRefs, tableNames, withStructured } from './structuredEdit'
import { coloredRefs } from '../formula/tokens'
import type { DuplicatesSetup, SubtotalSetup } from '../host/tableOps'

registerActions()
registerTableActions()

const at = (a: string) => parseRange(a)!.start
const rg = (a: string) => parseRange(a)!

/** Orders in A1:D4 (Region, Qty, Unit Price, Total) with a calculated column. */
function fresh(): Workbook {
  const wb = new Workbook()
  const id = wb.sheets[0].id
  const rows: (string | number)[][] = [['Region', 'Qty', 'Unit Price', 'Total'], ['North', 2, 5, ''], ['South', 3, 7, ''], ['North', 4, 1, '']]
  rows.forEach((r, i) => r.forEach((v, c) => { if (v !== '') core.setCellInput(wb, id, i, c, String(v)) }))
  core.createTable(wb, id, rg('A1:D4'), { name: 'Orders' })
  core.setCalculatedColumn(wb, wb.sheets[0].props.tables[0].id, 3, 'Orders[@Qty]*Orders[@[Unit Price]]')
  useDoc.getState().setWorkbook(wb)
  useUi.setState({ editing: null, dialog: null, clip: null, hideOutline: false })
  useSettings.setState({ tableAutoExpand: true, tableAutoFill: true, tableNamesInFormulas: true })
  return wb
}
const sheet = () => useDoc.getState().workbook.sheets[0]
const table = () => sheet().props.tables[0]
const range = (r: RangeAddress) => [r.start.row, r.start.col, r.end.row, r.end.col]
async function type(cell: string, text: string, dir: 'down' | 'right' | null = 'down') {
  selectCell(at(cell))
  beginEdit({ text, mode: 'enter' })
  await commitEdit(dir)
}

describe('tables in the UI', () => {
  beforeEach(() => { fresh() })

  it('grows below as its own undo step, with the calculated column filled', async () => {
    await type('A5', 'West')
    expect(range(table().range)).toEqual([0, 0, 4, 3])
    expect(sheet().getCell(4, 3)?.formula).toBe('Orders[@Qty]*Orders[@[Unit Price]]')
    run('edit.undo')
    expect(range(table().range)).toEqual([0, 0, 3, 3])
    expect(sheet().getValue(4, 0)).toBe('West')
    run('edit.undo')
    expect(sheet().getValue(4, 0) ?? null).toBeNull()
  })

  it('grows to the right with a unique header, and not at all when switched off', async () => {
    await type('E1', 'Qty')
    expect(table().columns.map((c) => c.name)).toEqual(['Region', 'Qty', 'Unit Price', 'Total', 'Qty2'])
    fresh()
    useSettings.setState({ tableAutoExpand: false })
    await type('A5', 'West')
    expect(range(table().range)).toEqual([0, 0, 3, 3])
  })

  it('Tab wraps inside the table and adds a row from the last cell', () => {
    selectCell(at('D2'))
    moveAfterCommit('right')
    expect(useDoc.getState().selection.active).toEqual(at('A3'))
    selectCell(at('D4'))
    moveAfterCommit('right')
    expect(range(table().range)).toEqual([0, 0, 4, 3])
    expect(useDoc.getState().selection.active).toEqual(at('A5'))
    expect(sheet().getCell(4, 3)?.formula).toBe('Orders[@Qty]*Orders[@[Unit Price]]')
  })

  it('runs the Table Design commands', () => {
    selectCell(at('B2'))
    expect(isEnabled('table.totalsRow')).toBe(true)
    run('table.totalsRow')
    expect(table().totalsRow).toBe(true)
    selectCell(at('B5'))
    run('table.totals', 'average')
    expect(sheet().getCell(4, 1)?.formula).toBe('SUBTOTAL(101,Orders[Qty])')
    run('table.option', 'showFirstColumn')
    run('table.option', 'filterButton')
    expect(table()).toMatchObject({ showFirstColumn: true, filterButton: false })
    expect(filterState().on).toBe(false)
    run('table.style', 'TableStyleDark3')
    expect(table().styleName).toBe('TableStyleDark3')
    run('table.rename', 'Sales')
    expect(table().name).toBe('Sales')
    expect(sheet().getCell(1, 3)?.formula).toBe('Sales[@Qty]*Sales[@[Unit Price]]')
    selectCell(at('H9'))
    expect(isEnabled('table.totalsRow')).toBe(false)
  })

  it('inserts and deletes table rows and columns from the menu commands', () => {
    selectRange(rg('A2:A3'))
    run('table.insertRowAbove')
    expect(range(table().range)).toEqual([0, 0, 5, 3])
    run('edit.undo')
    selectCell(at('B2'))
    run('table.insertColLeft')
    expect(table().columns.map((c) => c.name)).toEqual(['Region', 'Column1', 'Qty', 'Unit Price', 'Total'])
    selectCell(at('B2'))
    run('table.deleteCols')
    selectCell(at('B2'))
    run('table.deleteRows')
    expect(range(table().range)).toEqual([0, 0, 2, 3])
    expect(sheet().getValue(1, 0)).toBe('South')
  })

  it('offers menu items for what is under the cursor', () => {
    const labels = (i: ReturnType<typeof insertItems>[number]) => i.submenu!.map((s) => s.label).filter(Boolean)
    selectCell(at('B2'))
    expect(labels(insertItems(table())[0])).not.toContain('Table Row Below')
    selectCell(at('D4'))
    expect(labels(insertItems(table())[0])).toEqual(expect.arrayContaining(['Table Row Below', 'Table Column to the Right']))
    run('table.totalsRow')
    selectCell(at('B5'))
    expect(tableItems(table()).map((i) => i.label)).toContain('Total for This Column')
  })

  it('creates a table, removes duplicates and reports what the dialogs need', async () => {
    selectCell(at('B2'))
    const setup = await docQuery<DuplicatesSetup>('duplicatesSetup')
    expect(setup).not.toBeNull()
    await runDocOp('removeDuplicates', { columns: [0], header: true })
    expect(range(table().range)).toEqual([0, 0, 2, 3])
    run('edit.undo')
    expect(range(table().range)).toEqual([0, 0, 3, 3])
  })

  it('subtotals a plain list and takes them away again', async () => {
    selectCell(at('B2'))
    expect(isEnabled('data.subtotal')).toBe(false)
    cmd.convertTableToRange(useDoc.getState().workbook, table().id)
    expect(isEnabled('data.subtotal')).toBe(true)
    const setup = await docQuery<SubtotalSetup>('subtotalSetup')
    expect(range(setup.region!)).toEqual([0, 0, 3, 3])
    await runDocOp('addSubtotals', { range: setup.region, options: { groupBy: 0, fn: 'sum', columns: [1] } })
    expect(sheet().props.rowGroups.length).toBeGreaterThan(0)
    expect(sheet().getCell(2, 1)?.formula).toBe('SUBTOTAL(9,B2)')
    const now = await docQuery<SubtotalSetup>('subtotalSetup')
    expect(now.hasSubtotals).toBe(true)
    await runDocOp('removeSubtotals', now.region)
    expect(sheet().props.rowGroups).toEqual([])
    expect(sheet().getValue(2, 0)).toBe('South')
  })
})

describe('outline commands', () => {
  beforeEach(() => { fresh() })

  it('groups whole rows at once, asks for anything else, and ungroups', () => {
    run('data.group')
    expect(useUi.getState().dialog).toMatchObject({ type: 'group', ungroup: false })
    useUi.setState({ dialog: null })
    selectRange({ start: { row: 7, col: 0 }, end: { row: 9, col: 16383 } })
    run('data.group')
    expect(sheet().props.rowGroups).toEqual([{ start: 7, end: 9, level: 1 }])
    selectCell(at('A8'))
    run('data.hideDetail')
    expect(sheet().hiddenRows.has(8)).toBe(true)
    selectCell(at('A11'))
    expect(isEnabled('data.showDetail')).toBe(true)
    run('data.showDetail')
    expect(sheet().hiddenRows.has(8)).toBe(false)
    selectRange({ start: { row: 7, col: 0 }, end: { row: 9, col: 16383 } })
    run('data.ungroup')
    expect(sheet().props.rowGroups).toEqual([])
    run('edit.undo')
    expect(sheet().props.rowGroups).toHaveLength(1)
  })

  it('groups several selected ranges in one undo step', () => {
    useDoc.getState().setSelection({ active: at('A8'), ranges: [rg('A8:A9'), rg('A12:A13')] })
    applyGroup('row', false)
    expect(sheet().props.rowGroups).toHaveLength(2)
    run('edit.undo')
    expect(sheet().props.rowGroups).toHaveLength(0)
  })
})

describe('structured references while editing', () => {
  beforeEach(() => { fresh() })
  const edit = (cell: string) => ({ sheetId: sheet().id, ...at(cell) })

  it('inserts them when pointing at a table', async () => {
    selectCell(at('F2'))
    beginEdit({ text: '=SUM(', mode: 'enter' })
    pointAt(at('B2'), false)
    pointAt(at('B4'), true)
    expect(useUi.getState().editing?.text).toBe('=SUM(Orders[Qty]')
    await commitEdit(null)
    expect(sheet().getValue(1, 5)).toBe(9)
  })

  it('uses @ in the same row, plain references off the rows and when switched off', () => {
    expect(pointText(sheet(), rg('B2'), edit('D2'))).toBe('[@Qty]')
    expect(pointText(sheet(), rg('C2'), edit('D2'))).toBe('[@[Unit Price]]')
    expect(pointText(sheet(), rg('B2'), edit('F2'))).toBe('Orders[@Qty]')
    expect(pointText(sheet(), rg('B3'), edit('F2'))).toBeNull()
    expect(pointText(sheet(), rg('A1:D4'), edit('F2'))).toBe('Orders[#All]')
    useSettings.setState({ tableNamesInFormulas: false })
    selectCell(at('F2'))
    beginEdit({ text: '=', mode: 'enter' })
    pointAt(at('B2'), false)
    expect(useUi.getState().editing?.text).toBe('=B2')
  })

  it('accepts the short form in the table and shows it again', async () => {
    await type('D2', '=[@Qty]*2', null)
    expect(sheet().getCell(1, 3)?.formula).toBe('Orders[@Qty]*2')
    expect(sheet().getValue(1, 3)).toBe(4)
    expect(shownText(sheet(), 1, 3, '=Orders[@Qty]*2')).toBe('=[@Qty]*2')
  })

  it('colours the cells a structured reference covers', () => {
    const wb = useDoc.getState().workbook
    const text = '=SUM(Orders[Qty])+A9+Orders[@Total]'
    const refs = structuredRefs(wb, text, edit('F2'))
    expect(refs.map((r) => [text.slice(r.start, r.end), range(r.range)])).toEqual([['Orders[Qty]', [1, 1, 3, 1]], ['Orders[@Total]', [1, 3, 1, 3]]])
    const all = withStructured(coloredRefs(text), refs)
    expect(all.map((r) => r.token.text)).toEqual(['Orders[Qty]', 'A9', 'Orders[@Total]'])
    expect(new Set(all.map((r) => r.color)).size).toBe(3)
  })

  it('completes table names, columns and items', () => {
    const wb = useDoc.getState().workbook
    const c = (text: string, cell = 'F2') => structuredCompletion(wb, text, text.length, edit(cell))
    expect(tableNames(wb, 'or').map((t) => t.name)).toEqual(['Orders'])
    expect(c('=SUM(Orders[')!.items.map((i) => i.insert)).toEqual(['Region]', 'Qty]', 'Unit Price]', 'Total]', '@', '#All]', '#Data]', '#Headers]'])
    expect(c('=SUM(Orders[Un')).toMatchObject({ prefix: 'Un', items: [{ insert: 'Unit Price]' }] })
    expect(c('=Orders[@')!.items.map((i) => i.insert)).toEqual(['Region]', 'Qty]', '[Unit Price]]', 'Total]'])
    expect(c('=[@Q', 'D2')!.items.map((i) => i.insert)).toEqual(['Qty]'])
    expect(c('=[@Q')).toBeNull()
    expect(c('=Orders[[#He')!.items.map((i) => i.insert)).toEqual(['#Headers]'])
    expect(c('="Orders[')).toBeNull()
    expect(c('=Orders[Qty]')).toBeNull()
  })
})

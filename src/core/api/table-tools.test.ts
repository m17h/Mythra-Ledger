import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { setRangeInputs } from '../commands'
import { createEngine } from '../engine'
import { executeTool, type ToolContext } from './index'

function setup(rows: (string | number)[][]) {
  const wb = new Workbook()
  createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = {
    wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (s) => { ctx.selection = s }, replaceWorkbook: (w) => { ctx.wb = w }
  }
  const s = wb.sheets[0]
  setRangeInputs(wb, s.id, a, rows)
  return { wb, s, table: () => s.props.tables[0], call: (name: string, args: unknown = {}) => executeTool(ctx, name, args) as Record<string, unknown> & { rows: unknown[]; items: unknown[] } }
}
const orders = () => setup([['Item', 'Qty', 'Price'], ['A', 2, 10], ['B', 3, 20], ['C', 4, 30]])

describe('table tool', () => {
  it('adds a table with design options, a calculated column and a total row in one undo step', () => {
    const { wb, s, table, call } = orders()
    const before = wb.undoLabel
    const made = call('table', { action: 'add', range: 'A1:C4', data: { name: 'Orders', styleName: 'TableStyleDark3', showFirstColumn: true } })
    expect(made).toMatchObject({ name: 'Orders', range: 'A1:C4' })
    expect(table()).toMatchObject({ styleName: 'TableStyleDark3', showFirstColumn: true, headerRow: true })
    wb.undo()
    expect(s.props.tables).toHaveLength(0)
    expect(wb.undoLabel).toBe(before)
    wb.redo()
    call('table', { action: 'insert_columns', table: 'Orders', name: 'Total' })
    call('table', { action: 'set_formula', table: 'Orders', column: 'Total', formula: '=[@Qty]*[@Price]' })
    expect([1, 2, 3].map((r) => s.getValue(r, 3))).toEqual([20, 60, 120])
    call('table', { action: 'set_totals', table: 'Orders', column: 'Total', totalsFunction: 'sum' })
    expect(s.getCell(4, 3)?.formula).toBe('SUBTOTAL(109,Orders[Total])')
    expect(s.getValue(4, 3)).toBe(200)
    call('table', { action: 'rename_column', table: 'Orders', column: 'Qty', name: 'Count' })
    expect(s.getCell(1, 3)?.formula).toBe('Orders[@Count]*Orders[@Price]')
    expect(s.getValue(4, 3)).toBe(200)
  })

  it('swaps column names, inserts and deletes rows and columns, resizes and converts', () => {
    const { s, table, call } = orders()
    const { id } = call('table', { action: 'add', range: 'A1:C4' })
    call('table', { action: 'update', id, data: { columns: [{ name: 'Item' }, { name: 'Price' }, { name: 'Qty' }] } })
    expect(table().columns.map((c) => c.name)).toEqual(['Item', 'Price', 'Qty'])
    expect(s.getValue(0, 1)).toBe('Price')
    call('table', { action: 'insert_rows', id, at: 3, count: 2 })
    expect(table().range.end.row).toBe(5)
    expect(s.getValue(4, 0)).toBe('B')
    call('table', { action: 'delete_rows', id, at: 3, count: 2 })
    expect(s.getValue(2, 0)).toBe('B')
    expect(() => call('table', { action: 'delete_rows', id, at: 1 })).toThrow('Data rows')
    call('table', { action: 'delete_columns', id, column: 'Price' })
    expect(table().columns.map((c) => c.name)).toEqual(['Item', 'Qty'])
    call('table', { action: 'resize', id, range: 'A1:B3' })
    expect(table().range.end.row).toBe(2)
    call('table', { action: 'remove', id })
    expect(s.props.tables).toHaveLength(0)
    expect(s.getValue(3, 0)).toBe('C')
  })

  it('filters by column name, clears again, and rejects bad input with a useful message', () => {
    const { s, table, call } = orders()
    const { id } = call('table', { action: 'add', range: 'A1:C4' })
    call('table', { action: 'filter', id, columns: { Qty: { custom: [{ operator: 'greaterThan', value: '2' }] } } })
    expect([...s.hiddenRows]).toEqual([1])
    expect(table().filter?.columns[1]).toBeDefined()
    call('table', { action: 'filter', id })
    expect(s.hiddenRows.size).toBe(0)
    expect(() => call('table', { action: 'filter', id, columns: { Nope: {} } })).toThrow('no column "Nope"')
    expect(() => call('table', { action: 'update', id, data: { styleName: 'Fancy' } })).toThrow('Unknown table style')
    expect(() => call('table', { action: 'update', table: 'Nope', data: {} })).toThrow('Table not found')
    expect(() => call('set_autofilter', { range: 'A1:C4' })).toThrow('table tool')
  })

  it('takes rows written below the table in, unless told not to', () => {
    const { s, table, call } = orders()
    call('table', { action: 'add', range: 'A1:C4', data: { name: 'Orders' } })
    const wrote = call('write_range', { range: 'A5', values: [['D', 1, 1]] })
    expect(wrote.expandedTables).toEqual([{ name: 'Orders', range: 'A1:C5' }])
    call('write_range', { range: 'A6', values: [['Note', null, null]], expandTables: false })
    expect(table().range.end.row).toBe(4)
    expect(s.getValue(5, 0)).toBe('Note')
  })
})

describe('set_autofilter tool', () => {
  it('hides the rows that do not match', () => {
    const { s, call } = orders()
    call('set_autofilter', { range: 'A1:C4', columns: { A: { values: ['A', 'C'] } } })
    expect([...s.hiddenRows]).toEqual([2])
    call('set_autofilter', { range: 'A1:C4', enabled: false })
    expect(s.hiddenRows.size).toBe(0)
  })
})

describe('outline and subtotal tools', () => {
  it('groups, collapses, expands, shows levels and clears', () => {
    const { wb, s, call } = orders()
    call('outline', { action: 'group', axis: 'row', from: 2, to: 3 })
    expect(call('outline', { action: 'list' }).rows).toEqual([{ from: 2, to: 3, level: 1, collapsed: false }])
    call('outline', { action: 'collapse', range: 'A2' })
    expect([...s.hiddenRows]).toEqual([1, 2])
    call('outline', { action: 'expand', range: 'A4' })
    expect(s.hiddenRows.size).toBe(0)
    call('outline', { action: 'level', level: 1 })
    expect(s.hiddenRows.size).toBe(2)
    wb.undo()
    expect(s.hiddenRows.size).toBe(0)
    call('outline', { action: 'group', axis: 'col', from: 'B', to: 'C' })
    expect(call('outline', { action: 'settings', summaryLeft: true }).summaryLeft).toBe(true)
    call('outline', { action: 'clear' })
    expect(s.props.rowGroups).toHaveLength(0)
    expect(s.props.colGroups).toHaveLength(0)
    expect(() => call('outline', { action: 'group', axis: 'row' })).toThrow('from is required')
  })

  it('adds and removes subtotals', () => {
    const { wb, s, call } = setup([['Region', 'Sales'], ['East', 1], ['East', 2], ['West', 5]])
    const made = call('subtotal', { range: 'A1:B4', groupBy: 'A', columns: ['B'] })
    expect(made.range).toBe('A1:B7')
    expect(s.getValue(3, 0)).toBe('East Total')
    expect(s.getValue(6, 1)).toBe(8)
    expect(call('subtotal', { action: 'remove', range: 'A1:B7' }).range).toBe('A1:B4')
    expect(s.getValue(3, 0)).toBe('West')
    wb.undo()
    expect(s.getValue(6, 1)).toBe(8)
    expect(() => call('subtotal', { action: 'remove', range: 'D1:E4' })).toThrow('no subtotals')
  })

  it('works in a batch', () => {
    const { wb, s, call } = orders()
    call('apply_operations', { operations: [
      { tool: 'table', args: { action: 'add', range: 'A1:C4', data: { name: 'T', totalsRow: true } } },
      { tool: 'outline', args: { action: 'group', axis: 'row', from: 2, to: 4 } }
    ] })
    expect(s.props.tables[0].totalsRow).toBe(true)
    wb.undo()
    expect(s.props.tables).toHaveLength(0)
    expect(s.props.rowGroups).toHaveLength(0)
  })
})

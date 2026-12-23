import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { setRangeInputs } from '../commands'
import { createEngine } from '../engine'
import { executeTool, type ToolContext } from './index'

function setup() {
  const wb = new Workbook()
  createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = {
    wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (s) => { ctx.selection = s }, replaceWorkbook: (w) => { ctx.wb = w }
  }
  setRangeInputs(wb, wb.sheets[0].id, a, [['Region', 'Product', 'Sales'], ['East', 'Apple', 10], ['West', 'Apple', 20], ['East', 'Pear', 5]])
  return { wb, call: (name: string, args: unknown = {}) => executeTool(ctx, name, args) }
}

describe('pivot_table tool', () => {
  it('creates on a new sheet with default aggregations, lists, updates, refreshes and deletes', () => {
    const { wb, call } = setup()
    const made = call('pivot_table', { action: 'create', source: 'A1:C4', rows: ['Region'], values: ['Sales', 'Product'] }) as Record<string, unknown>
    expect(made.name).toBe('PivotTable1')
    expect(made.report).toBe('A3:C6')
    const values = made.values as { field: string; agg: string }[]
    expect(values.map((v) => v.agg)).toEqual(['sum', 'count'])
    const s = wb.getSheetByName(made.sheet as string)!
    expect(s.getValue(3, 1)).toBe(15)
    expect(wb.undoLabel).toMatch(/^Claude: pivot_table/)
    const list = call('pivot_table', { action: 'list' }) as { pivots: unknown[] }
    expect(list.pivots).toHaveLength(1)
    call('pivot_table', { action: 'update', name: 'PivotTable1', cols: ['Product'], values: [{ field: 'Sales', agg: 'max', showAs: 'normal' }] })
    expect(s.getValue(3, 1)).toBe('Apple')
    setRangeInputs(wb, wb.sheets[1].id, { row: 1, col: 2 }, [[100]])
    call('pivot_table', { action: 'refresh_all' })
    expect(s.getValue(4, 1)).toBe(100)
    expect(() => call('pivot_table', { action: 'refresh', id: 'nope' })).toThrow('not found')
    call('pivot_table', { action: 'delete', name: 'PivotTable1' })
    expect((call('pivot_table', { action: 'list' }) as { pivots: unknown[] }).pivots).toHaveLength(0)
  })

  it('writes to an existing location and surfaces pivot errors', () => {
    const { wb, call } = setup()
    expect(() => call('pivot_table', { action: 'create', source: 'A1:C4', destination: 'A2', rows: ['Region'] })).toThrow('already data')
    const r = call('pivot_table', { action: 'create', source: 'A1:C4', destination: 'F1', rows: ['Region'], values: ['Sales'], layout: 'tabular', rowGrandTotals: false }) as Record<string, unknown>
    expect(r.report).toBe('F1:G3')
    expect(wb.sheets[0].getValue(0, 5)).toBe('Region')
    expect(() => call('pivot_table', { action: 'create', source: 'A1:C4', destination: 'J1', rows: ['Nope'] })).toThrow('not in the PivotTable source')
    const overview = call('get_workbook_overview') as { sheets: { pivots: unknown[] }[] }
    expect(overview.sheets[0].pivots).toHaveLength(1)
  })
})

describe('pivot_table tool: refresh never overwrites without approval', () => {
  it('fails a growing refresh unless overwrite is set (overwrite needs user approval)', () => {
    const { wb, call } = setup()
    call('pivot_table', { action: 'create', source: 'A1:C9', destination: 'F1', rows: ['Region'], values: ['Sales'] })
    setRangeInputs(wb, wb.sheets[0].id, { row: 4, col: 0 }, [['North', 'Pear', 1]])
    setRangeInputs(wb, wb.sheets[0].id, { row: 4, col: 5 }, [['mine']])
    expect(() => call('pivot_table', { action: 'refresh', name: 'PivotTable1' })).toThrow('already data')
    expect(wb.sheets[0].getValue(4, 5)).toBe('mine')
    const all = call('pivot_table', { action: 'refresh_all' }) as { errors: Record<string, string> }
    expect(all.errors.PivotTable1).toMatch(/already data/)
    expect(wb.sheets[0].getValue(4, 5)).toBe('mine')
    call('pivot_table', { action: 'refresh', name: 'PivotTable1', overwrite: true })
    expect(wb.sheets[0].getValue(4, 5)).toBe('Grand Total')
  })
})

describe('pivot_table tool: groups, calculations, filters and looks', () => {
  function sales() {
    const { wb, call } = setup()
    const rows = [['Date', 'Region', 'Product', 'Sales', 'Cost']]
    const days = ['2023-01-15', '2023-02-20', '2023-02-25', '2024-01-05', '2024-07-09', '2024-11-30']
    days.forEach((d, i) => rows.push([d, i % 2 ? 'West' : 'East', ['Apple', 'Pear', 'Plum'][i % 3], String((i + 1) * 10), String(i + 1)]))
    call('write_range', { range: 'H1', values: rows })
    call('table', { action: 'add', range: 'H1:L7', data: { name: 'Orders' } })
    const grid = (sheet: string, r0: number, r1: number, c1: number) => { const s = wb.getSheetByName(sheet)!; return Array.from({ length: r1 - r0 + 1 }, (_, r) => Array.from({ length: c1 + 1 }, (_, c) => s.getValue(r0 + r, c))) }
    return { wb, call, grid }
  }

  it('creates from a table with grouped dates and a calculated field in one step', () => {
    const { wb, call, grid } = sales()
    const before = wb.sheets.length
    const made = call('pivot_table', {
      action: 'create', source: 'Orders', rows: ['Date'], values: ['Sales', { field: 'Margin', name: 'Margin %', numberFormat: '0%' }], style: 'PivotStyleMedium2', styleOptions: { rowStripes: true },
      edits: [{ op: 'group', field: 'Date', units: ['years'] }, { op: 'calcField', name: 'Margin', formula: '=(Sales-Cost)/Sales' }]
    }) as Record<string, unknown>
    expect(made).toMatchObject({ source: 'Orders', style: 'PivotStyleMedium2', rows: [{ field: 'Years (Date)' }] })
    expect(grid(made.sheet as string, 2, 5, 2)).toEqual([['Row Labels', 'Sum of Sales', 'Margin %'], ['2023', 60, 0.9], ['2024', 150, 0.9], ['Grand Total', 210, 0.9]])
    expect((call('pivot_table', { action: 'fields', name: made.name, itemsOf: ['Region'] }) as { fields: { name: string; items?: string[] }[] }).fields).toEqual(expect.arrayContaining([
      expect.objectContaining({ name: 'Years (Date)', kind: 'group' }), expect.objectContaining({ name: 'Margin', kind: 'calc' }), expect.objectContaining({ name: 'Region', items: ['East', 'West'] })
    ]))
    wb.undo()
    expect(wb.sheets).toHaveLength(before)
  })

  it('filters, shows running totals and expands items', () => {
    const { call, grid } = sales()
    const p = call('pivot_table', { action: 'create', source: 'Orders', rows: [{ field: 'Date', labelFilter: { op: 'greaterThanOrEqual', value: '2024-01-01', date: true } }], values: ['Sales', { field: 'Sales', name: 'So far', showAs: 'runningTotal', baseField: 'Date' }] }) as Record<string, unknown>
    expect(grid(p.sheet as string, 3, 6, 2).map((r) => r.slice(1))).toEqual([[40, 40], [50, 90], [60, 150], [150, null]])
    call('pivot_table', { action: 'update', id: p.id, rows: [{ field: 'Product', valueFilter: { op: 'top', by: 0, value: 1 } }, 'Region'], values: ['Sales'], layout: 'outline', edits: [{ op: 'expand', field: 'Product', open: false }] })
    expect(grid(p.sheet as string, 2, 4, 2)).toEqual([['Product', 'Region', 'Sum of Sales'], ['Plum', null, 90], ['Grand Total', null, 90]])
  })

  it('moves, lists source rows and formulas, makes filter pages', () => {
    const { wb, call } = sales()
    const p = call('pivot_table', { action: 'create', source: 'Orders', destination: 'N3', rows: ['Product'], values: ['Sales'], filters: ['Region'], edits: [{ op: 'calcItem', field: 'Product', name: 'Fruit', formula: '=Apple+Pear' }] }) as Record<string, unknown>
    expect(p.report).toBe('N3:O10')
    const moved = call('pivot_table', { action: 'move', name: p.name, destination: 'Q3' }) as Record<string, unknown>
    expect(moved.report).toBe('Q3:R10')
    const s = wb.sheets[0].name
    const d = call('pivot_table', { action: 'details', cell: `${s}!R6` }) as { sheet: string }
    expect(wb.getSheetByName(d.sheet)!.getValue(0, 0)).toBe('Date')
    const f = call('pivot_table', { action: 'list_formulas', name: p.name }) as { sheet: string }
    expect(wb.getSheetByName(f.sheet)).toBeDefined()
    expect((call('pivot_table', { action: 'filter_pages', name: p.name, field: 'Region' }) as { sheets: string[] }).sheets).toEqual(['East', 'West'])
  })

  it('leaves everything as it was when part of a request fails', () => {
    const { wb, call } = sales()
    const sheets = wb.sheets.length
    expect(() => call('pivot_table', { action: 'create', source: 'Orders', rows: ['Region'], edits: [{ op: 'calcField', name: 'X', formula: '=Nope*2' }] })).toThrow()
    expect(wb.sheets).toHaveLength(sheets)
    const p = call('pivot_table', { action: 'create', source: 'Orders', rows: ['Region'], values: ['Sales'] }) as Record<string, unknown>
    expect(() => call('pivot_table', { action: 'update', id: p.id, style: 'Fancy' })).toThrow('Unknown PivotTable style')
    expect(() => call('pivot_table', { action: 'update', id: p.id, cols: ['Nope'] })).toThrow('not in the PivotTable source')
    expect(() => call('pivot_table', { action: 'update', id: p.id, options: { nope: 1 } })).toThrow()
  })
})

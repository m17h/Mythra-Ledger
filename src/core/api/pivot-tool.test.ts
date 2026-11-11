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

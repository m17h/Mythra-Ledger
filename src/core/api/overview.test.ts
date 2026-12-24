import { describe, expect, it } from 'vitest'
import * as core from '../commands'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { executeTool, type ToolContext } from './index'

function setup() {
  const wb = new Workbook()
  createEngine(wb)
  const ctx: ToolContext = { wb, activeSheetId: wb.sheets[0].id, selection: { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] }, setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (s) => { ctx.selection = s }, replaceWorkbook: () => {} }
  const call = (name: string, args: Record<string, unknown> = {}) => executeTool(ctx, name, args) as Record<string, any>
  return { wb, call }
}

describe('get_workbook_overview', () => {
  it('leaves out what there is none of', () => {
    const o = setup().call('get_workbook_overview')
    expect(Object.keys(o.sheets[0])).toEqual(['id', 'name', 'hidden', 'usedRange'])
    expect(Object.keys(o)).toEqual(['sheet', 'sheetId', 'activeCell', 'ranges', 'preview', 'names', 'sheets'])
  })
  it('names every kind of thing that tools can work on', () => {
    const { wb, call } = setup(), id = wb.sheets[0].id
    call('write_range', { range: 'A1', values: [['Item', 'Price'], ['a', 1], ['b', 2], ['c', '=1/0'], ['d', '=B2*2']] })
    call('table', { action: 'add', range: 'A1:B5', data: { name: 'Prices' } })
    call('chart', { action: 'add', dataRange: 'A1:B3', data: { type: 'column', title: 'Prices' } })
    call('scenario', { action: 'add', name: 'Best', cells: 'B2', values: [9] })
    call('checkbox', { action: 'insert', range: 'D1' })
    call('comment', { action: 'add', range: 'A1', text: 'why?' })
    call('outline', { action: 'group', axis: 'row', from: 7, to: 9 })
    call('write_range', { range: 'F1', values: [['=B2', 1], [2, null], [3, null]] })
    call('data_table', { action: 'create', range: 'F1:G3', rowInput: 'B2', columnInput: 'B3' })
    call('page_setup', { action: 'set', data: { printArea: 'A1:B5' } })
    core.saveQuery(wb, { name: 'Sales', source: { kind: 'web', url: 'https://example.com/a.csv', content: { as: 'csv' } }, steps: [], load: {} })
    wb.setWorkbookProps({ ...wb.props, tableStyles: [{ name: 'House', table: true, pivot: false, elements: {} }] })
    call('sheet_operation', { action: 'view', outlineSymbols: false })
    core.saveAction(wb, { id: 'x', name: 'Tidy', steps: [{ tool: 'recalculate', args: {} }] })
    const o = call('get_workbook_overview'), s = o.sheets[0]
    expect(o).toMatchObject({ queries: [{ name: 'Sales', connectionOnly: true }], actions: ['Tidy'], ownTableStyles: ['House'] })
    expect(o.ownPivotStyles).toBeUndefined()
    expect(s).toMatchObject({ id, tables: [{ name: 'Prices' }], charts: [{ type: 'column', title: 'Prices' }], scenarios: ['Best'], comments: 1, outline: { rowLevels: 1, symbolsHidden: true }, dataTables: ['F1:G3'], printArea: 'A1:B5' })
    expect(s.errors).toBeGreaterThanOrEqual(1)
    expect(s.formulas).toBeGreaterThanOrEqual(2)
    // The definition of a chart comes from the chart tool.
    expect(s.charts[0].series).toBeUndefined()
  })
  it('does not name hidden scenarios of a protected sheet, and stays short with very many things', () => {
    const { wb, call } = setup(), id = wb.sheets[0].id
    core.saveScenario(wb, id, null, { name: 'Secret', cells: 'A1', values: ['1'], comment: '', locked: true, hidden: true })
    wb.setSheetProp(id, 'merges', Array.from({ length: 5000 }, (_, i) => ({ start: { row: i, col: 0 }, end: { row: i, col: 1 } })))
    expect(call('get_workbook_overview').sheets[0].scenarios).toEqual(['Secret'])
    core.protectSheet(wb, id)
    const s = call('get_workbook_overview').sheets[0]
    expect(s.scenarios).toBeUndefined()
    expect(s.merges).toHaveLength(101)
    expect(s.merges[100]).toBe('and 4900 more')
  })
})

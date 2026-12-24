import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { executeTool, type ToolContext } from './index'
import * as cmd from '../commands'

function setup() {
  const wb = new Workbook(); createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = { wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: id => { ctx.activeSheetId = id }, setSelection: s => { ctx.selection = s }, replaceWorkbook: w => { ctx.wb = w; ctx.activeSheetId = w.sheets[0].id }
  }
  const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args)
  return { wb, ctx, call, s: wb.sheets[0] }
}

describe('Cellar tools: behaviour', () => {
  it('sheet names with spaces', () => {
    const { call, wb } = setup()
    call('sheet_operation', { action: 'add', name: 'My Sheet' })
    call('write_range', { range: "'My Sheet'!A1:B1", values: [[1, '=A1*2']] })
    const s = wb.getSheetByName('My Sheet')!
    expect(s.getValue(0, 1)).toBe(2)
    call('write_range', { sheet: 'My Sheet', range: 'C1', values: [['=SUM(A1:B1)']] })
    expect(s.getValue(0, 2)).toBe(3)
    const r = call('read_range', { range: "'My Sheet'!A1:C1" })
    expect(r.grid).toEqual([[1, { v: 2, f: '=A1*2' }, { v: 3, f: '=SUM(A1:B1)' }]])
  })
  it('read_range pagination', () => {
    const { call } = setup()
    call('write_range', { range: 'A1', values: Array.from({ length: 10 }, (_, i) => [i, i * 2]) })
    const p1 = call('read_range', { range: 'A1:B10', limit: 5, mode: 'values' })
    expect(p1.grid).toEqual([[0, 0], [1, 2], [2]])
    expect(p1.nextOffset).toBe(5)
    const p2 = call('read_range', { range: 'A1:B10', offset: 5, limit: 5, mode: 'values' })
    expect(p2.grid).toEqual([[4], [3, 6], [4, 8]])
    expect(p2.start).toBe('B3')
  })
  it('apply_operations atomic with runtime failure', () => {
    const { call, s, wb } = setup()
    call('write_range', { range: 'A1', values: [['keep']] })
    expect(() => call('apply_operations', { operations: [
      { tool: 'write_range', args: { range: 'A1', values: [['changed']] } },
      { tool: 'sheet_operation', args: { action: 'rename', sheet: 'Nope', name: 'x' } }
    ] })).toThrow()
    expect(s.getValue(0, 0)).toBe('keep')
    expect(wb.undoLabel).toMatch(/write_range/)
  })
  it('apply_operations add sheet then write', () => {
    const { call, wb } = setup()
    call('apply_operations', { operations: [
      { tool: 'sheet_operation', args: { action: 'add', name: 'Data 1' } },
      { tool: 'write_range', args: { sheet: 'Data 1', range: 'A1', values: [[5]] } }
    ] })
    expect(wb.getSheetByName('Data 1')!.getValue(0, 0)).toBe(5)
    call('undo')
    expect(wb.sheets.length).toBe(1)
  })
  it('insert_delete letters and numbers', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1:C1', values: [[1, 2, '=A1+B1']] })
    call('insert_delete', { axis: 'col', action: 'insert', at: 'B' })
    expect(s.getCell(0, 3)?.formula).toBe('A1+C1')
    call('insert_delete', { axis: 'row', action: 'insert', at: 1, count: 2 })
    expect(s.getCell(2, 3)?.formula).toBe('A3+C3')
  })
  it('insert_delete moves only the cells behind a range', () => {
    const { call, s, wb } = setup(), row = (r: number) => [0, 1, 2, 3].map((c) => s.getValue(r, c))
    call('write_range', { range: 'A1:C3', values: [[1, 2, 3], [4, 5, 6], [7, 8, 9]] })
    call('insert_delete', { axis: 'col', action: 'insert', range: 'B1:B2' })
    expect([row(0), row(1), row(2)]).toEqual([[1, null, 2, 3], [4, null, 5, 6], [7, 8, 9, null]])
    call('insert_delete', { axis: 'row', action: 'delete', range: 'A1' })
    expect([0, 1, 2].map((r) => s.getValue(r, 0))).toEqual([4, 7, null])
    call('undo'); call('undo')
    expect([row(0), wb.canUndo]).toEqual([[1, 2, 3, null], true])
    expect(() => call('insert_delete', { axis: 'row', action: 'insert' })).toThrow('Give at')
    expect(() => call('insert_delete', { axis: 'row', action: 'insert', at: 1, range: 'A1' })).toThrow('Give at')
  })
  it('sort_range header default', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1', values: [['h'], [3], [1], [2]] })
    call('sort_range', { range: 'A1:A4', keys: [{ column: 'A' }] })
    expect([0, 1, 2, 3].map(r => s.getValue(r, 0))).toEqual(['h', 1, 2, 3])
  })
  it('find and replace', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1:A3', values: [['a.b'], ['axb'], ['=SUM(B1:B2)']] })
    const f = call('find', { text: '.' })
    expect(f.total).toBe(1)
    call('replace', { range: 'A1:A3', text: 'B2', replacement: 'B3', in: 'formulas' })
    expect(s.getCell(2, 0)?.formula).toBe('SUM(B1:B3)')
    const f2 = call('find', { text: 'true' })
    expect(f2.total).toBe(0)
  })
  it('defined name and fill', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1:A3', values: [[1], [2], [3]] })
    call('write_range', { range: 'B1', values: [['=A1*2']] })
    call('fill', { source: 'B1', range: 'B1:B3' })
    expect([0, 1, 2].map(r => s.getValue(r, 1))).toEqual([2, 4, 6])
  })
  it('rename to same name different case', () => {
    const { call, wb, s } = setup()
    call('sheet_operation', { action: 'rename', sheet: s.name, name: 'sheet1' })
    expect(wb.sheets[0].name).toBe('sheet1')
  })
  it('hyperlink bad', () => {
    const { call } = setup()
    expect(() => call('hyperlink', { range: 'A1', target: 'javascript:alert(1)' })).toThrow()
  })
  it('table add', () => {
    const { call, s } = setup()
    call('table', { action: 'add', range: 'A1:B3', data: { name: 'Sales', columns: [{ name: 'a' }, { name: 'b' }] } })
    expect(s.props.tables[0].range).toBeDefined()
  })
  it('evaluate', () => {
    const { call } = setup()
    expect(call('evaluate_formula', { formula: '=1+2' }).value).toBe(3)
  })
})

describe('Cellar tools: regressions', () => {
  it('find matches booleans and errors by their displayed text', () => {
    const { call } = setup()
    call('write_range', { range: 'A1:A3', values: [[true], ['#N/A'], ['x']] })
    expect(call('find', { text: 'TRUE', caseSensitive: true }).total).toBe(1)
    expect(call('find', { text: '#N/A' }).total).toBe(1)
  })
  it('replace keeps number-like text as text', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1:A2', values: [["'007"], ['ID-1']] })
    call('replace', { range: 'A1:A2', text: '7', replacement: '8' })
    expect(s.getValue(0, 0)).toBe('008')
    call('replace', { range: 'A1:A2', text: 'ID-', replacement: '' })
    expect(s.getValue(1, 0)).toBe(1)
  })
  it('a lone "=" is written as text, like typing it', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1', values: [['=']] })
    expect(s.getValue(0, 0)).toBe('=')
  })
  it('duplicating a sheet with a 31-character name yields a valid name', () => {
    const { call, wb, s } = setup()
    cmd.renameSheet(wb, s.id, 'A'.repeat(31))
    call('sheet_operation', { action: 'duplicate', sheet: 'A'.repeat(31) })
    expect(wb.sheets[1].name.length).toBeLessThanOrEqual(31)
  })
  it('inserting columns that would push data off the sheet fails atomically with a clear error', () => {
    const { call, s, wb } = setup()
    call('write_range', { range: 'A1', values: [['a']] })
    call('write_range', { range: 'XFD2', values: [['edge']] })
    expect(() => call('apply_operations', { operations: [
      { tool: 'write_range', args: { range: 'B1', values: [['b']] } },
      { tool: 'insert_delete', args: { axis: 'col', action: 'insert', at: 'A' } }
    ] })).toThrow('off the end')
    expect(s.getValue(0, 1)).toBe(null)
    expect(s.getValue(1, 16383)).toBe('edge')
    expect(wb.undoLabel).toMatch(/write_range/)
  })
  it('list validations given a bare range become references; literal lists stay literal', () => {
    const { call, s } = setup()
    call('data_validation', { action: 'add', range: 'B1:B5', data: { type: 'list', formulas: ['$A$1:$A$3'] } })
    call('data_validation', { action: 'add', range: 'C1:C5', data: { type: 'list', formulas: ['Yes,No'] } })
    expect(s.props.dataValidations.map(d => d.formulas)).toEqual([['=$A$1:$A$3'], ['Yes,No']])
  })
})

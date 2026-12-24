import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { setRangeInputs } from '../commands'
import { addShape } from '../commands/objects'
import { DYNAMIC_TYPES } from '../commands/filterCriteria'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { executeTool, type ToolContext } from './index'
import { dynamicTypes } from './auditSchemas'

type Input = string | number | null
function setup(rows: Input[][]) {
  const wb = new Workbook()
  createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = {
    wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (s) => { ctx.selection = s }, replaceWorkbook: (w) => { ctx.wb = w }
  }
  const s = wb.sheets[0]
  setRangeInputs(wb, s.id, a, rows)
  const col = (c: number, from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => s.getValue(from + i, c))
  return { wb, s, ctx, col, call: (name: string, args: unknown = {}) => executeTool(ctx, name, args) as Record<string, unknown> & { items: Record<string, unknown>[] } }
}
const list = () => setup([['Item', 'Prio', 'Qty'], ['A', 'Low', 5], ['B', 'High', 2], ['C', 'Medium', 9], ['D', 'High', 7]])

describe('trace_formula', () => {
  it('follows precedents and dependents, also on another sheet, and finds the source of an error', () => {
    const { wb, call, s } = setup([[1, '=A1*2', '=B1+1'], [0, '=1/A2', '=B2+1']])
    const other = call('sheet_operation', { action: 'add', name: 'Other one' }) as { sheet?: string }
    expect(other).toBeDefined()
    call('write_range', { sheet: 'Other one', range: 'A1', values: [['=Sheet1!C1']] })
    const undo = wb.undoLabel
    const up = call('trace_formula', { sheet: 'Sheet1', cell: 'C1', levels: 5 })
    expect(up).toMatchObject({ cell: 'Sheet1!C1', formula: '=B1+1', count: 2 })
    expect(up.links).toEqual([{ from: 'Sheet1!B1', to: 'Sheet1!C1', level: 1 }, { from: 'Sheet1!A1', to: 'Sheet1!B1', level: 2 }])
    expect(call('trace_formula', { sheet: s.name, cell: 'A1', direction: 'dependents', levels: 9 }).links).toMatchObject([{ to: 'Sheet1!B1' }, { to: 'Sheet1!C1' }, { to: "'Other one'!A1", level: 3 }])
    expect(call('trace_formula', { sheet: s.name, cell: 'C2', direction: 'error' }).links).toEqual([{ from: 'Sheet1!B2', to: 'Sheet1!C2', level: 1, error: true }, { from: 'Sheet1!A2', to: 'Sheet1!B2', level: 2 }])
    expect(wb.undoLabel).toBe(undo)
    call('write_range', { sheet: 'Sheet1', range: 'E1', values: [['=F1', '=E1']] })
    expect(call('trace_formula', { direction: 'circular' })).toMatchObject({ count: 2, cells: [{ cell: 'Sheet1!E1', formula: '=F1' }, { cell: 'Sheet1!F1' }] })
  })
})

describe('check_errors', () => {
  it('lists, fixes and ignores, each change one undo step', () => {
    const { wb, s, call } = setup([["'12", 1, '=1/0'], ["'13", 2, null]])
    const all = call('check_errors', {})
    expect(all.items.map((e) => [e.cell, e.check])).toEqual([['C1', 'evalError'], ['A1', 'numberStoredAsText'], ['A2', 'numberStoredAsText']].sort((x, y) => (x[0][1] + x[0][0]).localeCompare(y[0][1] + y[0][0])))
    expect(all.items.find((e) => e.cell === 'C1')).toMatchObject({ value: '#DIV/0!', formula: '=1/0', title: 'Divide by Zero Error' })
    expect(call('check_errors', { checks: ['evalError'] }).count).toBe(1)
    call('check_errors', { action: 'fix', fix: 'convert', range: 'A1:A2' })
    expect([s.getValue(0, 0), s.getValue(1, 0)]).toEqual([12, 13])
    wb.undo()
    expect(s.getValue(0, 0)).toBe('12')
    call('check_errors', { action: 'ignore', range: 'A1:A2', checks: ['numberStoredAsText'] })
    expect(call('check_errors').count).toBe(1)
    expect(() => call('check_errors', { action: 'fix', fix: 'includeCells', range: 'A1' })).toThrow('Nothing')
    expect(() => call('check_errors', { action: 'fix', fix: 'convert' })).toThrow('range is required')
  })
})

describe('go_to_special', () => {
  it('selects what it finds and only reports with select:false', () => {
    const { ctx, call, wb } = setup([[1, 'x', '=A1'], [null, 2, '=B1']])
    const undo = wb.undoLabel
    expect(call('go_to_special', { kind: 'constants', types: ['numbers'] })).toMatchObject({ count: 2, cells: 2, ranges: ['A1', 'B2'], selected: true })
    expect(ctx.selection).toEqual({ active: { row: 0, col: 0 }, ranges: [parseRange('A1'), parseRange('B2')] })
    expect(call('go_to_special', { kind: 'formulas', types: ['text'], select: false })).toMatchObject({ ranges: ['C2'], selected: false })
    expect(call('go_to_special', { kind: 'blanks', range: 'A1:C2', select: false }).ranges).toEqual(['A2'])
    expect(call('go_to_special', { kind: 'precedents', cell: 'C2', select: false }).ranges).toEqual(['B1'])
    expect(ctx.selection.ranges).toHaveLength(2)
    expect(call('go_to_special', { kind: 'notes' })).toMatchObject({ count: 0, message: 'No cells were found.' })
    expect(wb.undoLabel).toBe(undo)
  })
})

describe('paste_special', () => {
  it('adds, transposes, links and pastes values in one undo step', () => {
    const { wb, s, call } = setup([[1, 2], [10, '=A1+5']])
    call('paste_special', { source: 'A1:B1', range: 'A2', operation: 'add', what: 'values' })
    expect([s.getValue(1, 0), s.getCell(1, 1)?.formula, s.getValue(1, 1)]).toEqual([11, '(A1+5)+2', 8])
    wb.undo()
    expect(s.getValue(1, 0)).toBe(10)
    call('paste_special', { source: 'A1:B2', range: 'D1', what: 'values', transpose: true })
    expect([s.getValue(0, 4), s.getValue(1, 3), s.getValue(1, 4)]).toEqual([10, 2, 6])
    expect(call('paste_special', { source: 'A1:B1', range: 'D5', link: true })).toMatchObject({ range: 'D5:E5' })
    expect(s.getCell(4, 4)?.formula).toBe('B1')
  })
  it('without a choice copies the drawing objects on the cells too, as Paste does; no choice of Paste Special does, nor a fill over the source', () => {
    const { wb, s, call } = setup([[1], [2]]), rows = () => (s.props.shapes ?? []).map((x) => x.anchor.from.row).sort((a, b) => a - b)
    addShape(wb, s.id, { kind: 'shape', name: 'mark', geom: { preset: 'rect' } }, { x: 3, y: 2, w: 20, h: 8 })
    expect(rows()).toEqual([0])
    call('paste_special', { source: 'A1:A2', range: 'A5' })
    expect([rows(), s.getValue(5, 0)]).toEqual([[0, 4], 2])
    wb.undo()
    expect([rows(), s.getValue(5, 0)]).toEqual([[0], null])
    for (const what of ['all', 'values', 'formats', 'noBorders']) call('paste_special', { source: 'A1:A2', range: 'A5', what })
    call('paste_special', { source: 'A1:A2', range: 'A5', transpose: true })
    call('fill', { source: 'A1', range: 'A1:A3' })
    expect(rows()).toEqual([0])
    call('fill', { source: 'A1', range: 'A2:A4' })
    expect(rows()).toEqual([0, 1, 2, 3])
  })
})

describe('sorting and filtering', () => {
  it('sorts by colour, custom list, case and from left to right', () => {
    const { s, col, call } = list()
    call('format_range', { range: 'A4', style: { fill: { color: '#FFFF00' } } })
    call('sort_range', { range: 'A1:C5', keys: [{ column: 'A', by: 'cellColor', color: '#ffff00' }, { column: 'B', customList: 'High,Medium,Low' }] })
    expect(col(0, 1, 4)).toEqual(['C', 'B', 'D', 'A'])
    call('write_range', { range: 'F1', values: [[3, 1, 2], ['c', 'a', 'b']] })
    call('sort_range', { range: 'F1:H2', keys: [{ row: 1 }], hasHeader: false, leftToRight: true })
    expect([5, 6, 7].map((c) => s.getValue(1, c))).toEqual(['a', 'b', 'c'])
    expect(() => call('sort_range', { range: 'F1:H2', keys: [{ row: 9 }], leftToRight: true })).toThrow('within range')
    expect(() => call('sort_range', { range: 'F1:H2', keys: [{}] })).toThrow('column is required')
  })

  it('filters by colour, average and date, on a sheet and in a table', () => {
    const { s, call } = list()
    call('format_range', { range: 'A3', style: { fill: { color: '#FF0000' } } })
    const hidden = () => [...s.hiddenRows].sort()
    call('set_autofilter', { range: 'A1:C5', columns: { A: { color: { by: 'cell', color: '#FF0000' } } } })
    expect(hidden()).toEqual([1, 3, 4])
    call('set_autofilter', { range: 'A1:C5', columns: { C: { dynamic: { type: 'aboveAverage' } } } })
    expect(hidden()).toEqual([1, 2])
    call('set_autofilter', { range: 'A1:C5', enabled: false })
    call('write_range', { range: 'C2', values: [['2024-01-05'], ['2025-03-01'], ['2025-04-01'], ['2026-01-01']] })
    call('table', { action: 'add', range: 'A1:C5', data: { name: 'T' } })
    call('table', { action: 'filter', table: 'T', columns: { Qty: { dateGroups: [{ year: 2025 }] } } })
    expect(hidden()).toEqual([1, 4])
    expect(() => call('set_autofilter', { range: 'A1:C5', columns: { C: { dynamic: { type: 'someday' } } } })).toThrow()
    expect([...dynamicTypes].sort()).toEqual([...DYNAMIC_TYPES].sort())
  })

  it('runs an advanced filter in place and as a copy, and asks before clearing cells', () => {
    const { wb, s, call } = list()
    call('write_range', { range: 'E1', values: [['Prio', 'Qty'], ['High', '>5'], ['Low', null]] })
    expect(call('advanced_filter', { range: 'A1:C5', criteria: 'E1:F3' })).toMatchObject({ found: 2, total: 4 })
    expect([...s.hiddenRows]).toEqual([2, 3])
    call('advanced_filter', { action: 'clear' })
    expect(s.hiddenRows.size).toBe(0)
    expect(() => call('advanced_filter', { action: 'clear' })).toThrow('no advanced filter')
    call('write_range', { range: 'I9', values: [['keep']] })
    expect(() => call('advanced_filter', { range: 'A1:C5', criteria: 'E1:F3', copyTo: 'H1' })).toThrow('overwrite')
    expect(s.getValue(8, 8)).toBe('keep')
    expect(call('advanced_filter', { range: 'A1:C5', criteria: 'E1:F3', copyTo: 'H1', overwrite: true })).toMatchObject({ copied: 'Sheet1!H1:J3' })
    expect([s.getValue(1, 7), s.getValue(2, 7), s.getValue(8, 8)]).toEqual(['A', 'D', null])
    wb.undo()
    expect([s.getValue(1, 7), s.getValue(8, 8)]).toEqual([null, 'keep'])
  })
})

describe('defined_name', () => {
  it('follows the rules for names and makes names from labels', () => {
    const { wb, call } = list()
    expect(() => call('defined_name', { action: 'add', name: 'Q1', formula: 'Sheet1!$A$1' })).toThrow('Invalid')
    expect(() => call('defined_name', { action: 'add', name: 'two words', formula: '1' })).toThrow('Invalid')
    call('defined_name', { action: 'add', name: 'Größe', formula: '=Sheet1!$C$2', comment: 'first' })
    call('defined_name', { action: 'update', name: 'größe', formula: 'Sheet1!$C$3' })
    expect(wb.names).toEqual([{ name: 'größe', formula: 'Sheet1!$C$3', comment: 'first' }])
    expect(call('defined_name', { action: 'create_from_selection', range: 'A1:C5', from: ['top'] }).names).toEqual(['Item', 'Prio', 'Qty'])
    expect(wb.names.find((n) => n.name === 'Qty')?.formula).toBe('Sheet1!$C$2:$C$5')
    wb.undo()
    expect(wb.names).toHaveLength(1)
  })
})

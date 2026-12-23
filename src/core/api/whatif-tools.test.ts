import { describe, expect, it } from 'vitest'
import { ANALYSIS_TOOLS, setRangeInputs, SUBTOTAL_FUNCTIONS } from '../commands'
import { createEngine } from '../engine'
import { parseAddress } from '../model/address'
import { Workbook } from '../model/workbook'
import { executeTool, type ToolContext } from './index'
import { analysisToolIds, consolidateFunctions } from './whatifSchemas'

type Input = string | number | null
function setup(rows: Input[][]) {
  const wb = new Workbook()
  createEngine(wb)
  const a = { row: 0, col: 0 }, s = wb.sheets[0]
  const ctx: ToolContext = {
    wb, activeSheetId: s.id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (x) => { ctx.selection = x }, replaceWorkbook: (w) => { ctx.wb = w }
  }
  setRangeInputs(wb, s.id, a, rows)
  const get = (at: string, sheet = s.name) => { const p = parseAddress(at)!; return wb.getSheetByName(sheet)!.getValue(p.row, p.col) }
  return { wb, s, get, call: (name: string, args: unknown = {}) => executeTool(ctx, name, args) as Record<string, any> }
}
const profit = () => setup([['Units', 10], ['Price', 25], ['Cost', 15], ['Profit', '=B1*(B2-B3)']])

it('the lists in the schemas are those of the commands', () => {
  expect([...analysisToolIds]).toEqual(ANALYSIS_TOOLS.map((t) => t.id))
  expect([...consolidateFunctions]).toEqual(SUBTOTAL_FUNCTIONS.map((f) => f.id))
})

describe('goal_seek', () => {
  it('finds the input, one undo step', () => {
    const { wb, get, call } = profit()
    expect(call('goal_seek', { cell: 'B4', target: 300, changing: 'B2' })).toMatchObject({ found: true, changing: 'B2', before: 25 })
    expect(get('B2')).toBeCloseTo(45, 3)
    expect(get('B4')).toBeCloseTo(300, 2)
    call('undo')
    expect([get('B2'), get('B4')]).toEqual([25, 100])
    expect(wb.undoLabel).not.toMatch(/Claude/)
  })
  it('changes nothing without a solution, and explains wrong cells', () => {
    const { wb, get, call } = setup([[3], ['=A1^2+1']]), before = wb.undoLabel
    expect(call('goal_seek', { cell: 'A2', target: 0, changing: 'A1' })).toMatchObject({ found: false, message: expect.stringContaining('Nothing was changed') })
    expect([get('A1'), get('A2'), wb.undoLabel]).toEqual([3, 10, before])
    expect(() => call('goal_seek', { cell: 'A1', target: 0, changing: 'A2' })).toThrow('must contain a formula')
    expect(() => call('goal_seek', { cell: 'A2', target: 0, changing: 'A1:B1' })).toThrow('one cell')
    expect(() => call('apply_operations', { operations: [{ tool: 'goal_seek', args: { cell: 'A2', target: 0, changing: 'A1' } }] })).toThrow('not allowed')
  })
})

describe('data_table', () => {
  it('makes and lists tables, also in a batch', () => {
    const { get, call } = profit()
    call('apply_operations', { operations: [{ tool: 'write_range', args: { range: 'D1:F3', values: [['=B4', 20, 30], [1, null, null], [2, null, null]] } }, { tool: 'data_table', args: { range: 'D1:F3', rowInput: 'B2', columnInput: 'B1' } }] })
    expect([get('E2'), get('F2'), get('E3'), get('F3')]).toEqual([5, 15, 10, 30])
    expect(call('data_table', { action: 'list' }).tables).toEqual([{ range: 'D1:F3', results: 'E2:F3', rowInput: 'B2', columnInput: 'B1' }])
    expect(() => call('data_table', { range: 'D1:F3' })).toThrow('Input cell reference is not valid')
    call('undo')
    expect(get('F3')).toBeNull()
  })
})

describe('scenario', () => {
  it('adds, changes, shows, merges, reports and removes', () => {
    const { wb, get, call, s } = profit()
    call('scenario', { action: 'add', name: 'Now', cells: 'B1:B2' })
    call('scenario', { action: 'add', name: 'High', cells: 'B1:B2', values: [20, '=5*8'], comment: 'More', hidden: false })
    expect(call('scenario', { action: 'list' }).scenarios).toEqual([
      { name: 'Now', cells: [{ cell: 'B1', value: 10 }, { cell: 'B2', value: 25 }], locked: true, hidden: false },
      { name: 'High', cells: [{ cell: 'B1', value: 20 }, { cell: 'B2', value: 40 }], comment: 'More', locked: true, hidden: false }
    ])
    call('scenario', { action: 'update', name: 'high', newName: 'Best', locked: false })
    expect(s.props.scenarios?.[1]).toMatchObject({ name: 'Best', comment: 'More', locked: false, cells: [{ value: 20 }, { value: 40 }] })
    call('scenario', { action: 'show', name: 'Best' })
    expect(get('B4')).toBe(500)
    call('undo')
    expect(get('B4')).toBe(100)
    const r = call('scenario', { action: 'summary', results: 'B4' })
    expect(r.sheet).toBe('Scenario Summary')
    expect([get('D9', r.sheet), get('E9', r.sheet), get('F9', r.sheet)]).toEqual([100, 100, 500])
    expect(call('scenario', { action: 'pivot', results: 'B4' }).sheet).toBe('Scenario PivotTable')
    call('sheet_operation', { action: 'add', name: 'Copy' })
    expect(call('scenario', { sheet: 'Copy', action: 'merge', from: 'Sheet1' })).toMatchObject({ merged: 2 })
    call('scenario', { action: 'remove', name: 'Now' })
    expect(s.props.scenarios).toHaveLength(1)
    expect(() => call('scenario', { action: 'update', name: 'Gone' })).toThrow('no scenario called')
    expect(() => call('scenario', { action: 'add', name: 'X', cells: 'B1:B2', values: [1] })).toThrow('every changing cell')
    expect(wb.undoLabel).toMatch(/^Claude: scenario/)
  })
})

describe('solver', () => {
  const lp = () => setup([['x', 0], ['y', 0], ['Profit', '=5*B1+4*B2'], ['Material', '=6*B1+4*B2'], ['Labor', '=B1+2*B2']])
  const model = { objective: 'B3', changing: 'B1:B2', constraints: [{ cells: 'B4', relation: '<=', value: 24 }, { cells: 'B5', relation: '<=', value: 6 }], method: 'lp' }
  it('solves, writes, reports and remembers the model in one undo step', () => {
    const { wb, get, call } = lp()
    const r = call('solver', { ...model, reports: ['answer', 'sensitivity'], scenario: 'Best' })
    expect(r).toMatchObject({ feasible: true, written: true, code: 0, objective: { cell: '$B$3', name: 'Profit', before: 0, after: 21 }, cells: [{ cell: '$B$1', after: 3 }, { cell: '$B$2', after: 1.5 }], reports: ['Answer Report 1', 'Sensitivity Report 1'] })
    expect([get('B1'), get('B2'), get('B3')]).toEqual([3, 1.5, 21])
    expect(call('solver', { action: 'model' }).model).toEqual({ objective: '$B$3', sense: 'max', changing: '$B$1:$B$2', constraints: ['$B$4 <= 24', '$B$5 <= 6'], nonNegative: true, method: 'lp' })
    call('undo')
    expect([wb.sheets.length, get('B3'), wb.names.length, wb.sheets[0].props.scenarios]).toEqual([1, 0, 0, undefined])
    call('redo')
    expect(get('B3')).toBe(21)
    call('write_range', { range: 'B1:B2', values: [[0], [0]] })
    expect(call('solver', {})).toMatchObject({ feasible: true })
    expect(get('B3')).toBe(21)
  })
  it('whole numbers, no solution, keep false and wrong models', () => {
    const { wb, get, call } = lp(), before = wb.undoLabel
    expect(call('solver', { ...model, constraints: [...model.constraints, { cells: 'B1:B2', relation: 'int' }], keep: false })).toMatchObject({ feasible: true, written: false, objective: { after: 20 } })
    expect(call('solver', { ...model, constraints: [...model.constraints, { cells: 'B1', relation: '>=', value: 9 }], reports: ['answer'] })).toMatchObject({ feasible: false, written: false, message: expect.stringContaining('could not find a feasible solution') })
    expect([get('B1'), get('B3'), wb.sheets.length, wb.undoLabel]).toEqual([0, 0, 1, before])
    expect(() => call('solver', {})).toThrow('objective is required')
    expect(() => call('solver', { objective: 'B3' })).toThrow('changing')
    expect(() => call('solver', { ...model, sense: 'value' })).toThrow('target')
    expect(() => call('solver', { ...model, constraints: [{ cells: 'B4', relation: '<=' }] })).toThrow('value of the constraint')
  })
})

describe('forecast_sheet, consolidate and analysis_tool', () => {
  const series = () => setup([['T', 'V'], ...Array.from({ length: 12 }, (_, i) => [i + 1, 5 + 2 * i])])
  it('makes a forecast sheet', () => {
    const { wb, get, call } = series()
    const r = call('forecast_sheet', { range: 'A1:B13', end: 14, statistics: true })
    expect(r).toMatchObject({ sheet: 'Sheet1 Forecast', table: 'A1:E15' })
    expect(get('C15', r.sheet)).toBeCloseTo(31, 3)
    expect(wb.getSheetByName(r.sheet)!.props.charts).toHaveLength(1)
    expect(call('forecast_sheet', { timeline: 'A1:A13', values: 'B1:B13', confidence: null, chart: 'column' })).toMatchObject({ table: 'A1:C17' })
    expect(() => call('forecast_sheet', {})).toThrow('range')
    expect(() => call('forecast_sheet', { range: 'A1:B13', end: 'soon' })).toThrow('not a date or number')
  })
  it('consolidates, and asks before it replaces cells', () => {
    const { get, call } = setup([['', 'Q1'], ['a', 1], ['b', 2], ['', 'Q1'], ['b', 5], ['c', 6]])
    const args = { at: 'D1', sources: ['A1:B3', 'A4:B6'], topLabels: true, leftLabels: true }
    expect(call('consolidate', args)).toMatchObject({ range: 'Sheet1!D1:E4' })
    expect(['E1', 'D3', 'E2', 'E3', 'E4'].map((x) => get(x))).toEqual(['Q1', 'b', 1, 7, 6])
    expect(() => call('consolidate', { ...args, function: 'max' })).toThrow('use overwrite: true')
    call('consolidate', { ...args, function: 'max', overwrite: true })
    expect(get('E3')).toBe(5)
  })
  it('runs analysis tools', () => {
    const { wb, get, call } = series()
    const r = call('analysis_tool', { tool: 'descriptive', input: 'B1:B13', labels: true })
    expect(r).toMatchObject({ message: 'Descriptive Statistics', range: "'Analysis 1'!A1:B15" })
    expect(get('B3', 'Analysis 1')).toBe(16)
    expect(call('analysis_tool', { tool: 'regression', input: 'B1:B13', input2: 'A1:A13', labels: true, output: 'D1' }).range).toMatch(/^Sheet1!D1/)
    expect(get('E18')).toBeCloseTo(2, 9)
    expect(() => call('analysis_tool', { tool: 'random', distribution: 'normal', parameters: [0, 1], count: 5, output: 'A1' })).toThrow('use overwrite: true')
    call('undo')
    expect([get('E18'), wb.sheets.length]).toEqual([null, 2])
    expect(() => call('analysis_tool', { tool: 'tPaired', input: 'B2:B13' })).toThrow()
    expect(() => call('analysis_tool', { tool: 'magic' })).toThrow()
  })
})

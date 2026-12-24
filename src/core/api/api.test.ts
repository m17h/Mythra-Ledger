import { describe, expect, it } from 'vitest'
import { Workbook, type ChangeSet } from '../model/workbook'
import { setRangeInputs } from '../commands'
import { createEngine } from '../engine'
import { executeTool, toolNames, type ToolContext } from './index'
import { toolRegistry } from './schemas'
import { z } from 'zod'
function setup() {
  const wb = new Workbook(); createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = { wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: id => { ctx.activeSheetId = id }, setSelection: s => { ctx.selection = s }, replaceWorkbook: w => { ctx.wb = w; ctx.activeSheetId = w.sheets[0].id }
  }
  const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args)
  const s = wb.sheets[0]
  return { wb, ctx, call, s }
}
describe('Cellar tools: contracts and transactions', () => {
  it('has an MCP-compatible object schema and description for every tool', () => {
    expect(toolNames.length).toBeGreaterThanOrEqual(33)
    for (const name of toolNames) { expect(toolRegistry[name].description.length).toBeGreaterThan(20); expect(toolRegistry[name].schema.shape).toBeDefined(); expect(z.toJSONSchema(toolRegistry[name].schema).type).toBe('object') }
  })
  it('writes typed input in one Claude-origin undo step; undo and redo restore whole tool', () => {
    const { wb, call, s } = setup(); const changes: ChangeSet[] = []; wb.on(c => changes.push(c))
    call('write_range', { range: 'A1:C2', values: [['Label', '12%', true], [2, 3, '=A2+B2']] })
    expect(s.getValue(0, 1)).toBe(.12); expect(s.getCell(1, 2)?.formula).toBe('A2+B2')
    expect(changes).toHaveLength(1); expect(changes[0].origin).toBe('claude')
    expect(wb.styles.get(s.getCell(0, 1)?.styleId).numberFormat).toBe('0%')
    call('undo'); expect(s.cells.size).toBe(0); expect(wb.canUndo).toBe(false)
    call('redo'); expect(s.getValue(0, 0)).toBe('Label')
  })
  it('never undoes or redoes a later user edit', () => {
    const { wb, call, s } = setup(); call('write_range', { range: 'A1', values: [[1]] })
    setRangeInputs(wb, s.id, { row: 0, col: 1 }, [[99]])
    expect(() => call('undo')).toThrow('not a Claude'); wb.undo()
    expect(() => call('redo')).toThrow('not a Claude'); call('undo'); expect(s.cells.size).toBe(0)
  })
  it('rolls back a failing batch and disallows non-transactional batch members', () => {
    const { call, s, wb } = setup()
    expect(() => call('apply_operations', { operations: [{ tool: 'write_range', args: { range: 'A1', values: [[4]] } }, { tool: 'write_range', args: { range: 'invalid', values: [[5]] } }] })).toThrow('Invalid')
    expect(s.cells.size).toBe(0); expect(wb.canUndo).toBe(false)
    for (const tool of ['undo', 'redo', 'create_new_workbook', 'apply_operations', 'get_selection', 'select_range', 'recalculate']) expect(() => call('apply_operations', { operations: [{ tool, args: {} }] })).toThrow('not allowed')
  })
  it('prevalidates child schemas and groups a batch into one undo', () => {
    const { call, s, wb } = setup()
    expect(() => call('apply_operations', { operations: [{ tool: 'write_range', args: { range: 'A1', values: [[7]] } }, { tool: 'format_range', args: { range: 'A1', style: { font: { size: -1 } } } }] })).toThrow()
    expect(s.cells.size).toBe(0)
    call('apply_operations', { operations: [{ tool: 'write_range', args: { range: 'A1:B1', values: [[7, 8]] } }, { tool: 'format_range', args: { range: 'A1:B1', style: { font: { bold: true } } } }] })
    expect(wb.styles.get(s.getCell(0, 1)?.styleId).font?.bold).toBe(true)
    call('undo'); expect(s.cells.size).toBe(0); expect(wb.canUndo).toBe(false)
  })
  it('rejects unknown tools, invalid sheets, malformed grids and out-of-bounds ranges', () => {
    const { call } = setup()
    expect(() => call('eval_javascript')).toThrow('Unknown')
    expect(() => call('write_range', { sheet: 'missing', range: 'A1', values: [[1]] })).toThrow('Sheet not found')
    expect(() => call('write_range', { range: 'A1', values: [[1, 2], [3]] })).toThrow('rectangular')
    expect(() => call('write_range', { range: 'XFD1048576', values: [[1, 2]] })).toThrow('bounds')
    expect(() => call('write_range', { range: 'A1:B2', values: [[1]] })).toThrow('dimensions')
    expect(() => call('read_range', { range: 'XFE1' })).toThrow('Invalid')
    expect(() => call('read_range', { range: '1048577:1048578' })).toThrow('bounds')
    expect(() => call('set_borders', { range: 'A1:XFD100', preset: 'all' })).toThrow('exceeds')
    expect(() => call('format_range', { range: 'A2:B1048576', style: {} })).toThrow('exceeds')
  })
})
describe('Cellar tools: reads, formulas and styles', () => {
  it('reads compact grids with formulas and optional formats, with unambiguous pagination', () => {
    const { call } = setup(); call('write_range', { range: 'A1:B2', values: [['x', 2], ['=B1', false]] })
    const page = call('read_range', { range: 'A1:B2', offset: 1, limit: 2 })
    expect(page.grid).toMatchObject([[2], [{ f: '=B1' }]])
    expect(page.start).toBe('B1'); expect(page.nextOffset).toBe(3)
    expect(call('read_range', { range: 'A1', mode: 'formulas' }).grid).toEqual([[null]])
    const formatted = call('read_range', { range: 'B1', formats: true }).grid as { value: number; style: object; display: string }[][]
    expect(formatted[0][0]).toMatchObject({ value: 2, style: {}, display: '2' })
    expect(call('read_range', { range: 'A1:B2', offset: 99 }).grid).toEqual([])
  })
  it('caps selection preview and read payloads without silently losing long text', () => {
    const { call } = setup(); const long = 'x'.repeat(3000)
    call('write_range', { range: 'A1:B1', values: [[{ value: long }, 9]] })
    expect(JSON.stringify(call('get_selection')).length).toBeLessThan(1000)
    expect(call('read_range', { range: 'A1' }).truncated).toEqual([{ address: 'A1', field: 'value', length: 3000 }])
    expect(call('read_range', { range: 'A1', textLimit: 32767 }).grid).toEqual([[long]])
  })
  it('writes formulas and delegates syntax checks, scratch evaluation and recalculation to engine', () => {
    const { call, wb, s } = setup()
    call('set_formulas', { range: 'B1:B2', formulas: [['SUM(A1:A2)'], ['=A1*2']] })
    expect(s.getCell(1, 1)?.formula).toBe('A1*2')
    let recalc = false
    wb.engine = { ...wb.engine!, validate: f => f === 'bad(' ? 'Unclosed parenthesis' : null, evaluate: () => 42, recalculate: () => { recalc = true } }
    expect(() => call('set_formulas', { range: 'A1', formulas: [['bad(']] })).toThrow('Invalid formula')
    expect(call('evaluate_formula', { formula: '=6*7', at: 'C3' }).value).toBe(42)
    call('recalculate'); expect(recalc).toBe(true)
    expect(() => call('evaluate_formula', { formula: '1', at: 'nope' })).toThrow('Invalid at')
    wb.engine = null; expect(() => call('recalculate')).toThrow('not ready')
  })
  it('fills by copying inputs and translating formulas with the real engine hook', () => {
    const { call, wb, s } = setup()
    wb.engine = { ...wb.engine!, translateFormula: (f, from, to) => f.replace('A1', `A${1 + to.row - from.row}`) }
    call('write_range', { range: 'B1', values: [['=A1*2']] })
    call('fill', { source: 'B1', range: 'B1:B3' })
    expect(s.getCell(2, 1)?.formula).toBe('A3*2')
    expect(() => call('fill', { source: 'B1:B2', range: 'B1:B3' })).toThrow('multiples')
  })
  it('merges font/fill/alignment/number formats and applies borders', () => {
    const { call, s, wb } = setup()
    call('format_range', { range: 'A1:B2', style: { font: { bold: true, color: '#ff0000' }, fill: { color: '#aabbcc' }, alignment: { wrapText: true }, numberFormat: '#,##0.00' } })
    call('format_range', { range: 'A1', style: { font: { italic: true } } })
    call('set_borders', { range: 'A1:B2', preset: 'outside', edge: { style: 'double', color: '#112233' } })
    const style = wb.styles.get(s.styleIdAt(0, 0))
    expect(style.font).toMatchObject({ bold: true, italic: true, color: '#ff0000' }); expect(style.border?.top?.style).toBe('double')
    call('set_borders', { range: 'A1', preset: 'none' }); expect(wb.styles.get(s.styleIdAt(0, 0)).border).toBeUndefined()
  })
  it('merges, unmerges and clears contents/formats separately', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A1:B1', values: [['Keep', 'Discard']] })
    call('merge_cells', { range: 'A1:B1', mode: 'center' })
    expect(s.props.merges).toHaveLength(1); expect(s.getValue(0, 0)).toBe('Keep'); expect(s.getValue(0, 1)).toBeNull()
    call('merge_cells', { range: 'A1:B1', mode: 'unmerge' }); expect(s.props.merges).toHaveLength(0)
    call('clear_range', { range: 'A1', what: 'contents' }); expect(s.getValue(0, 0)).toBeNull(); expect(s.getCell(0, 0)?.styleId).toBeDefined()
    call('clear_range', { range: 'A1:B1', what: 'all' }); expect(s.cells.size).toBe(0)
  })
  it('finds and replaces values/formulas without overwriting computed formulas as text', () => {
    const { call, s } = setup(); call('write_range', { range: 'A1:C2', values: [['Apple', 'apple pie', '=A2'], [12, 'Banana', '=A2*2']] })
    expect(call('find', { text: 'apple', limit: 1 }).total).toBe(2)
    expect(call('find', { text: '^app', regex: true, offset: 1, limit: 1 }).nextOffset).toBeNull()
    expect(call('find', { text: 'A2', in: 'formulas' }).total).toBe(2)
    call('replace', { range: 'A1:B2', text: 'apple', replacement: 'Pear' })
    expect(s.getValue(0, 0)).toBe('Pear'); expect(s.getValue(0, 1)).toBe('Pear pie')
    call('replace', { range: 'C1:C2', text: 'A2', replacement: 'B2', in: 'formulas' }); expect(s.getCell(1, 2)?.formula).toBe('B2*2')
    expect(() => call('find', { text: '(a+)+$', regex: true })).toThrow('Regex')
  })
})
describe('Cellar tools: sheet and structural operations', () => {
  it.each(['row', 'col'] as const)('inserts/deletes, hides/unhides, resizes and autofits %ss', axis => {
    const { call, s } = setup(); call('write_range', { range: 'B2', values: [['a long title']] })
    call('insert_delete', { axis, action: 'insert', at: axis === 'row' ? 2 : 'B', count: 2 })
    expect(s.getValue(axis === 'row' ? 3 : 1, axis === 'row' ? 1 : 3)).toBe('a long title')
    call('insert_delete', { axis, action: 'delete', at: axis === 'row' ? 2 : 'B', count: 2 }); expect(s.getValue(1, 1)).toBe('a long title')
    const map = axis === 'row' ? s.rowHeights : s.colWidths; const hidden = axis === 'row' ? s.hiddenRows : s.hiddenCols
    call('resize', { axis, from: axis === 'row' ? 2 : 'B', size: 99 }); expect(map.get(1)).toBe(99)
    call('resize', { axis, from: axis === 'row' ? 2 : 'B', autofit: true }); expect(axis === 'row' ? s.rowHeight(1) : map.get(1)).toBeGreaterThan(0); expect(map.get(1)).not.toBe(99)
    call('hide', { axis, from: axis === 'row' ? 2 : 'B', hidden: true }); expect(hidden.has(1)).toBe(true)
    call('hide', { axis, from: axis === 'row' ? 2 : 'B', hidden: false }); expect(hidden.has(1)).toBe(false)
  })
  it('adds, duplicates, renames, colors, moves, activates and removes sheets', () => {
    const { call, wb, ctx, s } = setup()
    call('sheet_operation', { action: 'add', name: 'Sales' }); expect(wb.sheets).toHaveLength(2)
    call('sheet_operation', { action: 'duplicate', sheet: 'Sales', name: 'Copy' })
    call('sheet_operation', { action: 'rename', sheet: 'Copy', name: 'Renamed' })
    call('sheet_operation', { action: 'tab_color', sheet: 'Renamed', color: '#abcdef' })
    call('sheet_operation', { action: 'move', sheet: 'Renamed', index: 1 }); expect(wb.sheets[0].name).toBe('Renamed')
    call('sheet_operation', { action: 'activate', sheet: 'Renamed' }); expect(ctx.activeSheetId).toBe(wb.sheets[0].id)
    expect(wb.sheets[0].props.tabColor).toBe('#abcdef')
    call('sheet_operation', { action: 'hide', sheet: s.name }); expect(s.props.hidden).toBe(true)
    call('sheet_operation', { action: 'show', sheet: s.name }); expect(s.props.hidden).toBe(false)
    call('sheet_operation', { action: 'delete', sheet: 'Sales' }); expect(wb.sheets).toHaveLength(2)
    expect(() => call('read_range', { sheet: s.name, range: 'Renamed!A1' })).toThrow('conflicts')
  })
  it('selects a sheet-qualified range, exposes selection preview and overview', () => {
    const { call, ctx } = setup(); call('sheet_operation', { action: 'add', name: 'My Sheet' })
    call('write_range', { range: "'My Sheet'!B2", values: [[8]] })
    call('select_range', { range: "'My Sheet'!B2:C3" })
    expect(ctx.selection.active).toEqual({ row: 1, col: 1 }); expect(call('get_selection').sheet).toBe('My Sheet')
    expect(call('get_workbook_overview').sheets).toEqual(expect.arrayContaining([expect.objectContaining({ name: 'My Sheet', usedRange: 'B2' })]))
  })
  it('sorts rows, configures filters and freeze panes', () => {
    const { call, s } = setup(); call('write_range', { range: 'A1:B3', values: [['Name', 'Value'], ['B', 2], ['A', 1]] })
    call('sort_range', { range: 'A1:B3', keys: [{ column: 'A' }] }); expect(s.getValue(1, 0)).toBe('A')
    call('set_autofilter', { range: 'A1:B3', columns: { A: { values: ['A'] } } }); expect(s.props.autoFilter?.columns[0].values).toEqual(['A'])
    call('set_autofilter', { range: 'A1:B3', enabled: false }); expect(s.props.autoFilter).toBeUndefined()
    call('freeze_panes', { rows: 1, cols: 2 }); expect(s.props.freeze).toEqual({ rows: 1, cols: 2 })
    call('freeze_panes'); expect(s.props.freeze).toBeUndefined()
  })
})
describe('Cellar tools: workbook features', () => {
  it('adds/lists/removes conditional formats and validates rules', () => {
    const { call, s } = setup()
    const added = call('conditional_format', { action: 'add', range: 'A1:A10', rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['10'], style: { font: { bold: true } } }] })
    expect(call('conditional_format', { action: 'list' }).items).toHaveLength(1)
    expect(() => call('conditional_format', { action: 'add', range: 'B1', rules: [{ type: 'madeUp' }] })).toThrow()
    call('conditional_format', { action: 'remove', id: added.id }); expect(s.props.conditionalFormats).toHaveLength(0)
  })
  it('adds/updates/lists/removes validation rules', () => {
    const { call, s } = setup(); const added = call('data_validation', { action: 'add', range: 'A1:A5', data: { type: 'list', formulas: ['Yes,No'], allowBlank: true } })
    call('data_validation', { action: 'update', id: added.id, data: { formulas: ['Maybe,No'] } }); expect(s.props.dataValidations[0].formulas).toEqual(['Maybe,No'])
    expect(call('data_validation', { action: 'list' }).items).toHaveLength(1)
    call('data_validation', { action: 'remove', id: added.id }); expect(s.props.dataValidations).toHaveLength(0)
  })
  it('manages scoped and global defined names', () => {
    const { call, wb } = setup(); call('defined_name', { action: 'add', name: 'TaxRate', formula: '0.2' })
    call('defined_name', { action: 'add', name: 'TaxRate', formula: '0.3', sheetScoped: true })
    call('defined_name', { action: 'update', name: 'TaxRate', formula: '0.4' }); expect(wb.names[1].formula).toBe('0.4')
    expect(call('defined_name', { action: 'list' }).items).toHaveLength(2)
    call('defined_name', { action: 'remove', name: 'TaxRate' }); expect(wb.names).toHaveLength(1)
    expect(() => call('defined_name', { action: 'add', name: 'A1', formula: '1' })).toThrow('Invalid')
  })
  it('manages tables without discarding their data and rejects overlaps/duplicates', () => {
    const { call, s } = setup(); call('write_range', { range: 'A1:B2', values: [['Name', 'Value'], ['A', 10]] })
    const added = call('table', { action: 'add', range: 'A1:B2', data: { name: 'Sales', columns: [{ name: 'Name' }, { name: 'Value' }] } })
    expect(call('table', { action: 'list' }).items).toHaveLength(1)
    expect(() => call('table', { action: 'add', range: 'A1:B2', data: { name: 'Other', columns: [{ name: 'Name' }, { name: 'Value' }] } })).toThrow('overlap')
    call('table', { action: 'update', id: added.id, data: { showBandedRows: true } }); expect(s.props.tables[0].showBandedRows).toBe(true)
    call('table', { action: 'remove', id: added.id }); expect(s.getValue(1, 1)).toBe(10)
  })
  it('manages chart definitions', () => {
    const { call, s } = setup(); const added = call('chart', { action: 'add', data: { type: 'column', title: 'Sales', series: [{ values: 'Sheet1!B2:B10', categories: 'Sheet1!A2:A10' }], anchor: { from: { row: 0, col: 3 }, to: { row: 12, col: 10 } } } })
    call('chart', { action: 'update', id: added.id, data: { type: 'line' } }); expect(s.props.charts[0].type).toBe('line')
    expect(call('chart', { action: 'list' }).items).toHaveLength(1)
    call('chart', { action: 'remove', id: added.id }); expect(s.props.charts).toHaveLength(0)
  })
  it('writes and removes comments and safe hyperlinks', () => {
    const { call, s } = setup(); call('comment', { range: 'A1', text: 'Check this' }); expect([...s.comments.values()][0].text).toBe('Check this')
    call('hyperlink', { range: 'B1', target: 'https://example.com' }); expect([...s.hyperlinks.values()][0].target).toBe('https://example.com')
    expect(() => call('hyperlink', { range: 'C1', target: 'javascript:alert(1)' })).toThrow('Only http')
    call('comment', { range: 'A1' }); call('hyperlink', { range: 'B1' }); expect(s.comments.size + s.hyperlinks.size).toBe(0)
  })
  it('requires explicit confirmation and saved or empty document for replacement', () => {
    const { call, ctx, s } = setup()
    expect(() => call('create_new_workbook', {})).toThrow()
    call('write_range', { range: 'A1', values: [[1]] })
    expect(() => call('create_new_workbook', { confirmed: true })).toThrow('Save')
    ctx.dirty = false; call('create_new_workbook', { confirmed: true }); expect(ctx.wb.sheets[0].cells.size).toBe(0); expect(ctx.wb.sheets[0]).not.toBe(s)
  })
})

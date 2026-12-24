import { beforeEach, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { toolNames, toolRegistry } from '../api'
import { createEngine } from '../engine'
import { parseRange, type RangeAddress } from '../model/address'
import { Workbook } from '../model/workbook'
import { setCellInput } from '../commands'
import { ActionPlan, actionHash, actionTools, DESCRIBE, describeStep, exportActions, importActions, parseAction, parseActions, runAction, shiftRef, TOOL_REFS, type ActionStep, type RunView, type SavedAction } from '.'

let wb: Workbook, view: RunView
const sel = (...ranges: string[]): RunView['selection'] => { const r = ranges.map((t) => parseRange(t) as RangeAddress); return { active: r[r.length - 1].start, ranges: r } }
const act = (steps: ActionStep[], more: Partial<SavedAction> = {}): SavedAction => parseAction({ id: 'a1', name: 'Test', steps, ...more })
const go = (a: SavedAction, values = {}, origin: 'user' | 'claude' = 'user') => runAction(wb, { action: a, values, origin, author: 'Me' }, view)
const val = (a: string, sheet = wb.sheets[0]) => { const { start } = parseRange(a)!; return sheet.getValue(start.row, start.col) }
const formula = (a: string) => { const { start } = parseRange(a)!; return wb.sheets[0].getCell(start.row, start.col)?.formula }
beforeEach(() => {
  wb = new Workbook()
  createEngine(wb)
  view = { activeSheetId: wb.sheets[0].id, selection: sel('A1') }
})

describe('running an action', () => {
  it('is one undo step, also when a later step reads what an earlier one calculated', () => {
    setCellInput(wb, wb.sheets[0].id, 9, 0, 'before')
    const a = act([{ tool: 'write_range', args: { range: 'A1', values: [['2'], ['=A1*10'], ['']] } }, { tool: 'goal_seek', args: { cell: 'A2', target: 50, changing: 'A1' } }, { tool: 'format_range', args: { range: 'A2', style: { font: { bold: true } } } }])
    expect(go(a).changed).toBe(true)
    expect(val('A1')).toBeCloseTo(5)
    expect(wb.undoLabel).toBe('Test')
    wb.undo()
    expect([val('A1'), val('A2'), val('A10')]).toEqual([null, null, 'before'])
    wb.redo()
    expect(val('A2')).toBeCloseTo(50)
  })
  it('stops at the first failing step, says which and why, and takes everything back, Redo included', () => {
    setCellInput(wb, wb.sheets[0].id, 0, 0, 'x')
    setCellInput(wb, wb.sheets[0].id, 1, 0, 'undone')
    wb.undo()
    const token = wb.historyToken, size = wb.historySize
    const a = act([{ tool: 'write_range', args: { range: 'A1', values: [['y']] } }, { tool: 'sheet_operation', args: { action: 'rename', sheet: 'Nowhere', name: 'B' } }, { tool: 'write_range', args: { range: 'A3', values: [['z']] } }])
    expect(() => go(a)).toThrow(/^Step 2 \(Rename Nowhere to “B”\): Sheet not found/)
    expect([val('A1'), val('A3')]).toEqual(['x', null])
    expect(wb.historyToken).toBe(token)
    expect(wb.historySize).toBe(size)
    expect(wb.redoLabel).toBeDefined()
    wb.redo()
    expect(val('A2')).toBe('undone')
  })
  it('leaves no step when nothing changed, and never two groups at once', () => {
    expect(go(act([{ tool: 'select_range', args: { range: 'C3' } }]))).toEqual({ changed: false, view: { activeSheetId: wb.sheets[0].id, selection: sel('C3') } })
    expect(wb.canUndo).toBe(false)
    wb.beginGroup()
    expect(() => go(act([{ tool: 'select_range', args: { range: 'C3' } }]))).toThrow('still running')
    wb.cancelGroup()
  })
  it('keeps to the history limits after the step, not during it', () => {
    wb.maxHistory = 3
    for (let i = 0; i < 3; i++) setCellInput(wb, wb.sheets[0].id, 20 + i, 0, 'x')
    go(act(Array.from({ length: 10 }, (_, i) => ({ tool: 'write_range', args: { range: `B${i + 1}`, values: [[i]] } }))))
    wb.undo()
    expect(val('B1')).toBeNull()
    expect(val('B10')).toBeNull()
    expect(val('A23')).toBe('x')
  })
  it('moves relative references with the active cell and keeps $ and fixed ones', () => {
    setCellInput(wb, wb.sheets[0].id, 4, 2, '7')
    const a = act([
      { tool: 'write_range', args: { range: 'B1', values: [['=A1*2'], ['=$A$1+A1']] } },
      { tool: 'write_range', args: { range: 'H1', values: [['fixed']] }, fixed: true },
      { tool: 'write_range', args: { range: '$J$1', values: [['pinned']] } }
    ], { anchor: 'A1' })
    view.selection = sel('C5')
    go(a)
    expect([formula('D5'), formula('D6'), val('D5'), val('H1'), val('J1')]).toEqual(['C5*2', '$A$1+C5', 14, 'fixed', 'pinned'])
  })
  it('says so when a relative step leaves the sheet', () => {
    const a = act([{ tool: 'write_range', args: { range: 'A1', values: [['x']] } }], { anchor: 'C3' })
    expect(() => go(a)).toThrow('A1 would lie outside the sheet from here.')
  })
  it('does a step on {selection} for every selected area', () => {
    view.selection = sel('A1:A2', 'C1')
    go(act([{ tool: 'write_range', args: { range: '{cell}', values: [['here']] } }, { tool: 'format_range', args: { range: '{selection}', style: { font: { bold: true } } } }]))
    const bold = (r: number, c: number) => wb.styles.get(wb.sheets[0].styleIdAt(r, c)).font?.bold
    expect([bold(0, 0), bold(1, 0), bold(0, 1), bold(0, 2), val('C1')]).toEqual([true, true, undefined, true, 'here'])
  })
  it('names what a step made for later steps, and stays on the first sheet otherwise', () => {
    const a = act([
      { tool: 'sheet_operation', args: { action: 'add', name: "It's new" }, as: 'Report' }, { tool: 'write_range', args: { sheet: '{Report}', range: 'A1', values: [['on the new one']] } },
      { tool: 'write_range', args: { range: 'A1', values: [['=\'{Report}\'!A1'], ['={Report}!A1']] } }, { tool: 'select_range', args: { sheet: '{Report}', range: 'B2' } }, { tool: 'write_range', args: { range: 'A3', values: [['still here']] } }
    ])
    const r = go(a)
    expect([val('A1'), val('A2'), val('A3')]).toEqual(['on the new one', 'on the new one', 'still here'])
    expect(r.view?.activeSheetId).toBe(wb.sheets.find((s) => s.name === "It's new")!.id)
    wb.undo()
    expect(wb.sheets).toHaveLength(1)
  })
  it('signs comments with the name of the user, and respects protection', () => {
    go(act([{ tool: 'comment', args: { action: 'add', range: 'A1', text: 'Hi' } }]))
    expect(wb.sheets[0].comments.get(0)?.author).toBe('Me')
    wb.setSheetProp(wb.sheets[0].id, 'protection', { enabled: true })
    expect(() => go(act([{ tool: 'write_range', args: { range: 'A1', values: [['x']] } }]))).toThrow(/protected/i)
    expect(val('A1')).toBeNull()
  })
})

describe('inputs', () => {
  const a = () => act([
    { tool: 'write_range', args: { range: 'A1', values: [['{Title}', '{Day}', '{Rate}', 'Total {Title}', '={Rate}*2', '="Hi {Title}"', '={Title}', '=YEAR({Day})', '=SUM({Cells})']] } }
  ], { inputs: [{ name: 'Title', type: 'text' }, { name: 'Day', type: 'date' }, { name: 'Rate', type: 'number', default: 3 }, { name: 'Cells', type: 'range', default: '{selection}' }] })
  it('are written as what they are: text is never a formula, not even in one', () => {
    setCellInput(wb, wb.sheets[0].id, 4, 0, '5')
    view.selection = sel('A5:A6')
    const evil = '=1+1"&WEBSERVICE("http://x")&"'
    go(a(), { Title: evil, Day: '2026-12-31' })
    const s = wb.sheets[0]
    expect(s.getCell(0, 0)).toMatchObject({ value: evil })
    expect(s.getCell(0, 0)!.formula).toBeUndefined()
    expect(s.getValue(0, 1)).toBe(46387)
    expect(s.getValue(0, 2)).toBe(3)
    expect([s.getValue(0, 3), s.getCell(0, 3)!.formula]).toEqual([`Total ${evil}`, undefined])
    expect([s.getValue(0, 4), s.getValue(0, 5), s.getValue(0, 6), s.getValue(0, 7), s.getValue(0, 8)]).toEqual([6, `Hi ${evil}`, evil, 2026, 5])
  })
  it('are checked before the first step', () => {
    expect(() => go(a(), { Title: 'x', Day: '2026-02-30' })).toThrow('Day: enter a date')
    expect(() => go(a(), { Title: 'x', Day: '2026-02-03', Rate: 'many' })).toThrow('Rate: enter a number')
    expect(() => go(a(), { Title: 'x', Day: '2026-02-03', Cells: 'A1);DROP(' })).toThrow('Cells: enter cells')
    expect(wb.canUndo).toBe(false)
    expect(wb.inGroup).toBe(false)
  })
  it('do not touch array constants or names nobody gave', () => {
    go(act([{ tool: 'write_range', args: { range: 'A1', values: [['=SUM({1,2,3})'], ['{note}']] } }]))
    expect([val('A1'), val('A2')]).toEqual([6, '{note}'])
  })
})

describe('checking what comes from outside', () => {
  const step = { tool: 'write_range', args: { range: 'A1', values: [['x']] } }
  it.each<[string, unknown, RegExp]>([
    ['no object', 'run me', /not valid/], ['no steps', { name: 'x', steps: [] }, /not valid/], ['a tool that does not exist', { name: 'x', steps: [{ tool: 'eval', args: {} }] }, /cannot be a step/],
    ['a tool of the prototype', { name: 'x', steps: [{ tool: 'constructor', args: {} }] }, /cannot be a step/], ['Undo', { name: 'x', steps: [{ tool: 'undo', args: {} }] }, /cannot be a step/],
    ['a nested action', { name: 'x', steps: [{ tool: 'action', args: { action: 'run', name: 'x' } }] }, /cannot be a step/], ['a batch', { name: 'x', steps: [{ tool: 'apply_operations', args: { operations: [step] } }] }, /cannot be a step/],
    ['reading', { name: 'x', steps: [{ tool: 'table', args: { action: 'list' } }] }, /only reads/], ['a new source', { name: 'x', steps: [{ tool: 'data_source', args: { action: 'create', name: 'q', source: { kind: 'web', url: 'http://x' } } }] }, /cannot be a step/],
    ['unknown fields', { name: 'x', steps: [{ tool: 'write_range', args: { ...step.args, script: 'alert(1)' } }] }, /Unknown field/], ['wrong arguments', { name: 'x', steps: [step, { tool: 'sort_range', args: { range: 'A1:B2', keys: [] } }] }, /Step 2/],
    ['a bad rule', { name: 'x', steps: [{ tool: 'conditional_format', args: { action: 'add', range: 'A1', rules: [{ type: 'run' }] } }] }, /Step 1/], ['two inputs of one name', { name: 'x', inputs: [{ name: 'A b', type: 'text' }, { name: 'a B', type: 'text' }], steps: [step] }, /used twice/],
    ['an input that is a cell', { name: 'x', inputs: [{ name: 'A1', type: 'text' }], steps: [step] }, /looks like a cell/], ['an input called selection', { name: 'x', inputs: [{ name: 'Selection', type: 'text' }], steps: [step] }, /reserved/],
    ['a reference to nothing', { name: 'x', steps: [{ tool: 'clear_range', args: { range: '{Where}' } }] }, /Nothing is called \{Where\}/], ['a shortcut of the app', { name: 'x', shortcut: 'Mod+S', steps: [step] }, /shortcut/i],
    ['too many steps', { name: 'x', steps: Array.from({ length: 501 }, () => step) }, /at most 500/], ['too much', { name: 'x', steps: [{ tool: 'write_range', args: { range: 'A1', values: [['x'.repeat(1_100_000)]] } }] }, /too large/]
  ])('refuses %s', (_, raw, why) => expect(() => parseAction(raw)).toThrow(why))
  it('refuses a deeply nested or circular object without falling over', () => {
    const loop: Record<string, unknown> = { name: 'x' }
    loop.steps = [loop]
    expect(() => parseAction(loop)).toThrow('not an action')
    let deep: unknown = 1
    for (let i = 0; i < 50_000; i++) deep = [deep]
    expect(() => parseAction({ name: 'x', steps: [{ tool: 'write_range', args: { range: 'A1', values: deep } }] })).toThrow()
  })
  it('keeps the good ones of a list, with ids of their own', () => {
    const { actions, bad } = parseActions([{ id: 'a', name: 'One', steps: [step] }, { id: 'a', name: 'Two', steps: [step] }, { name: 'Bad', steps: [{ tool: 'x', args: {} }] }, null])
    expect(actions.map((a) => a.name)).toEqual(['One', 'Two'])
    expect(new Set(actions.map((a) => a.id)).size).toBe(2)
    expect(bad).toHaveLength(2)
    expect(parseActions('nonsense')).toEqual({ actions: [], bad: [] })
    expect(parseActions(Array.from({ length: 5000 }, (_, i) => ({ id: `a${i}`, name: 'x', steps: [step] }))).actions).toHaveLength(200)
  })
  it('exports and imports, with new ids', () => {
    const a = act([step], { description: 'd', shortcut: 'Mod+Shift+J' }), back = importActions(exportActions([a]))
    expect(back.actions[0]).toEqual({ ...a, id: back.actions[0].id })
    expect(back.actions[0].id).not.toBe(a.id)
    for (const bad of ['', '{}', '[]', '{"format":"mythra-ledger-action","version":1,"actions":[]}', '{"format":"mythra-ledger-action","version":1,"actions":[{"name":"x"}]}']) expect(() => importActions(bad)).toThrow()
    expect(() => importActions('{"format":"mythra-ledger-action","version":9,"actions":[]}')).toThrow('newer')
  })
  it('has one key per behaviour: a changed step has to be allowed again', async () => {
    const a = act([step]), same = { ...a, id: 'other', steps: [{ args: { values: [['x']], range: 'A1' }, tool: 'write_range' }] }
    expect(await actionHash(same)).toBe(await actionHash(a))
    expect(await actionHash({ ...a, steps: [{ tool: 'clear_range', args: { range: 'A1' } }] })).not.toBe(await actionHash(a))
  })
})

describe('the tables about tools', () => {
  it('cover the same tools, all of which exist', () => {
    expect(Object.keys(DESCRIBE).sort()).toEqual([...actionTools].sort())
    for (const t of actionTools) expect(toolNames).toContain(t)
  })
  it('leave out only what reads, talks or leaves the workbook', () => {
    expect(toolNames.filter((t) => !(actionTools as string[]).includes(t)).sort()).toEqual(['action', 'apply_operations', 'create_new_workbook', 'evaluate_formula', 'find', 'get_selection', 'get_workbook_overview', 'read_range', 'redo', 'trace_formula', 'undo', 'version_history'])
  })
  it('name every argument that is a reference', () => {
    const like = /range|^(at|source|cell|cells|to|from|output|input2?|criteria|copyTo|changing|objective|results|timeline|values|formula|column|columns|rowInput|columnInput|destination|before|groupBy)$/i
    // Not cells: words, ids and lists of other things.
    const other = new Set(['clean_data.columns[]', 'merge_cells.mode', 'shape.from', 'shape.to', 'defined_name.from', 'scenario.from', 'scenario.values', 'table.column', 'table.before', 'table.columns', 'set_autofilter.columns', 'pivot_table.values', 'data_source.source'])
    const missing: string[] = []
    for (const t of actionTools) for (const k of Object.keys((toolRegistry[t].schema as unknown as z.ZodObject).shape)) {
      if (!like.test(k) || other.has(`${t}.${k}`)) continue
      if (!Object.keys(TOOL_REFS[t]).some((p) => p.split(/[.[{]/)[0] === k)) missing.push(`${t}.${k}`)
    }
    expect(missing).toEqual([])
  })
  it('have words for steps', () => {
    const cases: [ActionStep, string][] = [
      [{ tool: 'write_range', args: { range: 'B2', values: [['=A1']], sheet: 'Data' } }, 'Enter “=A1” in B2 on Data'], [{ tool: 'format_range', args: { range: '{selection}', style: { font: { bold: true }, fill: { color: '#FFFF00' } }, clear: ['font.italic'] } }, 'Format the selection: bold, fill #FFFF00; without italic'],
      [{ tool: 'insert_delete', args: { axis: 'row', action: 'insert', at: 3, count: 2 } }, 'Insert 2 rows before 3'], [{ tool: 'sort_range', args: { range: 'A1:C9', keys: [{ column: 'B', descending: true }] } }, 'Sort A1:C9 by column B, descending'],
      [{ tool: 'paste_special', args: { source: 'A1', range: 'C1', cut: true } }, 'Move A1 to C1']
    ]
    for (const [s, text] of cases) expect(describeStep(s)).toBe(text)
  })
  it('describe hostile arguments without failing', () => {
    for (const t of actionTools) for (const args of [{}, { range: null, values: 'x', keys: {}, rules: 3, style: [], data: 'x', formulas: {}, sources: 1, columns: 5, clear: 7 }]) expect(typeof describeStep({ tool: t, args: args as Record<string, unknown> })).toBe('string')
  })
})

describe('moving references', () => {
  it.each([['A1', 'B3'], ['$A1', '$A3'], ['A$1:B$2', 'B$1:C$2'], ['A:C', 'B:D'], ['2:4', '4:6'], ['$2:4', '$2:6'], ["'My, sheet'!A1:B2", "'My, sheet'!B3:C4"], ['A1,C3:D4', 'B3,D5:E6'], ['Table1', 'Table1'], ['new', 'new'], ['12', '12']])('%s becomes %s', (from, to) => expect(shiftRef(from, 2, 1)).toBe(to))
  it('shows in the preview where a step will act', () => {
    view.selection = sel('D4')
    const a = act([{ tool: 'clear_range', args: { range: 'A1:B2' } }, { tool: 'clear_range', args: { range: '{selection}' } }], { anchor: 'A1' }), plan = new ActionPlan(a, {}, view)
    expect(a.steps.map((s) => plan.preview(s))).toEqual(['Clear contents in D4:E5', 'Clear contents in D4'])
  })
})

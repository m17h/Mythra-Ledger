/** Recording what the user does, and running it. Also runs with the document host on. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { actionMacro, describeStep, parseAction, type InputValues, type SavedAction } from '@core/actions'
import * as core from '@core/commands'
import * as objects from '@core/commands/objects'
import { formatAddress, parseAddress, parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { registerActions } from '../commands/actions'
import { registerFeatureActions } from '../commands/featureActions'
import { registerAuditActions } from '../audit/auditActions'
import { registerChartActions } from '../charts/chartActions'
import { run } from '../commands/registry'
import { selectRange } from '../commands/nav'
import { docCall, docOp, docQuery } from '../host/route'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { performAction } from './run'
import { dropRecording, setRelative, startRecording, stopRecording, useRecorder, type Recorded } from './record'

registerActions()
registerFeatureActions()
registerAuditActions()
registerChartActions()
const R = (s: string) => parseRange(s)!, A = (s: string) => parseAddress(s)!
const doc = () => useDoc.getState(), id = () => doc().activeSheetId
function fresh(rows: (string | number | null)[][] = [[]]): string {
  const wb = new Workbook()
  if (rows[0].length) core.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, rows)
  useUi.setState({ editing: null, dialog: null, clip: null, lastPaste: null })
  doc().setWorkbook(wb)
  return id()
}
const value = (a: string, sheetId = id()) => { const { row, col } = A(a); return doc().workbook.getSheet(sheetId)!.getValue(row, col) }
const style = (a: string) => { const { row, col } = A(a), wb = doc().workbook; return wb.styles.get(wb.getSheet(id())!.styleIdAt(row, col)) }
const tick = () => new Promise((r) => setTimeout(r, 0))
const type = async (a: string, v: string) => { const { row, col } = A(a); await docCall(doc().workbook, 'cmd', 'setCellInput', core.setCellInput, [id(), row, col, v]); await tick() }
const cmd = async (name: string, arg?: unknown) => { run(name, arg); await tick(); await tick() }
const words = (r: Recorded | null) => r!.steps.map(describeStep)
const play = async (steps: SavedAction, values: InputValues = {}) => { const r = await performAction(steps, values, 'user'); await tick(); return r }
const undo = () => run('edit.undo'), redo = () => run('edit.redo')
const act = (r: Recorded | null, name = 'Recorded'): SavedAction => parseAction({ name, steps: r!.steps, ...(r!.anchor ? { anchor: r!.anchor } : {}) })
vi.stubGlobal('document', { querySelector: () => null })
afterEach(() => { dropRecording(); setRelative(false); useUi.setState({ dialog: null }) })

describe('recording', () => {
  it('keeps formatting of the selection for whatever is selected later', async () => {
    fresh([['a', 'b'], [1, 2]])
    selectRange(R('A1:B1'))
    startRecording()
    await cmd('format.bold')
    await cmd('format.fillColor', '#FFFF00')
    const r = await stopRecording()
    expect(r!.cannot).toEqual([])
    expect(r!.steps.map((s) => [s.tool, s.args.range])).toEqual([['format_range', '{selection}'], ['format_range', '{selection}']])
    selectRange(R('A2:B2'))
    await play(act(r))
    expect(style('B2')).toMatchObject({ font: { bold: true }, fill: { color: '#FFFF00' } })
    undo()
    await tick()
    expect(style('B2').font?.bold).toBeFalsy()
    expect(style('A1').font?.bold).toBe(true)
  })

  it('joins what is typed below each other, absolute by default', async () => {
    fresh()
    startRecording()
    await type('B2', 'x'); await type('B3', '2'); await type('B4', '=B3*2')
    selectRange(R('B5'))
    const r = await stopRecording()
    expect(r!.steps[0]).toMatchObject({ tool: 'write_range', args: { range: 'B2:B4', values: [['x'], ['2'], ['=B3*2']] }, fixed: true })
    fresh()
    selectRange(R('F9'))
    await play(act(r))
    expect([value('B2'), value('B3'), value('B4')]).toEqual(['x', 2, 4])
    expect(formatAddress(doc().selection.active)).toBe('B5')
  })

  it('moves with the active cell when references are relative', async () => {
    fresh()
    selectRange(R('B2'))
    setRelative(true)
    startRecording()
    await type('B2', '3')
    selectRange(R('C2'))
    await type('C2', '=B2*2')
    const r = await stopRecording()
    expect(r!.anchor).toBe('B2')
    fresh()
    selectRange(R('E10'))
    await play(act(r))
    expect([value('E10'), value('F10')]).toEqual([3, 6])
    expect(formatAddress(doc().selection.active)).toBe('F10')
  })

  it('takes back what is undone, and brings back what is redone', async () => {
    fresh([[1]])
    startRecording()
    await type('A2', '2')
    await type('C1', '3')
    undo()
    await tick()
    expect(useRecorder.getState().count).toBe(1)
    redo()
    await tick()
    expect(useRecorder.getState().count).toBe(2)
    undo()
    await tick()
    expect((await stopRecording())!.steps.map((s) => s.args.range)).toEqual(['A2'])
  })

  it('says what cannot be recorded', async () => {
    fresh([[1]])
    startRecording()
    await docCall(doc().workbook, 'cmd', 'protectSheet', core.protectSheet as never, [id()])
    await tick()
    const { slots } = useRecorder.getState()
    expect(slots.map((s) => s.cannot).join()).toMatch(/password/)
    const r = await stopRecording()
    expect(r).toMatchObject({ steps: [], cannot: [expect.stringMatching(/protection/)] })
  })

  it('says it when something before the recording is undone', async () => {
    fresh()
    await type('A1', '1')
    startRecording()
    undo()
    await tick()
    expect((await stopRecording())!.cannot).toEqual(['undoing what was done before the recording'])
  })

  it('names sheets, tables and charts it made', async () => {
    fresh([['n', 'v'], ['a', 1], ['b', 2]])
    startRecording()
    await docOp('createTable', { range: R('A1:B3'), headers: true })
    await tick()
    const t = doc().workbook.getSheet(id())!.props.tables[0]
    await docCall(doc().workbook, 'cmd', 'setTableOptions', core.setTableOptions as never, [t.id, { totalsRow: true }])
    await tick()
    await cmd('insert.sheet')
    await type('A1', 'on the new sheet')
    const r = await stopRecording()
    expect(r!.cannot).toEqual([])
    expect(r!.steps[0].as).toBeTruthy()
    expect(r!.steps[1].args.table).toBe(`{${r!.steps[0].as}}`)
    const made = r!.steps.find((s) => s.tool === 'sheet_operation')!
    expect(r!.steps.find((s) => s.tool === 'write_range')!.args.sheet).toBe(`{${made.as}}`)
    // On another workbook, whose names are taken already.
    fresh([['n', 'v'], ['a', 1], ['b', 2]])
    const home = id()
    await docOp('addSheet', {})
    doc().setActiveSheet(home)
    await play(act(r))
    expect(doc().workbook.sheets).toHaveLength(3)
    expect(doc().workbook.getSheet(home)!.props.tables[0]).toMatchObject({ totalsRow: true })
    expect(value('A1')).toBe('on the new sheet')
    undo()
    await tick()
    expect(doc().workbook.sheets).toHaveLength(2)
    expect(doc().workbook.getSheet(home)!.props.tables).toHaveLength(0)
  })

  it('records sorting, borders, rows, page setup and paste', async () => {
    fresh([['n', 'v'], ['b', 2], ['a', 1]])
    selectRange(R('B2'))
    startRecording()
    await cmd('data.sortAsc')
    await cmd('insert.rowsAbove')
    await cmd('layout.orientation', 'landscape')
    const r = await stopRecording()
    expect(r!.cannot).toEqual([])
    expect(r!.steps.map((s) => s.tool)).toEqual(expect.arrayContaining(['sort_range', 'insert_delete', 'page_setup']))
    expect(words(r).every((w) => w.length > 5)).toBe(true)
  })

  it('records objects by the name they get, rules, validation and filters', async () => {
    fresh([['n', 'v'], ['b', 2], ['a', 1], ['a', 3]])
    const wb = () => doc().workbook, s = () => wb().getSheet(id())!.props
    const box = { x: 100, y: 40, w: 80, h: 30 }
    selectRange(R('B2:B4'))
    startRecording()
    await docCall(wb(), 'objects', 'addShape', objects.addShape as never, [id(), { kind: 'shape', name: 'Rectangle 1', geom: { preset: 'rect' } }, box]); await tick()
    await docCall(wb(), 'objects', 'updateObjects', objects.updateObjects as never, [id(), [{ id: s().shapes![0].id, place: { x: 10, y: 10 }, set: { fill: { color: '#FF0000' } } }]]); await tick()
    await docCall(wb(), 'cmd', 'setSheetProps', core.setSheetProps as never, [id(), { dataValidations: [{ id: 'v1', ranges: [R('B2:B4')], type: 'whole', operator: 'greaterThan', formulas: ['0'] }] }]); await tick()
    await cmd('data.filterBySelected', 'value')
    await cmd('insert.chartSheet')
    const r = await stopRecording()
    expect(r!.cannot).toEqual([])
    expect(r!.steps.map((x) => x.tool)).toEqual(['shape', 'shape', 'data_validation', 'set_autofilter', 'chart'])
    expect(r!.steps[1].args.id).toBe(`{${r!.steps[0].as}}`)
    fresh([['n', 'v'], ['b', 2], ['a', 1], ['a', 3]])
    selectRange(R('B2:B4'))
    const home = id()
    await play(act(r))
    const p = wb().getSheet(home)!.props
    expect(p.shapes).toHaveLength(1)
    expect(p.shapes![0].fill).toMatchObject({ color: '#FF0000' })
    expect(p.dataValidations[0].ranges).toEqual([R('B2:B4')])
    expect(p.autoFilter).toBeTruthy()
    expect(wb().sheets.filter((x) => x.props.chartSheet)).toHaveLength(1)
    await cmd('edit.undo')
    expect(wb().sheets).toHaveLength(1)
    expect(wb().getSheet(home)!.props.shapes ?? []).toHaveLength(0)
  })

  it('stops with the workbook', async () => {
    fresh()
    startRecording()
    fresh()
    expect(useRecorder.getState().on).toBe(false)
  })

  it('leaves out what is over the limit, and says so', async () => {
    fresh()
    startRecording()
    useRecorder.setState({ count: 500 })
    const { row, col } = A('A1')
    void docCall(doc().workbook, 'cmd', 'setCellInput', core.setCellInput, [id(), row, col, '1'])
    await tick(); await tick()
    expect((await stopRecording())!.cannot).toEqual(['anything after 500 steps'])
  })
})

describe('running', () => {
  const action = (steps: unknown[], more: object = {}): SavedAction => parseAction({ name: 'Try', steps, ...more })
  it('takes everything back when a step fails, and says which', async () => {
    fresh([[1]])
    await expect((async () => play(action([
      { tool: 'write_range', args: { range: 'A1', values: [['gone']] } }, { tool: 'sheet_operation', args: { action: 'add', name: 'Extra' } }, { tool: 'write_range', args: { sheet: 'Missing', range: 'A1', values: [[1]] } }
    ])))()).rejects.toThrow(/Step 3/)
    await tick()
    expect(value('A1')).toBe(1)
    expect(doc().workbook.sheets).toHaveLength(1)
    await type('A2', '5')
    undo()
    await tick()
    expect(value('A2')).toBeNull()
    expect(value('A1')).toBe(1)
  })
  it('cancels, and does nothing when nothing runs', async () => {
    fresh([[1]])
    await docOp('actionStart', { action: action([{ tool: 'write_range', args: { range: 'A1', values: [[2]] } }, { tool: 'data_source', args: { action: 'refresh' } }]), values: {}, origin: 'user', author: 'Ada' })
    await docOp('actionCancel')
    await docOp('actionCancel')
    await tick()
    expect(value('A1')).toBe(1)
  })
  it('shows what it would do', async () => {
    fresh([[1]])
    selectRange(R('A1:B2'))
    const a = action([{ tool: 'clear_range', args: { range: '{selection}' } }, { tool: 'write_range', args: { range: '{Where}', values: [['{What}']] } }], { inputs: [{ name: 'Where', type: 'range' }, { name: 'What', type: 'text' }] })
    const p = await docQuery<string[]>('actionPreview', { action: a, values: { Where: 'C3', What: 'hi' } })
    expect(p[0]).toMatch(/A1:B2/)
    expect(p[1]).toMatch(/C3/)
    expect(value('A1')).toBe(1)
  })
  it('refuses what the checks refuse, also there', async () => {
    fresh([[1]])
    const start = async (a: unknown) => docOp('actionStart', { action: a, values: {}, origin: 'user', author: 'x' })
    await expect((async () => start({ name: 'x', id: '1', steps: [{ tool: 'run_javascript', args: {} }] }))()).rejects.toThrow()
    await expect((async () => start({ name: 'x', id: '1', steps: Array.from({ length: 501 }, () => ({ tool: 'recalculate', args: {} })) }))()).rejects.toThrow(/500/)
    expect(actionMacro('a-b')).toBe('[0]!MythraAction_a_b')
  })
})

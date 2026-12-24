/** What-If, Solver, forecast and analysis commands as the dialogs call them. Also runs with the document host on. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import * as core from '@core/commands'
import { parseAddress, parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { registerActions } from '../commands/actions'
import { isEnabled, run } from '../commands/registry'
import { selectRange } from '../commands/nav'
import { cellMenu } from '../menus/menus'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { hostFor } from '../host/current'
import { call, refText } from './parts'
import { closeQuick, lookAt, openQuickAnalysis, stopLook, useQuick } from './QuickAnalysis'
import { registerWhatIfActions } from './whatifActions'

registerActions()
registerWhatIfActions()

const R = (s: string) => parseRange(s)!, A = (s: string) => parseAddress(s)!
const doc = () => useDoc.getState()
function fresh(rows: (string | number | null)[][]): string {
  const wb = new Workbook()
  core.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, rows)
  useUi.setState({ editing: null, dialog: null, clip: null, lastPaste: null })
  doc().setWorkbook(wb)
  return doc().activeSheetId
}
const value = (a: string, sheetId = doc().activeSheetId) => { const { row, col } = A(a); return doc().workbook.getSheet(sheetId)!.getValue(row, col) }
vi.stubGlobal('document', { querySelector: () => null })
afterEach(() => { closeQuick(); useUi.setState({ dialog: null }) })

describe('commands', () => {
  it('open their dialogs, not while a cell is edited', () => {
    fresh([[1]])
    for (const [id, type] of [['data.dataTable', 'dataTable'], ['data.scenarios', 'scenarios'], ['data.solver', 'solver'], ['data.forecastSheet', 'forecastSheet'], ['data.consolidate', 'consolidate'], ['data.analysis', 'dataAnalysis']]) {
      run(id)
      expect(useUi.getState().dialog?.type).toBe(type)
      useUi.setState({ dialog: null })
    }
    useUi.setState({ editing: { sheetId: doc().activeSheetId } as never })
    expect(isEnabled('data.solver')).toBe(false)
    useUi.setState({ editing: null })
  })

  it('names other sheets in references', () => {
    const wb = new Workbook()
    core.addSheet(wb, 'My data')
    const other = wb.sheets[1].id
    doc().setWorkbook(wb)
    const home = wb.sheets[0].id
    expect(refText(R('A1:B2'), home, home)).toBe('$A$1:$B$2')
    expect(refText(R('A1:B2'), other, home)).toBe("'My data'!$A$1:$B$2")
  })
})

describe('through the document', () => {
  it('data tables and scenarios, with undo', async () => {
    const id = fresh([[2, null, null, '=A2'], ['=A1*10', null, 3], [null, null, 4]])
    await call('dataTableFromText', core.dataTableFromText, [id, R('C1:D3'), '', 'A1'])
    expect([value('D2'), value('D3')]).toEqual([30, 40])
    await call('saveScenario', core.saveScenario, [id, null, { name: 'Five', cells: 'A1', values: ['5'] }])
    expect(doc().workbook.getSheet(id)!.props.scenarios?.[0].name).toBe('Five')
    await call('showScenario', core.showScenario, [id, 'Five'])
    expect(value('A2')).toBe(50)
    doc().workbook.undo(); doc().workbook.undo(); doc().workbook.undo()
    await call('cancelSolver', core.cancelSolver, [], true)
    expect([value('A2'), value('D2')]).toEqual([20, null])
    await expect(call('dataTableFromText', core.dataTableFromText, [id, R('C1:D3'), '', ''])).rejects.toThrow(core.BAD_INPUT_CELL)
  })

  it('solver in slices, stop, keep', async () => {
    const id = fresh([[0], [0], ['=5*A1+4*A2'], ['=6*A1+4*A2'], ['=A1+2*A2']]), e = core.emptyModel()
    const model: core.SolverModel = { ...e, objective: 'A3', changing: 'A1:A2', constraints: [{ lhs: 'A4', kind: 1, rhs: '24' }, { lhs: 'A5', kind: 1, rhs: '6' }], options: { ...e.options, engine: 'lp' } }
    await call('setSolverModel', core.setSolverModel, [id, model])
    let s = await call('startSolver', core.startSolver, [id, model], true)
    while (!s.done) s = await call('stepSolver', core.stepSolver, [5], true)
    expect(s.message).toMatch(/found a solution/)
    expect(value('A3')).toBe(0)
    const sheets = await call('finishSolver', core.finishSolver, [{ keep: true, reports: ['answer'] }])
    expect(value('A3', id)).toBeCloseTo(21)
    expect(doc().workbook.getSheet(sheets[0])!.name).toBe('Answer Report 1')
    expect(core.solverModel(doc().workbook, id)?.changing).toBe('$A$1:$A$2')
    doc().workbook.undo()
    expect(doc().workbook.sheets).toHaveLength(1)
    await expect(call('stepSolver', core.stepSolver, [5], true)).rejects.toThrow(/not running/)
  })

  it('forecast sheet, consolidate, analysis tools', async () => {
    const id = fresh([['T', 'V'], ...Array.from({ length: 12 }, (_, i) => [i + 1, 5 + 2 * i])])
    const f = await call('forecastSetup', core.forecastSetup, [id, R('A3')], true)
    expect(f).toMatchObject({ last: 12, end: 16 })
    expect((await call('forecastPreview', core.forecastPreview, [id, { timeline: f.timeline, values: f.values }], true)).times).toHaveLength(16)
    const s = await call('createForecastSheet', core.createForecastSheet, [id, { timeline: f.timeline, values: f.values }])
    expect(doc().workbook.getSheet(s)!.props.charts).toHaveLength(1)
    expect(value('C14', s)).toBeCloseTo(29, 3)
    const out = await call('runAnalysis', core.runAnalysis, [id, { tool: 'descriptive', input: 'B1:B13', labels: true, summary: true }])
    expect([value('A1', out.sheetId), value('B3', out.sheetId)]).toEqual(['V', 16])
    const e = await call('runAnalysis', core.runAnalysis, [id, { tool: 'histogram', input: 'B2:B13', output: 'A1' }]).catch((x: unknown) => x)
    expect(core.isOutputInUse(e)).toBe(true)
    await call('consolidate', core.consolidate, [id, A('F1'), { fn: 'max', refs: ['A2:B7', 'A8:B13'] }])
    expect([value('F1', id), value('G6', id)]).toEqual([7, 27])
  })

  it.runIf(process.env.CELLAR_DOCHOST === '1')('Claude solves on the host, one undo step', async () => {
    fresh([[2, '=A1^2'], [null, null]])
    const host = hostFor(doc().workbook)!
    expect((await host.tool('goal_seek', { cell: 'B1', target: 49, changing: 'A1', maxChange: 1e-9 }, true)).value).toMatchObject({ found: true })
    expect(value('A1')).toBeCloseTo(7)
    expect((await host.tool('solver', { objective: 'B1', sense: 'value', target: 81, changing: 'A1' }, true)).value).toMatchObject({ feasible: true })
    expect(value('A1')).toBeCloseTo(9)
    doc().workbook.undo()
    await call('cancelSolver', core.cancelSolver, [], true)
    expect(value('A1')).toBeCloseTo(7)
    doc().workbook.undo()
    await call('cancelSolver', core.cancelSolver, [], true)
    expect(value('A1')).toBe(2)
  })

  it('quick analysis takes the data around a cell', async () => {
    const id = fresh([['Item', 'Q1'], ['a', 1], ['b', 2]])
    selectRange(R('A1'), A('A1'), false)
    expect(cellMenu().some((m) => m.label === 'Quick Analysis')).toBe(false)
    await openQuickAnalysis()
    expect(useQuick.getState().open).toMatchObject({ sheetId: id, range: R('A1:B3'), info: { numeric: true } })
    expect(doc().selection.ranges).toEqual([R('A1:B3')])
    expect(cellMenu().some((m) => m.label === 'Quick Analysis')).toBe(true)
    await call('quickTotals', core.quickTotals, [id, R('A1:B3'), 'sum', 'below'])
    expect(value('B4')).toBe(3)
    closeQuick()
    fresh([[null]])
    await openQuickAnalysis()
    expect(useUi.getState().dialog).toMatchObject({ type: 'message' })
  })

  it('shows a choice for a look: no undo step, still saved, gone when the panel closes', async () => {
    const id = fresh([['Name', 'Units'], ['a', 1], ['b', 2]])
    doc().setSelection({ active: A('A1'), ranges: [R('A1:B3')] })
    await openQuickAnalysis()
    const target = useQuick.getState().open!, before = doc().workbook.undoLabel, { lastChange, dirty } = doc()
    lookAt(target, { show: 'totals', kind: 'sum', where: 'below' })
    await vi.waitFor(() => expect(value('B4', id)).toBe(3))
    expect([doc().workbook.undoLabel, doc().dirty, doc().lastChange]).toEqual([before, dirty, lastChange])
    lookAt(target, { show: 'format', kind: 'dataBar' })
    await vi.waitFor(() => expect(doc().workbook.getSheet(id)!.props.conditionalFormats).toHaveLength(1))
    expect(value('B4', id)).toBeNull()
    closeQuick()
    await vi.waitFor(() => expect(doc().workbook.getSheet(id)!.props.conditionalFormats).toHaveLength(0))
    stopLook()
    expect([doc().workbook.undoLabel, doc().dirty]).toEqual([before, dirty])
  })
})

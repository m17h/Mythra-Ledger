/** Recording slicers, panes, custom views, and in a region that writes numbers differently. Also runs with the document host on. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { describeStep, parseAction, type SavedAction } from '@core/actions'
import * as core from '@core/commands'
import { regionOf, setUserRegion, US } from '@core/locale/region'
import { parseAddress, parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { registerActions } from '../commands/actions'
import { selectRange } from '../commands/nav'
import { run } from '../commands/registry'
import { cmd as hosted, fillCmd, filterCmd, findCmd } from '../host/cmd'
import { docCall, docOp } from '../host/route'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { keepView, removeView, showView } from '../windows/customViews'
import { performAction } from './run'
import { dropRecording, startRecording, stopRecording, useRecorder, type Recorded } from './record'

registerActions()
const day = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569
const R = (s: string) => parseRange(s)!, A = (s: string) => parseAddress(s)!
const doc = () => useDoc.getState(), id = () => doc().activeSheetId, sheet = () => doc().workbook.getSheet(id())!
const tick = async () => { for (let i = 0; i < 3; i++) await new Promise((r) => setTimeout(r, 0)) }
const cell = (a: string) => { const { row, col } = A(a), s = sheet(); return [s.getValue(row, col), doc().workbook.styles.get(s.styleIdAt(row, col)).numberFormat] }
const call = async <T>(name: string, ...args: unknown[]): Promise<T> => { const r = await docCall(doc().workbook, 'cmd', name, (core as unknown as Record<string, (wb: Workbook, ...a: never[]) => T>)[name], args); await tick(); return r }
const type = (a: string, v: string) => call('setCellInput', id(), A(a).row, A(a).col, v)
const act = (r: Recorded | null): SavedAction => { expect(r!.cannot).toEqual([]); return parseAction({ name: 'Recorded', steps: r!.steps, ...(r!.anchor ? { anchor: r!.anchor } : {}) }) }
const play = async (a: SavedAction) => { await performAction(a, {}, 'user'); await tick() }
const ROWS = [['Region', 'Product', 'Date', 'Sales'], ['East', 'Apple', day(2023, 1, 5), 10], ['West', 'Apple', day(2023, 2, 7), 20], ['East', 'Pear', day(2023, 5, 1), 5], ['West', 'Fig', day(2024, 11, 2), 15], ['North', 'Fig', day(2024, 1, 9), 7]]
function fresh(make?: (wb: Workbook, sheet: string) => void): void {
  const wb = new Workbook(), s = wb.sheets[0].id
  core.setRangeInputs(wb, s, { row: 0, col: 0 }, ROWS)
  core.formatRange(wb, s, R('C2:C6'), { numberFormat: 'm/d/yyyy' })
  make?.(wb, s)
  useUi.setState({ editing: null, dialog: null, clip: null, lastPaste: null, scroll: {}, panes: {} })
  doc().setWorkbook(wb)
}
const german = async (run: () => Promise<void>) => { setUserRegion(regionOf('de-DE')); try { await run() } finally { setUserRegion(US) } }
const words = (r: Recorded | null) => r!.steps.map(describeStep)
vi.stubGlobal('document', { querySelector: () => null, querySelectorAll: () => [] })
afterEach(() => { dropRecording(); setUserRegion(US); useUi.setState({ dialog: null }) })

describe('slicers', () => {
  const table = (wb: Workbook, s: string) => { core.createTable(wb, s, R('A1:D6'), { headers: true }) }
  it('are inserted, set and used again on a fresh copy', async () => {
    fresh(table)
    startRecording()
    const t = sheet().props.tables[0], [a, b] = await call<string[]>('insertSlicers', id(), { target: { table: t.id }, fields: ['Region', 'Product'] })
    hosted.setSlicerView(doc().workbook, id(), [a, b], { columns: 2, style: 'SlicerStyleDark1' })
    await tick()
    hosted.setSlicerSettings(doc().workbook, id(), a, { descending: true, noData: undefined, customLists: undefined }, { objectName: 'Where', caption: 'Regions', header: undefined })
    await tick()
    hosted.setButtonWidth(doc().workbook, id(), [b], 70)
    await tick()
    await call('pickSlicer', id(), a, { items: ['West', 'East'] }, {})
    await call('pickSlicer', id(), a, { items: ['East'], toggle: true }, {})
    const hidden = [...sheet().hiddenRows].sort(), r = await stopRecording(), steps = act(r)
    expect(words(r).slice(0, 2)).toEqual(['Slicer for “Region” of Table1', 'Slicer for “Product” of Table1'])
    expect(r!.steps.map((s) => s.as)).toEqual(['Slicer 1', 'Slicer 2', ...Array(r!.steps.length - 2).fill(undefined)])
    expect(r!.steps[3].args).toEqual({ action: 'update', id: '{Slicer 1}', data: { name: 'Where', slicer: { caption: 'Regions', descending: true } } })
    fresh(table)
    await play(steps)
    const shapes = sheet().props.shapes!
    expect(shapes.map((x) => x.name)).toEqual(['Where', 'Product'])
    expect(shapes[0].slicer).toMatchObject({ columns: 2, style: 'SlicerStyleDark1', caption: 'Regions' })
    expect([...sheet().hiddenRows].sort()).toEqual(hidden)
    expect(hidden).toEqual([1, 3, 5])
    run('edit.undo')
    await tick()
    expect(sheet().props.shapes ?? []).toEqual([])
  })
  it('of PivotTables: connections and timelines', async () => {
    const pivots = (wb: Workbook, s: string) => { for (const [i, name] of ['P1', 'P2'].entries()) core.createPivot(wb, { source: { sheetId: s, range: R('A1:D6') }, sheetId: s, location: { row: 0, col: 6 + i * 6 }, name, rows: [{ field: i ? 'Product' : 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] } as core.CreatePivotInput) }
    const total = (i: number) => { const e = sheet().props.pivots![i].output!.end; return sheet().getValue(e.row, e.col) }
    fresh(pivots)
    startRecording()
    const p = sheet().props.pivots!, [line] = await call<string[]>('insertSlicers', id(), { target: { pivot: p[0].id }, fields: ['Date'], timeline: true })
    const cache = doc().workbook.props.slicers![0].id
    await call('connectPivot', p[1].id, [cache], { force: false })
    hosted.showTimeline(doc().workbook, id(), line, { level: 'quarters' })
    await tick()
    hosted.showTimeline(doc().workbook, id(), line, { level: 'quarters', scroll: 45000 })
    await tick()
    await call('pickSlicer', id(), line, { from: day(2023, 1, 1), to: day(2023, 12, 31) }, {})
    expect([total(0), total(1)]).toEqual([35, 35])
    const r = await stopRecording(), steps = act(r)
    expect(r!.steps.slice(1).map((s) => (s.args.data as { slicer: object }).slicer)).toEqual([{ connect: ['P1', 'P2'] }, { level: 'quarters' }, { from: '2023-01-01', to: '2023-12-31' }])
    fresh(pivots)
    await play(steps)
    expect([total(0), total(1)]).toEqual([35, 35])
    expect(sheet().props.shapes![0].slicer).toMatchObject({ level: 'quarters' })
  })
})

describe('how sheets are shown', () => {
  it('keeps zoom, headings and panes, which Undo does not take back', async () => {
    fresh()
    startRecording()
    await type('A8', 'x')
    hosted.setSheetView(doc().workbook, id(), { zoom: 1.5 })
    hosted.setSheetView(doc().workbook, id(), { showGridlines: false })
    await tick()
    const view = { zoom: 1.5, showHeaders: true }, split = core.splitAfter(sheet(), { rows: 4, cols: 2, to: { row: 4, col: 2 } }, view)!
    hosted.setSheetView(doc().workbook, id(), { split })
    await tick()
    run('edit.undo')
    await tick()
    expect(useRecorder.getState().count).toBe(3)
    const r = await stopRecording()
    expect(words(r)).toEqual(['Zoom to 150%', 'Hide gridlines', 'Split the window after 4 rows and 2 columns'])
    fresh()
    await play(act(r))
    expect(sheet().props).toMatchObject({ zoom: 1.5, showGridlines: false, split })
    fresh()
    hosted.setSheetView(doc().workbook, id(), { freeze: { rows: 1, cols: 0 } })
    await tick()
    startRecording()
    hosted.setSheetView(doc().workbook, id(), { freeze: undefined })
    await tick()
    expect(words(await stopRecording())).toEqual(['Unfreeze panes'])
  })
  it('keeps the view of a sheet with its zoom, next to outline symbols', async () => {
    fresh()
    startRecording()
    hosted.setSheetView(doc().workbook, id(), core.viewModePatch(sheet().props, 'pageBreakPreview'))
    await tick()
    hosted.setSheetView(doc().workbook, id(), { hideOutline: true })
    await tick()
    hosted.setSheetView(doc().workbook, id(), core.viewModePatch(sheet().props, undefined))
    await tick()
    hosted.setSheetView(doc().workbook, id(), core.viewModePatch(sheet().props, 'pageLayout'))
    await tick()
    const r = await stopRecording(), look = () => { const { view, zoom, viewZooms, hideOutline } = sheet().props; return { view, zoom, viewZooms, hideOutline } }, seen = look()
    expect(seen).toMatchObject({ view: 'pageLayout', hideOutline: true, viewZooms: { pageBreakPreview: 0.6 } })
    expect(words(r)).toEqual([expect.stringContaining('Show as Page Break Preview'), 'Hide outline symbols', expect.stringContaining('Show as Normal view'), expect.stringContaining('Show as Page Layout')])
    fresh()
    await play(act(r))
    expect(look()).toEqual(seen)
  })
  it('keeps cells that were inserted and deleted, with those that moved', async () => {
    fresh()
    selectRange(R('B2:B3'))
    startRecording()
    await call('insertCells', id(), R('B2:B3'), 'down')
    await call('deleteCells', id(), R('A5'), 'left')
    const r = await stopRecording(), look = () => ['A5', 'B2', 'B3', 'B4', 'B5', 'B8', 'C5'].map((a) => cell(a)[0]), seen = look()
    expect(seen.slice(1, 4)).toEqual([null, null, 'Apple'])
    expect(words(r)).toEqual(['Insert cells at {selection} and move the others down', 'Delete the cells A5 and move the others left'])
    fresh()
    selectRange(R('B2:B3'))
    await play(act(r))
    expect(look()).toEqual(seen)
  })
  it('keeps outline symbols, deleted items of slicers and merged labels of PivotTables, and says nothing of saving', async () => {
    const make = (wb: Workbook, s: string) => {
      core.createPivot(wb, { source: { sheetId: s, range: R('A1:D6') }, sheetId: s, location: { row: 0, col: 6 }, name: 'P1', rows: [{ field: 'Region' }, { field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }], layout: 'tabular' } as core.CreatePivotInput)
      core.insertSlicers(wb, s, { target: { pivot: wb.sheets[0].props.pivots![0].id }, fields: ['Region'] })
    }
    fresh(make)
    startRecording()
    hosted.setSheetView(doc().workbook, id(), { hideOutline: true })
    await tick()
    hosted.setSlicerSettings(doc().workbook, id(), sheet().props.shapes![0].id, { showDeleted: false }, {})
    await tick()
    const p = sheet().props.pivots![0]
    await call('editPivot', id(), p.id, [{ op: 'set', patch: { options: { ...p.options, mergeLabels: true } } }], {})
    hosted.setBookWindows(doc().workbook, [{ sheet: id(), sheets: {} }])
    await docOp('fitNumbers', { sheetId: id(), ranges: [R('A1:D6')] })
    await tick()
    const r = await stopRecording(), look = () => [sheet().props.hideOutline, doc().workbook.props.slicers![0].showDeleted, sheet().props.pivots![0].options?.mergeLabels], seen = look()
    expect(seen).toEqual([true, false, true])
    expect(r!.steps).toHaveLength(3)
    fresh(make)
    await play(act(r))
    expect(look()).toEqual(seen)
  })
  it('says that pictures cannot be put into cells by an action', async () => {
    fresh()
    startRecording()
    const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
    await call('placeInCell', id(), A('F1'), { src: png })
    await call('placeOverCells', id(), [R('F1')])
    const r = await stopRecording()
    expect(r!.steps).toEqual([])
    expect(r!.cannot.join()).toMatch(/pictures into cells.*pictures above the cells/)
  })
  it('keeps custom views, each as one step', async () => {
    fresh()
    startRecording()
    await call('setHidden', id(), 'col', 1, 1, true)
    await keepView('Short', true, true)
    await tick()
    await call('setHidden', id(), 'col', 1, 1, false)
    hosted.setSheetView(doc().workbook, id(), { zoom: 2 })
    await tick()
    await showView(doc().workbook.props.customViews![0].id)
    await tick()
    const r = await stopRecording(), steps = act(r)
    expect(words(r)).toEqual(['Hide column B', 'Keep how the workbook is shown as the view “Short”', 'Show column B', 'Zoom to 200%', 'Show the view “Short”'])
    fresh()
    await play(steps)
    expect(sheet().props.zoom).toBe(1)
    expect(sheet().hiddenCols.has(1)).toBe(true)
    startRecording()
    await removeView(doc().workbook.props.customViews![0].id)
    await tick()
    expect(words(await stopRecording())).toEqual(['Delete the view “Short”'])
  })
})

describe('recorded in Germany, run in the US', () => {
  const both = async (did: () => Promise<unknown>, look: () => unknown, make?: (wb: Workbook, s: string) => void) => {
    let steps!: SavedAction, seen: unknown
    await german(async () => {
      fresh(make)
      startRecording()
      await did()
      await tick()
      steps = act(await stopRecording())
      seen = look()
      // Again where it was recorded, and then elsewhere.
      fresh(make)
      await play(steps)
      expect(look()).toEqual(seen)
    })
    fresh(make)
    await play(steps)
    expect(look()).toEqual(seen)
    return seen
  }
  it('typed numbers, dates, amounts and formulas', async () => {
    const seen = await both(async () => {
      await type('F1', '1.234,5'); await type('F2', '24.12.2026'); await type('F3', '12,50 €'); await type('F4', '7,5 %'); await type('F5', '=SUM(D2:D3)*1.5'); await type('F6', '+D2*1,5'); await type('F7', '1,234.5'); await type('F8', "'1,5"); await type('F9', '13:45')
      await call('setRangeInputs', id(), A('H1'), [['1,5', '2,5 €', 3], ['x', '3,5 €', null]])
      fillCmd.fillSelectionInput(doc().workbook, id(), [R('J1:J3')], A('J1'), '0,25')
    }, () => ['F1', 'F2', 'F3', 'F4', 'F5', 'F6', 'F7', 'F8', 'F9', 'H1', 'I1', 'J1', 'H2', 'I2', 'J3'].map(cell)) as unknown[][]
    expect(seen.map((x) => x[0])).toEqual([1234.5, day(2026, 12, 24), 12.5, 0.075, 45, 15, '1,234.5', '1,5', 0.5729166666666666, 1.5, 2.5, 0.25, 'x', 3.5, 0.25])
    expect(seen[2][1]).toBe('#,##0.00 "€"')
  })
  it('Replace All and Text to Columns', async () => {
    const make = (wb: Workbook, s: string) => core.setRangeInputs(wb, s, { row: 0, col: 5 }, [[1.5], [21.5], ['a 1,5']].map(([v]) => [{ value: v }]) as never)
    await both(async () => { findCmd.replaceAll(doc().workbook, '1,5', '2,75', { within: 'sheet', sheetId: id(), ranges: [R('F1:F2')], lookIn: 'formulas' } as never) }, () => ['F1', 'F2', 'F3'].map((a) => cell(a)[0]), make)
    const seen = await both(async () => { selectRange(R('G1:G2')); await docOp('textToColumns') }, () => ['G1', 'H1', 'G2', 'H2'].map((a) => cell(a)[0]), (wb, s) => core.setRangeInputs(wb, s, { row: 0, col: 6 }, [[{ value: '1,5;1.2.2026' }], [{ value: '2,5;x' }]] as never))
    expect(seen).toEqual([1.5, day(2026, 2, 1), 2.5, 'x'])
  })
  it('says what it cannot keep', async () => {
    await german(async () => {
      fresh()
      startRecording()
      findCmd.replaceAll(doc().workbook, ',', ';', { within: 'sheet', sheetId: id(), lookIn: 'formulas' } as never)
      await tick()
      filterCmd.applyAutoFilter(doc().workbook, id(), { range: R('A1:D6'), columns: { 3: { custom: [{ operator: 'contains', value: '1,5' }] } } } as never)
      await tick()
      const r = await stopRecording()
      expect(r!.steps).toEqual([])
      expect(r!.cannot.join()).toMatch(/as your region writes them.*a filter for part of a number/)
    })
  })
})
beforeEach(() => setUserRegion(US))

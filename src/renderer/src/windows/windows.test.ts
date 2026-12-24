/** Two windows on one workbook, with the document in the first one's page (DocumentHost off) and in its host (CELLAR_DOCHOST=1). */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { parseAction } from '@core/actions'
import type { PassedCommand } from '../../../shared/views'
import { registerAutomateActions } from '../automate/automateActions'
import { startRecording, stopRecording } from '../automate/record'
import { actionsIdle, performAction, runKept } from '../automate/run'
import * as sources from '../data/sourceSteps'
import { setAttachedForTest } from './attached'
import { createEngine } from '@core/engine'
import { formatAddress, parseRange } from '@core/model/address'
import { Axis } from '@core/model/axis'
import { Workbook } from '@core/model/workbook'
import type { BookWindow } from '@core/model/types'
import { importXlsxFast } from '@core/io/fastImport'
import { exportXlsx } from '@core/io/xlsx'
import type { OpenWindow, SavedWindow } from '../../../shared/views'
import { buildAxes, scrolledPx } from '../grid/layout'
import { linesOf } from '../grid/sheetLines'
import { paneCtls, type GridController } from '../grid/controller'
import { keepScroll, savedScroll } from '../grid/panes'
import { registerActions } from '../commands/actions'
import { isEnabled, run, setPassing } from '../commands/registry'
import { cmd } from '../host/cmd'
import { DocClient } from '../host/client'
import { hostClient, hostFor } from '../host/current'
import { HostCore } from '../host/hostCore'
import { quietly } from '../host/tap'
import { portTransport } from '../host/views'
import type { OwnViews, ViewWorkbook } from '../host/viewWorkbook'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { keepView, registerCustomViews, removeView, showView } from './customViews'
import { toLines, toPx } from '../grid/layout'
import { noteWindows, showAsSaved, windowNow } from './fileWindows'
import { installPointing } from './pointing'
import { useViews } from './state'
import { beginEdit, cancelEdit, commitEdit } from '../editing/session'
import { viewFromFile } from './fileView'
import * as commands from '@core/commands'
import { applyView, captureView, isWindowView } from './viewState'
import { endViews, serve } from './windows'

registerActions()
registerCustomViews()
const owner = () => useDoc.getState().workbook
const until = async (test: () => boolean) => { for (let i = 0; i < 400 && !test(); i++) await new Promise((r) => setTimeout(r, 5)); expect(test()).toBe(true) }
const at = (s: string) => parseRange(s)!.start
const text = (wb: Workbook, cell: string, i = 0) => { const a = at(cell), v = wb.sheets[i].getCell(a.row, a.col)?.value; return v === null || v === undefined ? '' : String(v) }
const put = (wb: Workbook, cell: string, raw: string) => { const a = at(cell); cmd.setCellInput(wb, wb.sheets[0].id, a.row, a.col, raw) }

interface Second { client: DocClient; own: OwnViews; errors: string[]; gone: string[]; readonly wb: ViewWorkbook }
const open: { port: MessagePort; client: DocClient }[] = []
let nextId = 10
/** Another window, without its page: what it knows of the document. */
async function second(own: OwnViews = new Map()): Promise<Second> {
  const { port1, port2 } = new MessageChannel(), errors: string[] = [], gone: string[] = [], sheetId = owner().sheets[0].id
  const client: DocClient = new DocClient(portTransport(Promise.resolve(port2)), {
    reset() {}, changed() {}, status() {}, error: (m) => errors.push(m), fatal: (r) => gone.push(r),
    context: () => ({ sheetId: client.view.sheets[0]?.id ?? sheetId, selection: { active: at('A1'), ranges: [parseRange('A1')!] } })
  }, 'placeholder', { attach: own })
  serve(nextId++, port1)
  open.push({ port: port2, client })
  await client.ready
  client.setViewport(client.view.sheets[0].id, 0, 40, 0, 10)
  await until(() => client.viewportReady)
  return { client, own, errors, gone, get wb() { return client.view } }
}

beforeEach(() => {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0].id
  cmd.setRangeInputs(wb, s, at('A1'), [['1', '2', '=A1+B1'], ['text', '=A1*10', '']])
  wb.withoutHistory(() => wb.setSheetProp(s, 'zoom', 1.5))
  useDoc.getState().setWorkbook(wb, 'C:/x/Book.xlsx')
})
afterEach(() => { endViews(); for (const { port } of open.splice(0)) port.close() })

describe('a second window on the workbook', () => {
  it('shows what is changed in the first one, and the other way round, at once and calculated', async () => {
    const w = await second()
    expect([text(w.wb, 'A1'), text(w.wb, 'C1'), text(w.wb, 'B2')]).toEqual(['1', '3', '10'])
    put(owner(), 'A1', '5')
    await until(() => text(w.wb, 'C1') === '7' && text(w.wb, 'B2') === '50')
    put(w.wb, 'B1', '100')
    await until(() => text(owner(), 'C1') === '105' && text(w.wb, 'C1') === '105')
    expect(useDoc.getState().dirty).toBe(true)
  })

  it('has one undo list with it', async () => {
    const a = await second(), b = await second()
    put(a.wb, 'A1', '7')
    await until(() => text(owner(), 'A1') === '7' && text(b.wb, 'A1') === '7')
    run('edit.undo')
    await until(() => text(owner(), 'A1') === '1' && text(a.wb, 'A1') === '1' && text(b.wb, 'A1') === '1')
    await until(() => b.wb.canRedo)
    b.wb.redo()
    await until(() => text(owner(), 'A1') === '7' && text(a.wb, 'A1') === '7')
    await until(() => a.wb.canUndo)
    a.wb.undo()
    await until(() => text(owner(), 'C1') === '3' && text(b.wb, 'C1') === '3')
  })

  it('follows sheets, rows and formats', async () => {
    const w = await second(), id = owner().sheets[0].id
    cmd.addSheet(w.wb, 'More')
    await until(() => owner().sheets.length === 2 && w.wb.sheets.length === 2)
    expect(w.wb.sheets.map((s) => s.name)).toEqual(owner().sheets.map((s) => s.name))
    cmd.insertRows(owner(), id, 0, 1)
    await until(() => text(w.wb, 'C2') === '3')
    cmd.formatRange(w.wb, id, parseRange('A2:B2')!, { font: { bold: true } })
    await until(() => !!owner().styles.get(owner().sheets[0].getCell(1, 0)!.styleId ?? 0).font?.bold)
  })

  it('keeps its own zoom, gridlines, headings and panes', async () => {
    const id = owner().sheets[0].id, own: OwnViews = new Map([[id, { zoom: 0.8, showGridlines: false, showHeaders: true }]]), a = await second(own), b = await second()
    const of = (wb: Workbook) => { const p = wb.sheets[0].props; return [p.zoom, p.showGridlines, p.freeze?.rows, p.split?.x] }
    expect([of(owner()), of(a.wb), of(b.wb)]).toEqual([[1.5, true, undefined, undefined], [0.8, false, undefined, undefined], [1.5, true, undefined, undefined]])
    cmd.setSheetView(a.wb, id, { freeze: { rows: 2, cols: 0 } })
    cmd.setSheetView(owner(), id, { zoom: 2 })
    cmd.setSheetView(b.wb, id, { split: { x: 200 } })
    // A change of the sheet itself reaches all, and does not bring the view of the first one along.
    owner().setSheetProp(id, 'tabColor', '#ff0000')
    await until(() => a.wb.sheets[0].props.tabColor === '#ff0000' && b.wb.sheets[0].props.tabColor === '#ff0000')
    expect([of(owner()), of(a.wb), of(b.wb)]).toEqual([[2, true, undefined, undefined], [0.8, false, 2, undefined], [1.5, true, undefined, 200]])
    cmd.setSheetView(a.wb, id, { split: { y: 100 } })
    expect(a.wb.sheets[0].props.freeze).toBeUndefined()
  })

  it('pastes in full what was copied in another window', async () => {
    const a = await second(), b = await second(), id = owner().sheets[0].id, ctx = (c: DocClient, cell: string) => ({ sheetId: c.view.sheets[0].id, selection: { active: at(cell), ranges: [parseRange(cell)!] } })
    const { ref } = await a.client.query<{ ref: unknown }>('copy', { ranges: [parseRange('C1')!] })
    await b.client.op('pasteClip', { data: ref, dest: parseRange('C5')! }, ctx(b.client, 'C5'))
    await until(() => !!owner().getSheet(id)!.getCell(4, 2))
    expect(owner().getSheet(id)!.getCell(4, 2)!.formula).toMatch(/A5\+B5/)
  })

  it('cannot do what belongs to the document as a whole', async () => {
    const w = await second(), raw = w.client as unknown as { send(r: unknown): Promise<unknown> }
    for (const r of [{ type: 'load', epoch: 1, kind: 'new' }, { type: 'save', epoch: 1 }, { type: 'journal', action: 'enable' }, { type: 'ioPort', port: null }, { type: 'saveToIo', epoch: 1, token: 'x' }]) {
      await expect(raw.send(r)).rejects.toThrow(/Only the first window/)
    }
    expect(text(owner(), 'A1')).toBe('1')
  })

  it('is refused once another document is there', async () => {
    const w = await second(), before = owner()
    const other = new Workbook()
    createEngine(other)
    useDoc.getState().setWorkbook(other, null)
    endViews()
    await until(() => w.gone.length > 0)
    expect(() => put(w.wb, 'A1', '99')).toThrow(/no longer shows/)
    expect(text(before, 'A1')).toBe('1')
    expect(text(owner(), 'A1')).toBe('')
  })

  it('a recorder hears only what is done in its own window', async () => {
    const w = await second()
    startRecording()
    put(owner(), 'D1', 'mine')
    // Its client is on this thread here, not in a page of its own: silent, so that only its host could be heard.
    const theirs = (cell: string, v: string) => quietly(() => w.client.call('cmd', 'setCellInput', [w.wb.sheets[0].id, at(cell).row, at(cell).col, v], false))
    await theirs('E1', 'theirs')
    await theirs('E3', '2')
    quietly(() => w.wb.undo())
    await until(() => text(owner(), 'E3') === '' && text(owner(), 'E1') === 'theirs')
    put(owner(), 'D2', 'mine')
    const r = await stopRecording()
    expect(r!.cannot).toEqual([])
    expect(r!.steps).toHaveLength(1)
    expect(r!.steps[0].args.values).toEqual([['mine'], ['mine']])
  })

  it('nothing of another window gets into a saved action that runs', async () => {
    const w = await second(), step = (range: string, v: string) => ({ tool: 'write_range', args: { range, values: [[v]] } })
    let mid = ''
    const outside = vi.spyOn(sources, 'askForSources').mockResolvedValue(true)
    const during = vi.spyOn(sources, 'sourceStep').mockImplementation(async () => {
      put(w.wb, 'E1', 'in between')
      await until(() => w.errors.length === 1)
      await expect(w.client.op('clearContents')).rejects.toThrow(/saved action is running/)
      w.wb.undo()
      await until(() => w.errors.length === 2)
      mid = text(owner(), 'E1')
      return ''
    })
    try {
      const action = parseAction({ name: 'X', steps: [step('D1', 'a'), { tool: 'data_source', args: { action: 'refresh', name: 'Q' } }, step('D2', 'b')] })
      await performAction(action, {}, 'user')
    } finally { outside.mockRestore(); during.mockRestore() }
    expect([mid, w.errors[0]]).toEqual(['', expect.stringMatching(/saved action is running/)])
    expect([text(owner(), 'D1'), text(owner(), 'D2'), text(owner(), 'E1')]).toEqual(['a', 'b', ''])
    // What was typed there is not shown any more either.
    await until(() => text(w.wb, 'D2') === 'b' && text(w.wb, 'E1') === '')
    put(w.wb, 'E1', 'after')
    await until(() => text(owner(), 'E1') === 'after')
  })

  it('an action started in another window runs in the first one, where the other one is', async () => {
    const passed: PassedCommand[] = [], action = parseAction({ name: 'X', steps: [{ tool: 'write_range', args: { range: '{selection}', values: [['here']] } }] })
    vi.stubGlobal('window', { api: { views: { pass: (c: PassedCommand) => passed.push(c) } } })
    setAttachedForTest(true)
    try {
      useDoc.setState({ selection: { active: at('C5'), ranges: [parseRange('C5')!] } })
      await runKept({ place: 'app', action })
      expect(text(owner(), 'C5')).toBe('')
      expect(passed).toEqual([{ command: 'automate.run', arg: { kept: { place: 'app', action }, values: {} }, context: { sheetId: owner().sheets[0].id, selection: { active: at('C5'), ranges: [parseRange('C5')!] } } }])
    } finally { setAttachedForTest(null); vi.unstubAllGlobals() }
    registerAutomateActions()
    run('automate.run', structuredClone(passed[0].arg))
    await until(() => text(owner(), 'C5') === 'here')
    await actionsIdle()
  })

  it('one that is covered or minimised, and draws no frames, keeps its copy current', async () => {
    const asked = vi.spyOn(HostCore.prototype, 'handle'), tiles = () => asked.mock.calls.filter(([r]) => r.type === 'tiles').length
    vi.stubGlobal('requestAnimationFrame', () => 1)
    vi.stubGlobal('cancelAnimationFrame', () => {})
    try {
      const w = await second(), id = owner().sheets[0].id
      expect(text(w.wb, 'C1')).toBe('3')
      const atStart = tiles()
      // What has arrived and waits is not asked for over and over.
      expect(atStart).toBeLessThan(4)
      put(owner(), 'A900', 'far')
      w.client.setViewport(id, 880, 920, 0, 10)
      await until(() => text(w.wb, 'A900') === 'far')
      // Out of its sight now: brought up to date as soon as it is wanted.
      put(owner(), 'A1', '50')
      cmd.insertRows(owner(), id, 0, 1)
      w.client.setViewport(id, 0, 40, 0, 10)
      await until(() => w.client.viewportReady && text(w.wb, 'C2') === '52' && text(w.wb, 'C1') === '')
      expect(tiles() - atStart).toBeLessThan(12)
    } finally { asked.mockRestore(); vi.unstubAllGlobals() }
  })

  it('one that is closed does not stop the others', async () => {
    const a = await second(), b = await second()
    open.find((o) => o.client === a.client)!.port.close()
    put(owner(), 'A1', '3')
    await until(() => text(b.wb, 'C1') === '5')
    expect(text(owner(), 'C1')).toBe('5')
  })
})

describe('how a window shows the workbook', () => {
  it('goes to another window and back: sheet, selection, scroll positions, panes, zoom', () => {
    const wb = owner()
    cmd.addSheet(wb, 'Two')
    const [one, two] = owner().sheets.map((s) => s.id), doc = useDoc.getState()
    doc.setActiveSheet(one); doc.setSelection({ active: at('C7'), ranges: [parseRange('C7:D9')!] }); doc.setActiveSheet(two); doc.setSelection({ active: at('B2'), ranges: [parseRange('B2')!] })
    cmd.setSheetView(owner(), two, { split: { x: 200, y: 100 } })
    useUi.getState().set({ scroll: { [one]: { x: 0, y: 300 }, [two]: { x: 1, y: 2, x2: 3, y2: 4 } }, panes: { [two]: 'tr' }, showFormulas: true })
    const v = structuredClone(captureView())
    expect(isWindowView(v)).toBe(true)
    useUi.getState().set({ scroll: {}, panes: {}, showFormulas: false })
    cmd.setSheetView(owner(), two, { split: undefined, zoom: 3 })
    useDoc.getState().setActiveSheet(one); useDoc.getState().setSelection({ active: at('A1'), ranges: [parseRange('A1')!] })
    const canUndo = owner().canUndo, dirty = useDoc.getState().dirty
    applyView(v)
    expect(useDoc.getState().activeSheetId).toBe(two)
    expect(formatAddress(useDoc.getState().selection.active)).toBe('B2')
    expect(useUi.getState()).toMatchObject({ scroll: { [two]: { x: 1, y: 2, x2: 3, y2: 4 } }, panes: { [two]: 'tr' }, showFormulas: true })
    expect(owner().getSheet(two)!.props).toMatchObject({ zoom: 1, split: { x: 200, y: 100 } })
    useDoc.getState().setActiveSheet(one)
    expect(formatAddress(useDoc.getState().selection.active)).toBe('C7')
    // It is no change of the document.
    expect([owner().canUndo, useDoc.getState().dirty]).toEqual([canUndo, dirty])
    useUi.getState().set({ showFormulas: false })
  })

  it('leaves out sheets that are gone, and refuses anything else', () => {
    const v = captureView()
    applyView({ ...v, sheetId: 'gone', selections: { gone: v.selections[v.sheetId] }, sheets: { gone: { zoom: 4 } }, scroll: { gone: { x: 1, y: 1 } } })
    expect(owner().getSheet(useDoc.getState().activeSheetId)).toBeDefined()
    expect(useUi.getState().scroll).toEqual({})
    for (const bad of [null, undefined, 5, {}, { ...v, scroll: null }, { ...v, sheetId: 3 }]) expect(isWindowView(bad)).toBe(false)
  })
})

describe('where a file was left', () => {
  const file = (): [BookWindow[], string[]] => {
    const wb = owner()
    cmd.addSheet(wb, 'Two'); cmd.addSheet(wb, 'Three')
    const [one, two, three] = owner().sheets.map((s) => s.id)
    cmd.setSheetView(owner(), one, { zoom: 1 })
    cmd.setSheetView(owner(), two, { freeze: { rows: 2, cols: 1 } })
    cmd.setSheetView(owner(), three, { split: { x: 200, y: 100, to: at('C5') } })
    return [[{ sheet: two, sheets: { [one]: { top: at('D40'), active: at('E42'), ranges: [parseRange('E42:F50')!] }, [two]: { corner: at('H90'), active: at('H91') }, [three]: { top: at('B2'), corner: at('F30'), pane: 'tr' } } }], [one, two, three]]
  }
  /** What a save writes: with the flag on, from the document in the host. */
  const bytesNow = async () => { const host = hostFor(owner()); await host?.barrier(); return host ? host.query<Uint8Array>('exportXlsx') : exportXlsx(owner()) }
  const reopen = async () => {
    const wb = new Workbook({ empty: true })
    await fillWorkbook(await bytesNow(), wb)
    createEngine(wb)
    useDoc.getState().setWorkbook(wb, 'C:/x/Again.xlsx')
    return owner().sheets.map((s) => s.id)
  }
  const fillWorkbook = async (bytes: Uint8Array, wb: Workbook) => { const from = await importXlsxFast(bytes); for (const s of from.sheets) wb.insertSheet(s); wb.setWorkbookProps(from.props) }

  it('is where it opens: sheet, selections, and the places of the panes also of sheets not shown yet', async () => {
    const [windows] = file(), before = useDoc.getState().dirty
    cmd.setBookWindows(owner(), windows)
    await hostClient()?.barrier()
    expect(useDoc.getState().dirty).toBe(before)
    const [one, two, three] = await reopen(), doc = useDoc.getState(), sheet = (id: string) => owner().getSheet(id)!
    expect([doc.activeSheetId, doc.selection.active, doc.sheetSelections[one]]).toEqual([two, at('H91'), { active: at('E42'), ranges: [parseRange('E42:F50')!] }])
    const axes = (id: string) => buildAxes(sheet(id), sheet(id).props.zoom, 0), px = (id: string, cell: string) => ({ x: axes(id).cols.offset(at(cell).col), y: axes(id).rows.offset(at(cell).row) })
    expect(savedScroll(sheet(one), undefined, linesOf(sheet(one)))).toEqual(px(one, 'D40'))
    // Beside frozen panes, from the first cell that scrolls.
    const start = px(two, 'B3'), first = px(two, 'H90')
    expect(savedScroll(sheet(two), undefined, linesOf(sheet(two)))).toEqual({ x: first.x - start.x, y: first.y - start.y })
    const split = sheet(three).props.split!, pane = (id: 'tl' | 'tr' | 'bl' | 'br') => savedScroll(sheet(three), { id, right: id[1] === 'r', bottom: id[0] === 'b', split }, linesOf(sheet(three)))
    expect([pane('tl'), pane('br'), pane('tr')]).toEqual([px(three, 'B2'), px(three, 'F30'), { x: px(three, 'F30').x, y: px(three, 'B2').y }])
    expect(useUi.getState().panes[three]).toBe('tr')
    // Nothing was touched: the file gets the same again.
    await noteWindows(owner())
    const again = await importXlsxFast(await bytesNow()), names = (wb: Workbook) => wb.props.windows!.map((w) => [wb.getSheet(w.sheet!)?.name, Object.entries(w.sheets).map(([id, p]) => [wb.getSheet(id)?.name, p])])
    const want = structuredClone(windows[0].sheets)
    expect(names(again)).toEqual([['Two', [['Sheet1', want[Object.keys(want)[0]]], ['Two', want[Object.keys(want)[1]]], ['Three', { top: at('B2'), pane: 'tr' }]]]])
    expect(again.sheets[2].props.split!.to).toEqual(at('F30'))
  })

  it('is taken down with every save: what is scrolled to and selected now', async () => {
    const [, [one, two, three]] = file(), wb = owner(), px = (id: string, cell: string) => { const s = wb.getSheet(id)!, a = buildAxes(s, s.props.zoom, 0); return { x: a.cols.offset(at(cell).col), y: a.rows.offset(at(cell).row) } }
    const beside = px(two, 'B3'), to = px(two, 'E20'), right = px(three, 'J60')
    useUi.getState().set({ scroll: { [one]: px(one, 'C10'), [two]: { x: to.x - beside.x, y: to.y - beside.y }, [three]: { x: 0, y: 5, x2: right.x, y2: right.y + 3 } }, panes: { [three]: 'bl' }, places: {} })
    useDoc.setState({ activeSheetId: three, selection: { active: at('B3'), ranges: [parseRange('A1')!, parseRange('B3:C4')!] }, sheetSelections: {} })
    expect(windowNow()).toEqual({ sheet: three, sheets: {
      [one]: { top: at('C10') }, [two]: { corner: at('E20') },
      [three]: { top: at('A1'), corner: at('J60'), pane: 'bl', active: at('B3'), ranges: [parseRange('A1')!, parseRange('B3:C4')!] }
    } })
  })

  it('in Page Layout view, where scroll positions count in pages, stands at the same cells again', async () => {
    const [, [one, two]] = file(), wb = owner(), of = (id: string) => owner().getSheet(id)!, px = (id: string, cell: string) => { const g = linesOf(of(id)); return { x: scrolledPx(g, 'cols', at(cell).col), y: scrolledPx(g, 'rows', at(cell).row) } }
    for (const id of [one, two]) cmd.setSheetView(wb, id, commands.viewModePatch(of(id).props, 'pageLayout'))
    expect(linesOf(of(one)).pages).toBeTruthy()
    const to = px(one, 'C200')
    // Far from where the cell is without pages.
    expect(to.y).toBeGreaterThan(buildAxes(of(one), of(one).props.zoom, 0).rows.offset(199) + 500)
    useUi.getState().set({ scroll: { [one]: to, [two]: { x: 0, y: px(two, 'A90').y } }, panes: {}, places: {} })
    useDoc.setState({ activeSheetId: one, selection: { active: at('C201'), ranges: [parseRange('C201')!] }, sheetSelections: {} })
    const now = windowNow()
    expect([now.sheets[one].top, now.sheets[two].top]).toEqual([at('C200'), at('A90')])
    cmd.setBookWindows(owner(), [now])
    const [a, b] = await reopen()
    expect([of(a).props.view, of(b).props.freeze]).toEqual(['pageLayout', undefined])
    expect([savedScroll(of(a), undefined, linesOf(of(a))), savedScroll(of(b), undefined, linesOf(of(b)))]).toEqual([px(a, 'C200'), px(b, 'A90')])
  })

  it('a second window keeps its own view and zooms, also through a save', async () => {
    const [windows, [one]] = file()
    cmd.setBookWindows(owner(), windows)
    const w = await second(), id = w.wb.sheets[0].id
    cmd.setSheetView(w.wb, id, commands.viewModePatch(w.wb.getSheet(id)!.props, 'pageBreakPreview'))
    cmd.setSheetView(w.wb, id, { zoom: 0.75 })
    expect([owner().getSheet(one)!.props.view, w.wb.getSheet(id)!.props.view]).toEqual([undefined, 'pageBreakPreview'])
    const own = commands.sheetView(w.wb.getSheet(id)!.props)
    cmd.setBookWindows(owner(), [windows[0], { sheet: one, sheets: { [one]: { view: own } } }])
    const p = await importXlsxFast(await bytesNow()), s = p.sheets[0]
    expect(s.props.view).toBeUndefined()
    const state = viewFromFile(p, p.props.windows![1])
    expect(state.sheets[s.id]).toMatchObject({ view: 'pageBreakPreview', zoom: 0.75, viewZooms: { normal: 1 } })
    // The window that is opened for it takes it over.
    const next = await second()
    next.wb.setOwnView(next.wb.sheets[0].id, state.sheets[s.id])
    expect(next.wb.sheets[0].props).toMatchObject({ view: 'pageBreakPreview', zoom: 0.75, viewZooms: { normal: 1 } })
    expect(owner().getSheet(one)!.props.view).toBeUndefined()
  })

  it('has its other windows opened and taken down through main; those that do not answer stay as they were', async () => {
    const [[first], [one, two]] = file(), second: BookWindow = { sheet: one, bounds: { x: 1, y: 2, width: 900, height: 600 }, hidden: true, sheets: { [one]: { view: { zoom: 0.5, showGridlines: false }, top: at('A9'), active: at('B9') } } }
    cmd.setBookWindows(owner(), [first, second, { sheet: two, sheets: {} }])
    const [a, b] = await reopen(), restored: unknown[][] = [], states: OpenWindow[] = [{ state: 'own', bounds: { x: 0, y: 0, width: 1000, height: 700 }, hidden: false }, { state: null, bounds: { x: 5, y: 6, width: 700, height: 500 }, hidden: true }, { state: { sheet: b, sheets: {} }, bounds: { x: 9, y: 9, width: 800, height: 500 }, hidden: false }]
    vi.stubGlobal('window', { api: { views: { restore: async (w: unknown[]) => { restored.push(w) }, states: async () => states, closeOthers() {}, clip() {} } } })
    try {
      showAsSaved(owner())
      expect(restored).toHaveLength(1)
      const [own, next, third] = restored[0] as SavedWindow[]
      expect(own.state).toBeUndefined()
      expect(next).toMatchObject({ hidden: true, bounds: second.bounds, state: { sheetId: a, selections: { [a]: { active: at('B9') } }, places: { [a]: { top: at('A9') } }, sheets: { [a]: { zoom: 0.5, showGridlines: false } } } })
      expect([isWindowView(next.state), isWindowView(third.state)]).toEqual([true, true])
      useViews.setState({ count: 3 })
      await noteWindows(owner())
      const p = await importXlsxFast(await bytesNow()), w = p.props.windows!
      expect(w.map((x) => [p.getSheet(x.sheet!)?.name, x.bounds!.x, !!x.hidden])).toEqual([['Two', 0, false], ['Sheet1', 5, true], ['Two', 9, false]])
      expect(w[1].sheets[p.sheets[0].id]).toMatchObject({ view: { zoom: 0.5, showGridlines: false }, top: at('A9'), active: at('B9') })
      // Closed meanwhile.
      useViews.setState({ count: 1 })
      await noteWindows(owner())
      expect((await importXlsxFast(await bytesNow())).props.windows).toHaveLength(1)
    } finally { vi.unstubAllGlobals(); useViews.setState({ count: 1 }) }
  })

  it('puts a grid that was there before the file was read to its end where the file says, and leaves one that was scrolled', async () => {
    const [windows] = file()
    cmd.setBookWindows(owner(), windows)
    const [, two] = await reopen(), wb = owner(), a = buildAxes(wb.getSheet(two)!, 1, 0), frames: (() => void)[] = [], next = () => { for (const f of frames.splice(0)) f() }
    vi.useFakeTimers()
    vi.stubGlobal('requestAnimationFrame', (f: () => void) => frames.push(f))
    const at0 = { x: 0, y: 0 }, stands = { ...at0 }, went: { x: number; y: number }[] = []
    paneCtls.set('tl', { viewport: () => ({ scrollX: stands.x, scrollY: stands.y }), scrollTo: (x: number, y: number) => { went.push({ x, y }) } } as unknown as GridController)
    try {
      const want = { x: a.cols.offset(at('H90').col) - a.cols.offset(1), y: a.rows.offset(at('H90').row) - a.rows.offset(2) }
      // Drawn while the rows were still being read, it wrote down the beginning, and does so again before it is placed.
      keepScroll(two, undefined, at0)
      showAsSaved(wb)
      expect(useUi.getState().scroll[two]).toBeUndefined()
      keepScroll(two, undefined, at0)
      next(); next(); vi.runAllTimers()
      expect(went.splice(0)).toEqual([want])
      // A window that is hidden gets no frames.
      showAsSaved(wb)
      vi.runAllTimers()
      expect(went.splice(0)).toEqual([want])
      Object.assign(stands, { x: 64, y: 300 })
      showAsSaved(wb)
      vi.runAllTimers()
      expect(went).toEqual([{ x: 64, y: 300 }])
    } finally { paneCtls.delete('tl'); vi.unstubAllGlobals(); vi.useRealTimers() }
  })

  it('does not take a user who has gone on meanwhile back', async () => {
    const [windows] = file()
    cmd.setBookWindows(owner(), windows)
    const [one, , three] = await reopen()
    useDoc.getState().setActiveSheet(one)
    useDoc.getState().setSelection({ active: at('B2'), ranges: [parseRange('B2')!] })
    showAsSaved(owner())
    expect([useDoc.getState().activeSheetId, useDoc.getState().selection.active]).toEqual([one, at('B2')])
    expect(useUi.getState().places[three]).toEqual({ top: at('B2') })
    // A workbook that says nothing opens at the top of its first sheet.
    const wb = new Workbook()
    createEngine(wb)
    useDoc.getState().setWorkbook(wb, null)
    showAsSaved(owner())
    expect(useDoc.getState().selection.active).toEqual(at('A1'))
  })
})

describe('custom views', () => {
  it('keeps and shows how the window shows the workbook, in this window and in another', async () => {
    const wb = owner(), [one] = wb.sheets.map((s) => s.id), props = () => owner().getSheet(one)!.props
    cmd.setSheetView(wb, one, { zoom: 2, split: { x: 72 + 3 * 128, y: 40 + 2 * 40, to: { row: 30, col: 9 } }, showGridlines: false })
    cmd.setHidden(wb, one, 'row', 4, 5, true)
    useDoc.setState({ selection: { active: at('C2'), ranges: [parseRange('C2')!] } })
    useUi.getState().set({ scroll: { [one]: { x: 128, y: 0, x2: 128 * 9, y2: 40 * 28 } } })
    await keepView('Mine', true, true)
    const [view] = owner().props.customViews!
    expect(view.sheets[one]).toMatchObject({ zoom: 2, showGridlines: false, topLeft: at('B1'), active: at('C2'), split: { rows: 2, cols: 3, to: { row: 30, col: 9 } }, hiddenRows: [[4, 5]] })
    cmd.setSheetView(owner(), one, { zoom: 1, freeze: { rows: 1, cols: 0 }, showGridlines: true })
    cmd.setHidden(owner(), one, 'row', 0, 9, false)
    useDoc.setState({ selection: { active: at('A1'), ranges: [parseRange('A1')!] } })
    await showView(view.id)
    expect(props()).toMatchObject({ zoom: 2, showGridlines: false, split: { x: 72 + 3 * 128, y: 40 + 2 * 40, to: { row: 30, col: 9 } } })
    expect(props().freeze).toBeUndefined()
    expect([...owner().getSheet(one)!.hiddenRows].sort()).toEqual([4, 5])
    expect([useDoc.getState().selection.active, useUi.getState().scroll[one]]).toEqual([at('C2'), { x: 128, y: 0, x2: 128 * 9, y2: 40 * 28 }])
    const w = await second()
    expect(w.wb.props.customViews?.map((v) => v.name)).toEqual(['Mine'])
    await removeView(view.id)
    await until(() => !w.wb.props.customViews)
    expect(isEnabled('view.customViews')).toBe(true)
    cmd.createTable(owner(), one, parseRange('A1:B2')!)
    expect(isEnabled('view.customViews')).toBe(false)
  })
})

describe('custom views in Page Layout view', () => {
  it('keep the first cell, not the place on the pages', async () => {
    const wb = owner(), [one] = wb.sheets.map((s) => s.id), sheet = () => owner().getSheet(one)!, down = (row: number) => scrolledPx(linesOf(sheet()), 'rows', row)
    cmd.setSheetView(wb, one, commands.viewModePatch(sheet().props, 'pageLayout'))
    useUi.getState().set({ scroll: { [one]: { x: 0, y: down(150) } } })
    await keepView('Pages', true, true)
    expect(owner().props.customViews![0].sheets[one]).toMatchObject({ view: 'pageLayout', topLeft: { row: 150, col: 0 } })
    cmd.setSheetView(owner(), one, { ...commands.viewModePatch(sheet().props, undefined), freeze: { rows: 2, cols: 0 } })
    useUi.getState().set({ scroll: { [one]: { x: 0, y: 0 } } })
    await showView(owner().props.customViews![0].id)
    expect(sheet().props).toMatchObject({ view: 'pageLayout' })
    expect(useUi.getState().scroll[one].y).toBe(down(150))
  })
})

describe('pointing at cells in another window while a formula is written', () => {
  it('puts them into the formula, on this sheet and on others, and ends with the edit', async () => {
    cmd.addSheet(owner(), 'My data')
    const [one, other] = owner().sheets.map((s) => s.id)
    useDoc.getState().setActiveSheet(one)
    useDoc.setState({ selection: { active: at('F1'), ranges: [parseRange('F1')!] } })
    const said: unknown[] = []
    let press!: (c: never) => void
    const stop = installPointing({ onPointing: () => () => {}, onPoint: (cb: typeof press) => { press = cb; return () => {} }, pointing: (p: unknown) => said.push(p) } as never)
    const go = (sheetId: string, cell: string, extend = false, done = false) => { const a = at(cell); press({ sheetId, ...a, extend, done } as never) }
    try {
      go(one, 'A1')
      expect(useUi.getState().editing).toBeNull()
      beginEdit({ text: '=' })
      expect(said).toEqual([])
      useViews.setState({ count: 2 })
      expect(said).toEqual([{ at: null }])
      go(one, 'A1'); go(one, 'B2', true); go(one, 'B2', true, true)
      expect(useUi.getState().editing!.text).toBe('=A1:B2')
      expect(said.at(-1)).toEqual({ at: { sheetId: one, start: at('A1'), end: at('B2') } })
      // Pressed again, the reference is replaced; after an operator another one follows.
      go(one, 'B1')
      const e = useUi.getState().editing!
      useUi.getState().patchEditing({ text: e.text + '*', selStart: 4, selEnd: 4 })
      expect(said.at(-1)).toEqual({ at: null })
      go(other, 'A1')
      expect(useUi.getState().editing!.text).toBe("=B1*'My data'!A1")
      go('gone', 'C1')
      // Where no reference can go nothing is taken.
      useUi.getState().patchEditing({ selStart: 2, selEnd: 2 })
      expect(said.at(-1)).toBeNull()
      go(one, 'C1')
      expect(useUi.getState().editing!.text).toBe("=B1*'My data'!A1")
      const n = said.length
      useUi.getState().patchEditing({ text: '=B1*', selStart: 4, selEnd: 4 })
      expect(said).toHaveLength(n + 1)
      cancelEdit()
      expect(said.at(-1)).toBeNull()
      go(one, 'C1')
      beginEdit({ text: '=1+' })
      go(one, 'B1')
      expect(await commitEdit(null)).toBe(true)
      expect(said.at(-1)).toBeNull()
      await until(() => text(owner(), 'F1') === '3')
    } finally { stop(); useViews.setState({ count: 1 }) }
  })
})

describe('commands and scrolling', () => {
  it('commands that belong to the first window are passed on, enabled or not', () => {
    const passed: unknown[] = []
    let on = true
    setPassing((id) => (id === 'edit.undo' ? { enabled: () => on, run: (a) => { passed.push(a) } } : null))
    expect(isEnabled('edit.undo')).toBe(true)
    run('edit.undo', 4)
    on = false
    expect(isEnabled('edit.undo')).toBe(false)
    run('edit.undo', 5)
    setPassing(null)
    expect(passed).toEqual([4])
  })

  it('windows scroll together by rows and columns, whatever their sizes', () => {
    const small = new Axis(1000, 20, [[3, 60], [5, 0]]), large = new Axis(1000, 40, [])
    expect(toLines(small, 0, 0)).toBe(0)
    expect(toLines(small, 0, 90)).toBe(3.5)
    expect(toPx(small, 0, 3.5)).toBe(90)
    expect(toPx(large, 0, 3.5)).toBe(140)
    expect(toLines(small, 2, 50)).toBe(1.5)
    expect(toPx(large, 0, -3)).toBe(0)
    for (const px of [0, 13, 77, 1234]) expect(toPx(small, 2, toLines(small, 2, px))).toBeCloseTo(px)
  })

  it('needs no host of its own while there is one window', () => { expect(!!hostClient()).toBe(!!hostFor(owner())) })
})

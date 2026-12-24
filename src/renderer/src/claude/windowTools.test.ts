/** Claude's tools that the window runs, and keeping and running actions there. Also runs with the document host on. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const store = new Map<string, string>()
vi.stubGlobal('localStorage', { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => { if (v.length > 5_000_000) throw new Error('quota'); store.set(k, v) }, removeItem: (k: string) => store.delete(k) })
vi.stubGlobal('document', { querySelector: () => null })
const disk = new Map<string, string>(), reads: string[] = [], granted = new Set<string>()
let hold: Promise<void> | null = null
const answers: Record<string, unknown>[] = []
let kept: { info: VersionInfo; bytes: Uint8Array }[] = []
let ask!: (r: Record<string, unknown>) => Promise<void>
vi.stubGlobal('window', {
  addEventListener: () => {}, dispatchEvent: () => {},
  api: {
    data: {
      document: async () => [...granted], allow: async (_i: string, _p: string | null, s: string[]) => { for (const x of s) granted.add(x) }, pick: async () => null, onSaved: () => () => {}, cancel: () => {},
      file: async (_id: string, path: string) => {
        if (!granted.has(`file:${path}`)) return { failure: 'refused', message: 'refused by main' }
        reads.push(path)
        if (hold) await hold
        return disk.has(path) ? { ok: { path, bytes: new TextEncoder().encode(disk.get(path)), modified: 0 } } : { failure: 'missing', message: `“${path}” was not found.` }
      }
    },
    versions: {
      list: async () => ({ versions: kept.map((v) => v.info), off: false, limits: DEFAULT_LIMITS }), read: async (_p: string, id: string) => kept.find((v) => v.info.id === id)!, update: async () => {},
      add: async (_p: string, bytes: Uint8Array | null, o: { name?: string }) => { const info: VersionInfo = { id: `v${kept.length}`, savedAt: Date.now(), size: 1, hash: '', kind: 'current', ...o }; kept.unshift({ info, bytes: bytes ?? kept[0].bytes }); return info }
    },
    claude: { onEvent: () => {}, onToolCancel: () => {}, onToolRequest: (fn: typeof ask) => { ask = fn }, respondToTool: (r: Record<string, unknown>) => { answers.push(r) }, newChat: async () => {} }
  }
})

import { actionMacro, exportActions, parseAction, type SavedAction } from '@core/actions'
import * as core from '@core/commands'
import { exportXlsx } from '@core/io/xlsx'
import { Workbook } from '@core/model/workbook'
import { DEFAULT_LIMITS, type VersionInfo } from '../../../shared/versions'
import { registerActions } from '../commands/actions'
import { run } from '../commands/registry'
import { docCall, docOp } from '../host/route'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { finishRecording, registerAutomateActions, runMacro, shortcutProblem, takeFile } from '../automate/automateActions'
import { allowAction, findAction, isAllowed, keepAction, listActions, useLibrary } from '../automate/library'
import { startRecording, useRecorder } from '../automate/record'
import { performAction, runKept, stopAction } from '../automate/run'
import { useApprovals, resolveApproval } from './approvals'
import { ensureClaudeExecutor } from './executor'

registerActions()
registerAutomateActions()
ensureClaudeExecutor()

const wait = (ms = 0) => new Promise((r) => setTimeout(r, ms))
const doc = () => useDoc.getState(), wb = () => doc().workbook, home = () => wb().sheets[0]
const dialog = () => useUi.getState().dialog as { type: string; message?: string; title?: string; onResult?: (b: string) => void } | null
const click = (b: string) => { const d = dialog()!; useUi.getState().closeDialog(); d.onResult?.(b) }
let n = 0
/** What Claude gets back. */
async function tool(name: string, args: Record<string, unknown>, deadline = 60_000): Promise<Record<string, unknown> & { error?: string }> {
  const requestId = `r${++n}`
  await ask({ requestId, sessionId: 's', tool: name, args, deadline: Date.now() + deadline })
  const a = answers.find((x) => x.requestId === requestId) as { result?: Record<string, unknown>; error?: string }
  return a.error === undefined ? a.result! : { error: a.error }
}
const until = async (what: () => unknown) => { for (let i = 0; i < 400 && !what(); i++) await wait(5); expect(what()).toBeTruthy() }
const step = (range: string, value: unknown) => ({ tool: 'write_range', args: { range, values: [[value]] } })
const act = (name: string, steps: unknown[], more: object = {}): SavedAction => parseAction({ name, steps, ...more })
/** An action in the workbook that the user of this computer has never seen. */
const foreign = (a: SavedAction) => docCall(wb(), 'cmd', 'saveAction', core.saveAction as never, [a])
beforeEach(async () => {
  store.clear(); disk.clear(); granted.clear(); answers.length = 0; reads.length = 0; hold = null
  useLibrary.setState({ actions: [] })
  useUi.setState({ dialog: null, editing: null })
  doc().setWorkbook(new Workbook())
  await wait(5)
})
let go = () => {}
afterEach(() => { go(); useUi.setState({ dialog: null }) })

describe('data_source', () => {
  const file = 'C:/d/sales.csv', source = { kind: 'file', path: file }
  beforeEach(() => { disk.set(file, 'City,Units\nBasel,3\nRome,4\n') })

  it('asks the user before it reads, and reads nothing when they say no', async () => {
    const going = tool('data_source', { action: 'create', name: 'Sales', source, loadTo: 'A1' })
    await until(dialog)
    expect(dialog()!.message).toContain('sales.csv')
    click('Cancel')
    expect((await going).error).toMatch(/did not allow/)
    expect(reads).toEqual([])
    expect(granted.size).toBe(0)
    expect(wb().props.queries ?? []).toEqual([])
  })
  it('makes, lists, changes, refreshes and deletes a query', async () => {
    const going = tool('data_source', { action: 'create', name: 'Sales', source, loadTo: 'B2' })
    await until(dialog); click('Allow')
    const made = await going
    expect(made).toMatchObject({ message: expect.stringContaining('Loaded 2 rows'), range: 'B2:C4', columns: [{ name: 'City', type: expect.anything() }, { name: 'Units' }] })
    expect(home().getValue(3, 2)).toBe(4)
    const { queries } = await tool('data_source', { action: 'list' }) as { queries: Record<string, unknown>[] }
    expect(queries).toEqual([expect.objectContaining({ name: 'Sales', allowed: true, loadedTo: expect.objectContaining({ range: 'B2:C4' }) })])
    expect(JSON.stringify(queries)).not.toContain('tableId')

    disk.set(file, 'City,Units\nBasel,30\n')
    expect((await tool('data_source', { action: 'refresh', name: 'sales' })).message).toContain('Refreshed Sales')
    expect(home().getValue(2, 2)).toBe(30)
    expect((await tool('undo', {})).error).toBeUndefined()
    expect(home().getValue(3, 2)).toBe(4)

    expect((await tool('data_source', { action: 'update', name: 'Sales', newName: 'Turnover', everyMinutes: 5, steps: [{ op: 'headers' }, { op: 'select', columns: ['City'] }] })).columns).toHaveLength(1)
    expect(wb().props.queries![0]).toMatchObject({ name: 'Turnover', every: 5 })
    const joined = await tool('data_source', { action: 'create', name: 'Again', source: { kind: 'query', query: 'turnover' }, steps: [{ op: 'append', queries: ['Turnover'] }] })
    expect(joined.totalRows).toBe(2)
    const gone = tool('data_source', { action: 'delete', name: 'Again' })
    await until(() => useApprovals.getState().items.length)
    expect(useApprovals.getState().items[0].description).toContain('delete the query Again')
    resolveApproval(useApprovals.getState().items[0].id, true)
    expect((await gone).message).toContain('Deleted')
  })
  it('previews without changing anything, and explains what is wrong', async () => {
    granted.add(`file:${file}`); doc().setWorkbook(new Workbook()); await wait(5)
    const p = await tool('data_source', { action: 'preview', source })
    expect(p).toMatchObject({ totalRows: 2, rows: [['Basel', 3], ['Rome', 4]] })
    expect(wb().canUndo).toBe(false)
    expect((await tool('data_source', { action: 'preview', source, steps: [{ op: 'eval', code: 'x' }] })).error).toContain('Step 1 (eval)')
    expect((await tool('data_source', { action: 'preview', source: { kind: 'web', url: 'https://me:secret@x.com' } })).error).toContain('password')
    expect((await tool('data_source', { action: 'preview', source: { kind: 'web', url: 'file:///etc/passwd' } })).error).toContain('http')
    expect((await tool('data_source', { action: 'refresh', name: 'none' })).error).toContain('There is no query')
  })
  it('does not wait for the user longer than the call may take, and leaves the question open', async () => {
    const r = await tool('data_source', { action: 'preview', source }, 1700)
    expect(r.error).toContain('has not answered yet')
    expect(dialog()?.type).toBe('message')
    click('Allow'); await wait(5)
    expect((await tool('data_source', { action: 'preview', source })).totalRows).toBe(2)
  })
})

describe('action', () => {
  const definition = { name: 'Header', inputs: [{ name: 'Title', type: 'text' }], steps: [step('A1', '{Title}'), { tool: 'format_range', args: { range: 'A1', style: { font: { bold: true } } } }] }
  it('saves into the workbook, runs as one undo step after the user agreed, and can be undone', async () => {
    expect((await tool('action', { action: 'help' })).placeholders).toBeTruthy()
    expect((await tool('action', { action: 'save', definition })).inWords).toHaveLength(2)
    expect((await tool('action', { action: 'list' })).items).toEqual([expect.objectContaining({ name: 'Header', place: 'workbook', steps: 2 })])
    expect(await isAllowed(findAction('Header')!)).toBe(false)
    const no = tool('action', { action: 'run', name: 'header', values: { title: 'Q1' } })
    await until(() => useApprovals.getState().items.length)
    expect(useApprovals.getState().items[0].description).toContain('Format A1: bold')
    resolveApproval(useApprovals.getState().items[0].id, false)
    expect((await no).error).toContain('declined')
    const yes = tool('action', { action: 'run', name: 'header', values: { title: 'Q1' } })
    await until(() => useApprovals.getState().items.length)
    resolveApproval(useApprovals.getState().items[0].id, true)
    expect((await yes).message).toContain('one undo step')
    expect(home().getValue(0, 0)).toBe('Q1')
    // Known now: no question.
    expect((await tool('action', { action: 'run', name: 'Header', values: { Title: 'Q2' } })).message).toContain('Ran')
    await tool('undo', {})
    expect(home().getValue(0, 0)).toBe('Q1')
    expect((await tool('action', { action: 'run', name: 'Header' })).error).toContain('Title (text)')
    expect((await tool('action', { action: 'run', name: 'Header', values: { x: 1 } })).error).toContain('no input')
  })
  it('refuses definitions that are not valid, and asks before it keeps one in the app', async () => {
    expect((await tool('action', { action: 'save', definition: { name: 'x', steps: [{ tool: 'eval', args: {} }] } })).error).toContain('cannot be a step')
    expect((await tool('action', { action: 'save', definition: { name: 'x', steps: [{ tool: 'action', args: { action: 'run', name: 'x' } }] } })).error).toBeTruthy()
    const save = tool('action', { action: 'save', place: 'app', definition })
    await until(() => useApprovals.getState().items.length)
    expect(useApprovals.getState().items[0].description).toContain('for all workbooks')
    resolveApproval(useApprovals.getState().items[0].id, true)
    await save
    expect(JSON.parse(store.get('cellar.actions')!).actions[0].name).toBe('Header')
  })
})

describe('actions in the window', () => {
  it('asks before the first run of an action that came with the workbook, and again when it changes', async () => {
    await foreign(act('Theirs', [step('A1', 1)]))
    await runKept(findAction('Theirs')!)
    expect(dialog()?.type).toBe('actionRun')
    expect(home().getValue(0, 0)).toBeNull()
    await allowAction(findAction('Theirs')!.action)
    useUi.setState({ dialog: null })
    await runKept(findAction('Theirs')!)
    expect(home().getValue(0, 0)).toBe(1)
    const { action } = findAction('Theirs')!
    await foreign({ ...action, steps: [step('A1', 2)] })
    expect(await isAllowed(findAction('Theirs')!)).toBe(false)
  })
  it('refreshes data as a step, only with the consent of the user, all or nothing', async () => {
    const file = 'C:/d/p.csv'
    disk.set(file, 'P\n5\n')
    const id = await docCall<string>(wb(), 'cmd', 'saveQuery', core.saveQuery as never, [{ name: 'Prices', source: { kind: 'file', path: file, content: { as: 'csv' } }, steps: [{ op: 'headers' }] }])
    await docCall(wb(), 'cmd', 'loadQuery', core.loadQuery as never, [id, { columns: [{ name: 'P', type: 'number' }], rows: [[1]] }, { sheetId: home().id, row: 0, col: 0 }])
    const a = act('Update', [step('C1', 'before'), { tool: 'data_source', args: { action: 'refresh' } }, step('C2', 'after')])
    await keepAction(a, 'app')
    const no = performAction(a, {}, 'user').catch((e: Error) => e.message)
    await until(dialog); click('Cancel')
    expect(await no).toContain('not allowed')
    expect(home().getValue(0, 2)).toBeNull()
    const yes = performAction(a, {}, 'user')
    await until(dialog); click('Allow')
    expect((await yes).changed).toBe(true)
    await wait(5)
    expect([home().getValue(1, 0), home().getValue(0, 2), home().getValue(1, 2)].map(String)).toEqual(['5', 'before', 'after'])
    run('edit.undo'); await wait(5)
    expect([home().getValue(1, 0), home().getValue(0, 2), home().getValue(1, 2)]).toEqual([1, null, null])
    disk.delete(file)
    await expect(performAction(a, {}, 'user')).rejects.toThrow(/Step 2 .*not found/)
    expect(home().getValue(0, 2)).toBeNull()
  })
  it('can be stopped, and refuses edits and another action meanwhile', async () => {
    const file = 'C:/d/p.csv'
    disk.set(file, 'P\n5\n')
    const id = await docCall<string>(wb(), 'cmd', 'saveQuery', core.saveQuery as never, [{ name: 'Prices', source: { kind: 'file', path: file, content: { as: 'csv' } }, steps: [{ op: 'headers' }] }])
    await docCall(wb(), 'cmd', 'loadQuery', core.loadQuery as never, [id, { columns: [{ name: 'P', type: 'number' }], rows: [[1]] }, { sheetId: home().id, row: 0, col: 0 }])
    granted.add(`file:${file}`)
    hold = new Promise((r) => { go = r })
    const a = act('Slow', [step('C1', 'x'), { tool: 'data_source', args: { action: 'refresh', name: 'Prices' } }])
    const going = performAction(a, {}, 'user').catch((e: Error) => e.message)
    await until(() => dialog()?.type === 'message' || reads.length)
    if (dialog()?.type === 'message') { click('Allow'); await until(() => reads.length) }
    expect(run('format.bold')).toBe(false)
    await expect(performAction(a, {}, 'user')).rejects.toThrow(/still running/)
    await until(() => dialog()?.type === 'actionProgress')
    stopAction()
    go()
    expect(await going).toContain('stopped')
    await wait(5)
    expect(home().getValue(0, 2)).toBeNull()
    expect(run('format.bold')).toBe(true)
  })
  it('runs from a button by its macro name, a shortcut, and says when the action is not here', async () => {
    const kept = await keepAction(act('Mark', [step('{cell}', 'x')], { shortcut: 'Mod+Shift+J' }), 'app')
    expect(runMacro('[0]!Module1.Hello')).toBe(false)
    expect(runMacro(actionMacro(kept.id).replace('[0]!', ''))).toBe(true)
    await until(() => home().getValue(0, 0) === 'x')
    expect(runMacro(actionMacro('gone'))).toBe(true)
    expect(dialog()?.message).toContain('neither in this workbook')
    expect(shortcutProblem('Mod+Shift+J')).toContain('Mark')
    expect(shortcutProblem('Mod+Shift+J', kept.id)).toBeNull()
    expect(shortcutProblem('Mod+Shift+S')).toContain('Save As')
    expect(shortcutProblem('Mod+Shift+K')).toContain('taken')
  })
  it('opens a recording in the editor, with what is missing', async () => {
    startRecording()
    await docCall(wb(), 'cmd', 'setCellInput', core.setCellInput as never, [home().id, 0, 0, '7'])
    await docCall(wb(), 'cmd', 'protectSheet', core.protectSheet as never, [home().id])
    await wait(5)
    await finishRecording()
    expect(useUi.getState().dialog).toMatchObject({ type: 'actionEditor', cannot: [expect.stringContaining('password')], draft: { steps: [{ tool: 'write_range' }] } })
  })
  it('records what Claude does meanwhile, but not what it only looks at', async () => {
    startRecording()
    await tool('read_range', { range: 'A1:B2' })
    await tool('write_range', { range: 'B2', values: [[4]] })
    await wait(5)
    expect(useRecorder.getState().slots.flatMap((s) => s.steps.map((x) => x.tool))).toEqual(['write_range'])
    expect(useRecorder.getState().slots.some((s) => s.cannot)).toBe(false)
  })
  it('imports a file into the editor, with a free name and never the ids of the file', async () => {
    const mine = await keepAction(act('Mark', [step('A1', 1)]), 'app')
    await takeFile({ size: 10, name: 'x', text: async () => exportActions([mine]) })
    expect(useUi.getState().dialog).toMatchObject({ type: 'actionEditor', draft: { name: 'Mark (2)' } })
    expect((useUi.getState().dialog as unknown as { draft: { id?: string } }).draft.id).toBeUndefined()
    await expect(takeFile({ size: 10, name: 'x', text: async () => '{"format":"other"}' })).rejects.toThrow(/does not contain/)
  })
  it('sets a library that cannot be read aside, and refuses names and numbers that are too many', async () => {
    store.set('cellar.actions', '{broken')
    await keepAction(act('One', [step('A1', 1)]), 'app')
    expect(store.get('cellar.actions.unreadable')).toBe('{broken')
    await expect(keepAction(act('one', [step('A1', 1)]), 'app')).rejects.toThrow(/already/)
    const big = (name: string) => act(name, Array.from({ length: 30 }, () => step('A1', 'z'.repeat(30_000))))
    await keepAction(big('Big'), 'app')
    await keepAction(big('Big 2'), 'app')
    await expect(keepAction(big('Big 3'), 'app').then(() => 'kept')).rejects.toThrow(/Too many/)
    expect(listActions().map((k) => k.action.name)).toEqual(['Big', 'Big 2', 'One'])
  })
  it('leaves nothing half done when the workbook is replaced while it runs', async () => {
    const a = act('Slow', [step('A1', 1), { tool: 'data_source', args: { action: 'refresh' } }, step('A2', 1)])
    const going = performAction(a, {}, 'user').catch((e: Error) => e.message)
    doc().setWorkbook(new Workbook())
    await expect(going).resolves.toBeTruthy()
    await docOp('actionCancel')
    expect(home().getValue(1, 0)).toBeNull()
  })
})

describe('version_history', () => {
  const PATH = 'C:\\Data\\Budget.xlsx'
  /** The workbook, saved a while ago with other contents. */
  async function saved(): Promise<void> {
    const old = new Workbook()
    core.setRangeInputs(old, old.sheets[0].id, { row: 0, col: 0 }, [['old', 'x'.repeat(400)], [1, null]] as never)
    core.addSheet(old, 'Plan')
    kept = [{ info: { id: 'v', savedAt: 1e12, size: 1, hash: '', kind: 'save', name: 'Before' }, bytes: await exportXlsx(old) }]
    doc().markSaved(PATH)
    await tool('write_range', { range: 'A1', values: [['new']] })
  }
  it('has nothing to say about a workbook without a file', async () => {
    expect((await tool('version_history', { action: 'list' })).error).toMatch(/not saved/)
  })
  it('lists, compares and names versions', async () => {
    await saved()
    expect(await tool('version_history', { action: 'list' })).toEqual({ versions: [{ id: 'v', savedAt: '2001-09-09T01:46:40.000Z', kind: 'save', name: 'Before' }] })
    const r = await tool('version_history', { action: 'compare', id: 'v' }) as { cells: number; sheets: { name: string; change: string; changes?: { cell: string; then: string; now: string }[] }[] }
    expect(r.cells).toBe(3)
    expect(r.sheets.find((s) => s.changes)!.changes![0]).toEqual({ cell: 'A1', then: 'old', now: 'new' })
    expect(r.sheets.find((s) => s.changes)!.changes![1].then).toHaveLength(201)
    expect(r.sheets.find((s) => s.name === 'Plan')!.change).toBe('only in the version')
    expect((await tool('version_history', { action: 'compare', id: 'nope' })).error).toMatch(/Call list/)
    expect((await tool('version_history', { action: 'save' })).error).toMatch(/name is required/)
    expect(await tool('version_history', { action: 'save', name: 'Mine' })).toMatchObject({ message: expect.stringContaining('Mine') })
    expect(kept[0].info.name).toBe('Mine')
  })
  it('restores only what the user says yes to', async () => {
    await saved()
    const no = tool('version_history', { action: 'restore', id: 'v' })
    await until(() => dialog()?.type === 'message')
    expect(dialog()!.message).toMatch(/Claude proposes/)
    expect(home().getValue(0, 0)).toBe('new')
    click('Cancel')
    expect(await no).toMatchObject({ restored: false })
    expect([home().getValue(0, 0), wb().sheets.length]).toEqual(['new', 1])
    const sheet = tool('version_history', { action: 'restore', id: 'v', sheet: 'Plan' })
    await until(() => dialog()?.type === 'message')
    click('Restore')
    expect(await sheet).toMatchObject({ restored: true })
    expect(wb().sheets.map((s) => s.name)).toContain('Plan')
    const all = tool('version_history', { action: 'restore', id: 'v' })
    await until(() => dialog()?.type === 'message')
    click('Restore')
    expect(await all).toMatchObject({ restored: true })
    expect([home().getValue(0, 0), doc().dirty, doc().filePath, kept.length]).toEqual(['old', true, PATH, 2])
  })
  it('does not wait for the user longer than the call may take', async () => {
    await saved()
    expect((await tool('version_history', { action: 'restore', id: 'v' }, 1600)).error).toMatch(/not answered yet/)
    click('Cancel')
    await wait(5)
    expect(home().getValue(0, 0)).toBe('new')
  })
})

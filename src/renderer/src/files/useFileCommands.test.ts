import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({
  cleanup: undefined as (() => void) | undefined,
  state: {} as any,
  command: undefined as ((cmd: any) => void) | undefined,
  dirty: undefined as ((query: any) => void) | undefined,
  open: undefined as ((path: string) => void) | undefined,
  exportXlsx: vi.fn(), importXlsx: vi.fn(), exportCsv: vi.fn(),
  loading: null as null | { path: string; cancel: () => void },
  opened: [] as string[]
}))
vi.mock('react', () => ({ useRef: (value: unknown) => ({ current: value }), useEffect: (effect: () => (() => void) | void) => { mock.cleanup = effect() || undefined } }))
vi.mock('@renderer/state/doc', () => ({ useDoc: { getState: () => mock.state, setState: (v: any) => Object.assign(mock.state, v), subscribe: () => () => {} } }))
vi.mock('@core/io/xlsx', () => ({ exportXlsx: mock.exportXlsx, importXlsx: mock.importXlsx }))
vi.mock('@renderer/windows/fileWindows', () => ({ noteWindows: async () => {}, showAsSaved: () => {} }))
vi.mock('@core/io/csv', () => ({ exportCsv: mock.exportCsv, importCsv: vi.fn() }))
// A progressive open that stays loading until it is cancelled.
vi.mock('./openWorkbook', () => ({
  isDocumentLoading: () => mock.loading !== null,
  cancelOpen: () => mock.loading?.cancel(),
  openXlsxProgressive: (_bytes: unknown, name: string) => new Promise(resolve => {
    mock.opened.push(name)
    mock.loading = { path: name, cancel: () => { mock.loading = null; resolve(null) } }
  })
}))
import { useFileCommands } from './useFileCommands'
import { useUi } from '../state/ui'

let api: any
const flush = async () => { for (let i = 0; i < 8; i++) await new Promise(resolve => setImmediate(resolve)) }
beforeEach(() => {
  vi.clearAllMocks()
  mock.loading = null
  mock.opened = []
  const markSaved = vi.fn((filePath: string) => Object.assign(mock.state, { filePath, dirty: false }))
  mock.state = { workbook: { id: 'wb' }, filePath: '/test/Book.xlsx', dirty: true, version: 0, activeSheetId: 'sheet', markSaved, setWorkbook: vi.fn() }
  mock.exportXlsx.mockResolvedValue(new Uint8Array([1, 2, 3]))
  mock.importXlsx.mockResolvedValue({ id: 'imported' })
  mock.exportCsv.mockReturnValue('\uFEFFx\r\n')
  api = {
    files: { save: vi.fn().mockResolvedValue('/test/Book.xlsx'), saveAsDialog: vi.fn().mockResolvedValue('/test/Other.xlsx'), read: vi.fn().mockResolvedValue(new Uint8Array([1])), openDialog: vi.fn(), exportCsv: vi.fn(), pathForFile: vi.fn() },
    app: {
      onCommand: (cb: any) => { mock.command = cb; return vi.fn() },
      onDirtyQuery: (cb: any) => { mock.dirty = cb; return vi.fn() },
      onOpenFile: (cb: any) => { mock.open = cb; return vi.fn() },
      setTitle: vi.fn(), respondDirtyQuery: vi.fn(), showError: vi.fn().mockResolvedValue(undefined), confirmReplace: vi.fn().mockResolvedValue(true), close: vi.fn(), newWindow: vi.fn()
    }
  }
  const win = Object.assign(new EventTarget(), { api })
  vi.stubGlobal('window', win)
})
afterEach(() => { mock.cleanup?.(); mock.cleanup = undefined; vi.unstubAllGlobals() })

describe('renderer file command coordination', () => {
  it('shows a non-blocking long-cell notice from the trusted preload message', () => {
    useFileCommands()
    const event = new Event('message')
    Object.defineProperties(event, { source: { value: window }, data: { value: { cellarIoSaveNotice: "Saved without truncating 'Sheet1'!D3" } } })
    window.dispatchEvent(event)
    expect(useUi.getState().status).toBe("Saved without truncating 'Sheet1'!D3")
    expect(api.app.showError).not.toHaveBeenCalled()
  })
  it('is inert without an Electron bridge', () => {
    ;(window as any).api = undefined
    expect(() => useFileCommands()).not.toThrow()
  })
  it('awaits editor commit, saves bytes and only then marks the document clean', async () => {
    const before = vi.fn().mockResolvedValue(true)
    useFileCommands({ beforeFileAction: before })
    mock.command!('file.save')
    await flush()
    expect(before).toHaveBeenCalledOnce()
    expect(api.files.save).toHaveBeenCalledWith(new Uint8Array([1, 2, 3]), '/test/Book.xlsx')
    expect(mock.state.markSaved).toHaveBeenCalledWith('/test/Book.xlsx')
    expect(mock.state.dirty).toBe(false)
  })
  it('never clears dirty for edits made while a save is in flight', async () => {
    let finish!: (path: string) => void
    api.files.save.mockReturnValue(new Promise(resolve => { finish = resolve }))
    useFileCommands()
    mock.command!('file.save')
    await flush()
    mock.state.version++
    finish('/test/Book.xlsx')
    await flush()
    expect(mock.state.markSaved).not.toHaveBeenCalled()
    expect(mock.state.dirty).toBe(true)
  })
  it('keeps cancellation cleanly distinct from success and converts CSV Save into XLSX Save As', async () => {
    mock.state.filePath = '/test/Data.csv'
    api.files.saveAsDialog.mockResolvedValue(null)
    useFileCommands()
    mock.command!('file.save')
    await flush()
    expect(api.files.saveAsDialog).toHaveBeenCalledWith('/test/Data.xlsx')
    expect(api.files.save).not.toHaveBeenCalled()
    expect(mock.state.markSaved).not.toHaveBeenCalled()
  })
  it('reports uncommitted validation-blocked edits as dirty and refuses Save-and-close', async () => {
    mock.state.dirty = false
    useFileCommands({ beforeFileAction: () => false })
    mock.dirty!({ id: 'query', action: 'query' })
    mock.dirty!({ id: 'save', action: 'save' })
    await flush()
    expect(api.app.respondDirtyQuery).toHaveBeenCalledWith('query', { dirty: true, revision: mock.state.version })
    expect(api.app.respondDirtyQuery).toHaveBeenCalledWith('save', { dirty: false, saved: false, revision: mock.state.version })
    expect(api.files.save).not.toHaveBeenCalled()
  })
  it('asks main to confirm replacement before switching the workbook', async () => {
    api.app.confirmReplace.mockResolvedValue(false)
    useFileCommands()
    mock.open!('/test/Incoming.xlsx')
    await flush()
    // Confirmation comes first now (the document is replaced as soon as its first screen loads).
    expect(api.app.confirmReplace).toHaveBeenCalledOnce()
    expect(mock.importXlsx).not.toHaveBeenCalled()
    expect(mock.state.setWorkbook).not.toHaveBeenCalled()
  })

  it('opening another file while one is loading cancels the load in progress', async () => {
    useFileCommands()
    mock.open!('/test/First.xlsx')
    await flush()
    expect(mock.opened).toEqual(['First.xlsx'])
    // A second open (path known) supersedes it instead of waiting behind it.
    mock.open!('/test/Second.xlsx')
    await flush()
    expect(mock.opened).toEqual(['First.xlsx', 'Second.xlsx'])
    expect(mock.loading?.path).toBe('Second.xlsx')
    // File › Open while loading: the dialog runs first; cancelling the dialog keeps the load going.
    api.files.openDialog.mockResolvedValueOnce(null)
    mock.command!('file.open')
    await flush()
    expect(mock.loading?.path).toBe('Second.xlsx')
    api.files.openDialog.mockResolvedValueOnce('/test/Third.xlsx')
    mock.command!('file.open')
    await flush()
    expect(mock.opened).toEqual(['First.xlsx', 'Second.xlsx', 'Third.xlsx'])
    mock.loading?.cancel()
  })
})

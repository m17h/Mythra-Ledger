import { beforeEach, afterAll, describe, expect, it, vi } from 'vitest'
import { EventEmitter } from 'node:events'
import { mkdtempSync } from 'node:fs'
import { readFile, rm, chmod, writeFile, readdir } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

const mock = vi.hoisted(() => ({
  handlers: new Map<string, (...args: any[]) => any>(),
  listeners: new Map<string, (...args: any[]) => any>(),
  windows: new Map<object, any>(),
  userData: '',
  message: vi.fn(), save: vi.fn(), open: vi.fn(), recent: vi.fn()
}))
vi.mock('electron', () => ({
  app: { getPath: () => mock.userData, addRecentDocument: mock.recent },
  BrowserWindow: { fromWebContents: (contents: object) => mock.windows.get(contents) },
  dialog: { showMessageBox: mock.message, showSaveDialog: mock.save, showOpenDialog: mock.open },
  ipcMain: { handle: (channel: string, fn: (...args: any[]) => any) => mock.handlers.set(channel, fn), on: (channel: string, fn: (...args: any[]) => any) => mock.listeners.set(channel, fn) }
}))
import { attachSession, commandInWindow, confirmDiscard, validateDiscardApproval, getRecentFiles, openInWindow, registerFileIpc, loadRecentFiles, supportedFile } from './session'

let nextId = 1
class FakeWindow extends EventEmitter {
  id = nextId++
  dirty = false
  revision = 0
  saved = true
  destroyed = false
  title = ''
  sent: [string, any][] = []
  webContents = {
    mainFrame: { url: 'app://cellar/index.html' }, isDestroyed: () => false,
    send: (channel: string, data: any) => {
      this.sent.push([channel, data])
      if (channel === 'app:dirty-query') queueMicrotask(() => mock.listeners.get('app:dirty-response')!(this.event(), data.id, { dirty: data.action === 'save' ? !this.saved : this.dirty, saved: data.action === 'save' && this.saved, revision: this.revision }))
    }
  }
  constructor() { super(); mock.windows.set(this.webContents, this); attachSession(this as any) }
  event() { return { sender: this.webContents, senderFrame: this.webContents.mainFrame } }
  isMinimized() { return false }
  show() {}
  focus() {}
  isDestroyed() { return this.destroyed }
  setTitle(value: string) { this.title = value }
  close() { this.destroyed = true; this.emit('closed') }
  ready() { mock.listeners.get('app:files-ready')!(this.event()) }
}
const root = mkdtempSync(join(tmpdir(), 'cellar-io-'))
mock.userData = root
registerFileIpc(() => new FakeWindow() as any)
beforeEach(() => { mock.message.mockReset().mockResolvedValue({ response: 2 }); mock.save.mockReset(); mock.open.mockReset() })
afterAll(async () => { await rm(root, { recursive: true, force: true }) })

describe('main process file/lifecycle IPC', () => {
  it('binds discard consent to the renderer revision, including dirty Don’t Save consent', async () => {
    const win = new FakeWindow(); win.ready(); win.dirty = true
    mock.message.mockResolvedValue({ response: 1 })
    expect(await confirmDiscard(win as any)).toBe(true)
    expect(await validateDiscardApproval(win as any)).toBe(true)
    win.revision++
    expect(await validateDiscardApproval(win as any)).toBe(false)
    win.close()
  })
  it('buffers OS opens until the hook is ready', () => {
    const win = new FakeWindow(), path = join(root, 'Open.xlsx')
    openInWindow(win as any, path)
    commandInWindow(win as any, 'file.open')
    expect(win.sent).toEqual([])
    win.ready()
    expect(win.sent).toContainEqual(['app:open-file', path])
    expect(win.sent).toContainEqual(['app:command', 'file.open'])
    win.close()
  })
  it('asks the renderer, allowing clean closes and canceling dirty closes', async () => {
    const win = new FakeWindow(); win.ready()
    expect(await confirmDiscard(win as any)).toBe(true)
    win.dirty = true
    expect(await confirmDiscard(win as any)).toBe(false)
    expect(mock.message).toHaveBeenCalledOnce()
    win.close()
  })
  it('only permits Save-and-close after the renderer confirms a successful clean save', async () => {
    const win = new FakeWindow(); win.ready(); win.dirty = true
    mock.message.mockResolvedValue({ response: 0 })
    win.saved = false
    expect(await confirmDiscard(win as any)).toBe(false)
    win.saved = true
    expect(await confirmDiscard(win as any)).toBe(true)
    win.close()
  })
  it('allows explicit Don’t Save, and shares concurrent discard prompts', async () => {
    const win = new FakeWindow(); win.ready(); win.dirty = true
    mock.message.mockResolvedValue({ response: 1 })
    expect(await Promise.all([confirmDiscard(win as any), confirmDiscard(win as any)])).toEqual([true, true])
    expect(mock.message).toHaveBeenCalledOnce()
    win.close()
  })
  it('does not accept another window’s dirty response', async () => {
    const win = new FakeWindow(), other = new FakeWindow(); win.ready(); win.dirty = true
    const original = win.webContents.send
    win.webContents.send = (channel, query) => {
      if (channel === 'app:dirty-query') {
        mock.listeners.get('app:dirty-response')!(other.event(), query.id, { dirty: false })
        original(channel, query)
      }
    }
    expect(await confirmDiscard(win as any)).toBe(false)
    win.close(); other.close()
  })
  it('writes atomically, can overwrite, reads serializable bytes, tracks recents, and honors save cancellation', async () => {
    const win = new FakeWindow(), path = join(root, 'Workbook.xlsx')
    await loadRecentFiles(() => {})
    const save = mock.handlers.get('files:save')!, read = mock.handlers.get('files:read')!
    expect(await save(win.event(), new Uint8Array([1, 2]), path)).toBe(path)
    expect(await save(win.event(), new Uint8Array([3, 4]), path)).toBe(path)
    expect([...await readFile(path)]).toEqual([3, 4])
    expect([...await read(win.event(), path)]).toEqual([3, 4])
    expect(getRecentFiles()[0]).toBe(path)
    mock.save.mockResolvedValue({ canceled: true })
    expect(await save(win.event(), new Uint8Array([5]))).toBeNull()
    await expect(save(win.event(), new Uint8Array([5]), join(root, 'no.exe'))).rejects.toThrow('Unsupported')
    await expect(read(win.event(), 'relative.xlsx')).rejects.toThrow('absolute')
    win.close()
  })
  it('reads and saves macro workbooks, opens templates and other formats but never saves over one, and offers both workbook types', async () => {
    const win = new FakeWindow(), path = join(root, 'Tool.xlsm')
    const save = mock.handlers.get('files:save')!, read = mock.handlers.get('files:read')!, saveAs = mock.handlers.get('files:save-as-dialog')!
    expect(await save(win.event(), new Uint8Array([1, 2]), path)).toBe(path)
    expect([...await read(win.event(), path)]).toEqual([1, 2])
    for (const name of ['Form.xltx', 'Form.xltm', 'Old.xls', 'Old.xlt', 'Big.xlsb', 'Open.ods', 'Open.ots']) {
      await writeFile(join(root, name), new Uint8Array([7]))
      expect([...await read(win.event(), join(root, name))]).toEqual([7])
      await expect(save(win.event(), new Uint8Array([8]), join(root, name))).rejects.toThrow('Unsupported')
    }
    mock.save.mockResolvedValue({ canceled: false, filePath: join(root, 'New') })
    expect(await saveAs(win.event(), path)).toBe(join(root, 'New.xlsm'))
    expect(mock.save.mock.lastCall!.at(-1).filters.map((f: any) => f.extensions[0])).toEqual(['xlsm', 'xlsx'])
    expect(await saveAs(win.event(), join(root, 'Old.xlsx'))).toBe(join(root, 'New.xlsx'))
    expect(mock.save.mock.lastCall!.at(-1).filters.map((f: any) => f.extensions[0])).toEqual(['xlsx', 'xlsm'])
    for (const f of ['a.xlsx', 'a.XLSM', 'a.xltx', 'a.xltm', 'a.xls', 'a.XLSB', 'a.ods', 'a.csv', 'a.tsv']) expect(supportedFile(f)).toBe(true)
    for (const f of ['a.xlw', 'a.odt', 'xls', 'xlsx', 'a.xls.exe', 'a.xlsx.exe']) expect(supportedFile(f)).toBe(false)
    win.close()
  })
  it('sets document title from serializable state, and rejects subframe IPC', () => {
    const win = new FakeWindow()
    mock.listeners.get('app:document-state')!(win.event(), { path: join(root, 'Budget.xlsx'), dirty: true })
    expect(win.title).toBe('● Budget.xlsx — Mythra Ledger')
    expect(() => mock.listeners.get('app:document-state')!({ ...win.event(), senderFrame: {} }, { dirty: false })).not.toThrow()
    expect(win.title).toBe('● Budget.xlsx — Mythra Ledger')
    win.close()
  })
  it('does not overwrite read-only destinations and explains how to recover', async () => {
    const win = new FakeWindow(), path = join(root, 'ReadOnly.xlsx')
    await writeFile(path, new Uint8Array([1]))
    await chmod(path, 0o444)
    try {
      await expect(mock.handlers.get('files:save')!(win.event(), new Uint8Array([2]), path)).rejects.toThrow('read-only')
      expect([...await readFile(path)]).toEqual([1])
      expect((await readdir(root)).some(name => name.endsWith('.tmp'))).toBe(false)
    } finally { await chmod(path, 0o600); win.close() }
  })
  it('does not write CSV text over an XLSX filename selected in the dialog', async () => {
    const win = new FakeWindow(), path = join(root, 'WrongFormat.xlsx')
    await writeFile(path, new Uint8Array([7]))
    mock.save.mockResolvedValue({ canceled: false, filePath: path })
    await expect(mock.handlers.get('files:export-csv')!(win.event(), 'a,b')).rejects.toThrow('.csv')
    expect([...await readFile(path)]).toEqual([7]); win.close()
  })
  it('does not report a completed workbook write as failed when recents cannot be persisted', async () => {
    const win = new FakeWindow(), path = join(root, 'Saved.xlsx')
    const userData = mock.userData
    mock.userData = join(root, 'ReadOnly.xlsx') // a file, not a preferences directory
    try {
      expect(await mock.handlers.get('files:save')!(win.event(), new Uint8Array([9]), path)).toBe(path)
      expect([...await readFile(path)]).toEqual([9])
    } finally { mock.userData = userData; win.close() }
  })
})

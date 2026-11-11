import { app, BrowserWindow, dialog, ipcMain, type IpcMainEvent } from 'electron'
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path'
import { readFile, writeFile, rename, unlink, mkdir, stat, access } from 'node:fs/promises'
import { constants } from 'node:fs'
import { randomUUID } from 'node:crypto'
import type { DirtyQuery, DirtyResponse, DocumentState } from '../../preload/app'
import type { AppCommand } from '../../shared/appCommands'
import { ipcOwner as owner } from '../security'
import { markApprovedClose } from '../recovery'
import { registerImageIpc } from './images'

interface Session extends DocumentState { ready: boolean; pending: string[]; commands: AppCommand[]; bypassClose: boolean; checking: boolean }
const sessions = new Map<number, Session>()
const queries = new Map<string, { windowId: number; resolve: (value: DirtyResponse | null) => void }>()
const discardChecks = new Map<number, Promise<boolean>>()
let recentFiles: string[] = []
let onRecentChange = () => {}
let recentWrite = Promise.resolve()
const extensions = new Set(['.xlsx', '.csv', '.tsv'])
const filters = [{ name: 'Spreadsheets', extensions: ['xlsx', 'csv', 'tsv'] }]
const recentPath = () => join(app.getPath('userData'), 'recent-files.json')
export const getRecentFiles = () => [...recentFiles]
export const supportedFile = (path: string) => extensions.has(extname(path).toLowerCase())

function checkedPath(path: unknown, workbookOnly = false): string {
  if (typeof path !== 'string' || !isAbsolute(path) || path.includes('\0')) throw new Error('Expected an absolute file path')
  if (workbookOnly ? extname(path).toLowerCase() !== '.xlsx' : !supportedFile(path)) throw new Error('Unsupported file type')
  return resolve(path)
}
async function atomicWrite(path: string, data: Uint8Array | string): Promise<void> {
  const temp = join(dirname(path), `.${basename(path)}.${randomUUID()}.tmp`)
  try {
    const existing = await stat(path).catch(error => { if (error.code === 'ENOENT') return null; throw error })
    // POSIX rename can replace a read-only file if its directory is writable.
    // Honor the destination's permissions instead, and preserve them on replacement.
    if (existing) {
      if (process.platform !== 'win32' && (existing.mode & 0o222) === 0) throw Object.assign(new Error('Read-only file'), { code: 'EACCES' })
      await access(path, constants.W_OK)
    }
    await writeFile(temp, data, { flag: 'wx', mode: existing?.mode })
    await rename(temp, path)
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code
    const detail = code === 'EACCES' || code === 'EPERM' || code === 'EROFS'
      ? 'The file or folder is read-only, permission was denied, or another application has locked the file. Close it in Excel or choose Save As to save elsewhere.'
      : code === 'EBUSY' ? 'The file is in use. Close it in Excel or another application and try again.'
      : code === 'ENOSPC' ? 'There is not enough free disk space.'
      : error instanceof Error ? error.message : String(error)
    throw new Error(`Could not save "${path}". ${detail}`, { cause: error })
  }
  finally { await unlink(temp).catch(() => {}) }
}
export async function loadRecentFiles(changed: () => void): Promise<void> {
  onRecentChange = changed
  try { const data: unknown = JSON.parse(await readFile(recentPath(), 'utf8')); if (Array.isArray(data)) recentFiles = data.filter((p): p is string => typeof p === 'string' && isAbsolute(p) && supportedFile(p)).slice(0, 12) } catch { /* first launch */ }
}
async function addRecent(path: string) {
  recentFiles = [path, ...recentFiles.filter(p => process.platform === 'win32' ? p.toLowerCase() !== path.toLowerCase() : p !== path)].slice(0, 12)
  app.addRecentDocument(path)
  onRecentChange()
  const data = JSON.stringify(recentFiles)
  // A preferences-directory failure must not turn a successful workbook save
  // into a failed save. Serialize writes so older recents cannot win a race.
  recentWrite = recentWrite.then(async () => {
    await mkdir(app.getPath('userData'), { recursive: true })
    await atomicWrite(recentPath(), data)
  }).catch(() => {})
  await recentWrite
}
export function openInWindow(win: BrowserWindow, path: string): void {
  if (!supportedFile(path)) return
  const state = sessions.get(win.id)
  if (!state) return
  if (win.isMinimized()) win.restore()
  win.show(); win.focus()
  if (state.ready) win.webContents.send('app:open-file', path)
  else state.pending.push(path)
}
export function commandInWindow(win: BrowserWindow, command: AppCommand): void {
  const state = sessions.get(win.id)
  if (!state) return
  if (state.ready) win.webContents.send('app:command', command)
  else state.commands.push(command)
}
export function attachSession(win: BrowserWindow): void {
  sessions.set(win.id, { path: null, dirty: false, ready: false, pending: [], commands: [], bypassClose: false, checking: false })
  win.on('close', event => {
    const state = sessions.get(win.id)
    if (!state || state.bypassClose) return
    event.preventDefault()
    if (state.checking) return
    state.checking = true
    void confirmDiscard(win).then(ok => { if (ok && !win.isDestroyed()) { state.bypassClose = true; markApprovedClose(win.id); win.close() } }).catch(error => console.error('Could not close document:', error)).finally(() => { state.checking = false })
  })
  win.on('closed', () => {
    sessions.delete(win.id)
    for (const [id, query] of queries) if (query.windowId === win.id) { queries.delete(id); query.resolve(null) }
  })
}
function askRenderer(win: BrowserWindow, action: DirtyQuery['action']): Promise<DirtyResponse | null> {
  if (win.isDestroyed() || win.webContents.isDestroyed()) return Promise.resolve(null)
  return new Promise(resolve => {
    const id = randomUUID()
    // An async editor validation prompt may be running before a dirty response.
    const timer = setTimeout(() => { queries.delete(id); resolve(null) }, 120000)
    queries.set(id, { windowId: win.id, resolve: value => { clearTimeout(timer); resolve(value) } })
    win.webContents.send('app:dirty-query', { id, action } satisfies DirtyQuery)
  })
}
/** No response is never treated as permission to discard a possibly dirty workbook. */
export async function confirmDiscard(win: BrowserWindow): Promise<boolean> {
  const pending = discardChecks.get(win.id)
  if (pending) return pending
  const check = checkDiscard(win).finally(() => discardChecks.delete(win.id))
  discardChecks.set(win.id, check)
  return check
}
async function checkDiscard(win: BrowserWindow): Promise<boolean> {
  const state = sessions.get(win.id)
  if (!state) return true
  if (!state.ready && !state.dirty) return true
  const answer = await askRenderer(win, 'query')
  if (win.isDestroyed()) return true
  if (!answer) {
    await dialog.showMessageBox(win, { type: 'warning', message: 'Cellar could not check for unsaved changes.', detail: 'Please wait for the document to respond, then try again.', buttons: ['Keep Open'] })
    return false
  }
  if (!answer.dirty) return true
  const { response } = await dialog.showMessageBox(win, { type: 'warning', message: `Save changes to ${state.path ? basename(state.path) : 'Untitled'}?`, detail: 'Your changes will be lost if you do not save them.', buttons: ['Save', "Don’t Save", 'Cancel'], defaultId: 0, cancelId: 2, noLink: true })
  if (response === 2) return false
  if (response === 1) return true
  const result = await askRenderer(win, 'save')
  return result?.saved === true && result.dirty === false
}
export function bypassAllClose(): void { for (const [id, state] of sessions) { state.bypassClose = true; markApprovedClose(id) } }

export function registerFileIpc(createWindow: () => BrowserWindow): void {
  // send() has no rejection channel: silently reject untrusted frames rather
  // than throwing an uncaught exception in the main-process event loop.
  const listen = (channel: string, handler: (event: IpcMainEvent, ...args: any[]) => void) => ipcMain.on(channel, (event, ...args) => {
    try { owner(event) } catch { return }
    handler(event, ...args)
  })
  listen('app:document-state', (event, value: DocumentState) => {
    const win = owner(event), state = sessions.get(win.id)
    if (!state || !value || typeof value.dirty !== 'boolean') return
    state.path = typeof value.path === 'string' ? value.path : null; state.dirty = value.dirty
    const title = state.path ? basename(state.path) : (typeof value.title === 'string' ? value.title.slice(0, 200) : 'Untitled')
    win.setTitle(`${state.dirty ? '● ' : ''}${title} — Cellar`)
    if (process.platform === 'darwin') { win.setDocumentEdited(state.dirty); win.setRepresentedFilename(state.path ?? '') }
  })
  listen('app:files-ready', event => {
    const win = owner(event), state = sessions.get(win.id)
    if (!state) return
    state.ready = true
    for (const path of state.pending.splice(0)) win.webContents.send('app:open-file', path)
    for (const command of state.commands.splice(0)) win.webContents.send('app:command', command)
  })
  listen('app:dirty-response', (event, id: string, response: DirtyResponse) => {
    const win = owner(event), pending = queries.get(id)
    if (pending?.windowId === win.id && response && typeof response.dirty === 'boolean') { queries.delete(id); pending.resolve({ dirty: response.dirty, saved: response.saved === true }) }
  })
  listen('app:close', event => owner(event).close())
  ipcMain.handle('app:confirm-replace', event => confirmDiscard(owner(event)))
  ipcMain.handle('app:new-window', event => { owner(event); createWindow() })
  ipcMain.handle('app:show-error', async (event, message: string) => { await dialog.showMessageBox(owner(event), { type: 'error', message: 'File operation failed', detail: String(message).slice(0, 2000) }) })
  ipcMain.handle('app:print', async event => {
    const win = owner(event)
    await new Promise<void>((resolve, reject) => win.webContents.print({}, (ok, reason) => ok || reason === 'cancelled' ? resolve() : reject(new Error(reason))))
  })
  ipcMain.handle('files:open-dialog', async event => {
    const result = await dialog.showOpenDialog(owner(event), { properties: ['openFile'], filters })
    return result.canceled ? null : result.filePaths[0] ?? null
  })
  ipcMain.handle('files:read', async (event, path: string) => {
    owner(event); path = checkedPath(path)
    const bytes = new Uint8Array(await readFile(path)); await addRecent(path); return bytes
  })
  const saveDialog = async (win: BrowserWindow, suggested?: string, csv = false) => {
    const result = await dialog.showSaveDialog(win, { defaultPath: suggested || join(app.getPath('documents'), csv ? 'Untitled.csv' : 'Untitled.xlsx'), filters: [{ name: csv ? 'CSV (UTF-8)' : 'Excel Workbook', extensions: [csv ? 'csv' : 'xlsx'] }], properties: ['showOverwriteConfirmation', 'createDirectory'] })
    if (result.canceled || !result.filePath) return null
    return extname(result.filePath) ? result.filePath : result.filePath + (csv ? '.csv' : '.xlsx')
  }
  ipcMain.handle('files:save-as-dialog', (event, suggested?: string) => saveDialog(owner(event), suggested))
  ipcMain.handle('files:save', async (event, bytes: Uint8Array, path?: string) => {
    const win = owner(event)
    if (!(bytes instanceof Uint8Array)) throw new Error('Expected workbook bytes')
    const target = path ?? await saveDialog(win)
    if (!target) return null
    const valid = checkedPath(target, true)
    await atomicWrite(valid, bytes); await addRecent(valid); return valid
  })
  ipcMain.handle('files:export-csv', async (event, text: string, suggested?: string) => {
    const target = await saveDialog(owner(event), suggested, true)
    if (!target) return null
    if (typeof text !== 'string') throw new Error('Expected CSV text')
    const valid = checkedPath(target)
    if (extname(valid).toLowerCase() !== '.csv') throw new Error('CSV exports must use the .csv file extension.')
    await atomicWrite(valid, text); return valid
  })
  ipcMain.handle('files:recent', event => { owner(event); return getRecentFiles() })
  registerImageIpc()
}

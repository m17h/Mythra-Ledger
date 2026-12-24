import { app, BrowserWindow, dialog, ipcMain, type IpcMainEvent } from 'electron'
import { basename, extname, isAbsolute, join, resolve } from 'node:path'
import { readFile, mkdir } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { atomicWrite } from './atomicFile'
import { buildZip, type PackagePart } from './zipWriter'
import { validPackageParts } from './packageValidation'
import { approvePortSave, connectWindowPort, dropDocument, hostSave, IoHostError, onPortSaved, registerIoHostLifecycle } from './ioHost/client'
import { validRendererSave } from './ioHost/protocol'
import { contentHash, openedFiles } from './openedFiles'
import { noticeForBytes, noticeForParts } from './longStrings'
import type { DirtyQuery, DirtyResponse, DocumentState } from '../../preload/app'
import type { AppCommand } from '../../shared/appCommands'
import { ipcOwner as owner } from '../security'
import { markApprovedClose } from '../recovery'
import { registerImageIpc } from './images'
import { isQuitPending } from '../quitState'
import { documentLocks } from '../locks'
import { sealed } from '../crypto/sealed'
import { versions } from '../versions'
import { isOpenable, OPENABLE, WORKBOOK } from '../../shared/fileTypes'
import { announceSaved } from '../data'
import { closeInstead, documentChanged, documentWindow, finishAttached, finishOthers, isAttachedWindow, unhide } from '../windows/views'

interface Session extends DocumentState { ready: boolean; pending: string[]; commands: AppCommand[]; bypassClose: boolean; checking: boolean }
const sessions = new Map<number, Session>()
const queries = new Map<string, { windowId: number; resolve: (value: DirtyResponse | null) => void }>()
const discardChecks = new Map<number, Promise<boolean>>()
const discardApprovals = new Map<number, number>()
let recentFiles: string[] = []
let onRecentChange = () => {}
let recentWrite = Promise.resolve()
const filters = [{ name: 'Spreadsheets', extensions: OPENABLE }]
const TYPES = [{ name: 'Excel Workbook', extensions: ['xlsx'] }, { name: 'Excel Macro-Enabled Workbook', extensions: ['xlsm'] }]
const recentPath = () => join(app.getPath('userData'), 'recent-files.json')
export const getRecentFiles = () => [...recentFiles]
export const supportedFile = (path: string) => isOpenable(path)

function checkedPath(path: unknown, workbookOnly = false): string {
  if (typeof path !== 'string' || !isAbsolute(path) || path.includes('\0')) throw new Error('Expected an absolute file path')
  if (workbookOnly ? !WORKBOOK.test(path) : !supportedFile(path)) throw new Error('Unsupported file type')
  return resolve(path)
}
export { atomicWrite }
/** Validate an OOXML package sent over IPC (names are zip entry names, data are bytes). */
export const validPackage = (parts: unknown): PackagePart[] => validPackageParts(parts)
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
  if (isQuitPending()) return
  if (!supportedFile(path)) return
  // Another window on a document opens nothing: the one that has the document does.
  win = documentWindow(win)
  const state = sessions.get(win.id)
  if (!state) return
  if (win.isMinimized()) win.restore()
  win.show(); win.focus()
  if (state.ready) win.webContents.send('app:open-file', path)
  else state.pending.push(path)
}
export function commandInWindow(win: BrowserWindow, command: AppCommand): void {
  if (isQuitPending()) return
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
    void closeInstead(win).then(instead => !instead && confirmDiscard(win)).then(ok => { if (ok && !win.isDestroyed()) { state.bypassClose = true; markApprovedClose(win.id); win.close() } }).catch(error => console.error('Could not close document:', error)).finally(() => { state.checking = false })
  })
  win.on('closed', () => {
    discardApprovals.delete(win.id)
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
  if (isAttachedWindow(win)) return finishAttached(win)
  if (!state.ready && !state.dirty) { discardApprovals.set(win.id, -1); return true }
  const answer = await askRenderer(win, 'query')
  if (win.isDestroyed()) return true
  // A hidden window comes up for the question about its document.
  if (!answer || answer.dirty) unhide(win)
  if (!answer) {
    await dialog.showMessageBox(win, { type: 'warning', message: 'Mythra Ledger could not check for unsaved changes.', detail: 'Please wait for the document to respond, then try again.', buttons: ['Keep Open'] })
    return false
  }
  const approve = (revision: number | undefined) => {
    if (Number.isSafeInteger(revision) && revision! >= 0) discardApprovals.set(win.id, revision!)
    else discardApprovals.delete(win.id)
    return true
  }
  if (!answer.dirty) return approve(answer.revision)
  const { response } = await dialog.showMessageBox(win, { type: 'warning', message: `Save changes to ${state.path ? basename(state.path) : 'Untitled'}?`, detail: 'Your changes will be lost if you do not save them.', buttons: ['Save', "Don’t Save", 'Cancel'], defaultId: 0, cancelId: 2, noLink: true })
  if (response === 2) return false
  if (response === 1) return approve(answer.revision)
  const result = await askRenderer(win, 'save')
  return result?.saved === true && result.dirty === false ? approve(result.revision) : false
}
/** A missing reply/revision is not a reusable quit approval (older bridges can still close one window). */
export async function validateDiscardApproval(win: BrowserWindow): Promise<boolean> {
  const state = sessions.get(win.id)
  if (!state || win.isDestroyed() || isAttachedWindow(win)) return true
  if (!state.ready && !state.dirty) return discardApprovals.get(win.id) === -1
  const reply = await askRenderer(win, 'query')
  if (!reply || !Number.isSafeInteger(reply.revision) || reply.revision! < 0) throw new Error('Document did not provide a quit revision')
  return !!reply && reply.revision !== undefined && reply.revision === discardApprovals.get(win.id) &&
    (state.revision === undefined || state.revision === reply.revision)
}
export function bypassAllClose(): void { for (const [id, state] of sessions) { state.bypassClose = true; markApprovedClose(id) } }

/** Write a workbook: copies of the old file for its version history end before, the new one is copied after. */
async function writing<T>(path: string, password: string | undefined, write: () => Promise<T>): Promise<T> {
  await versions().hold(path)
  try { const r = await write(); void versions().saved(path, password); return r } catch (error) { versions().letGo(path); throw error }
}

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
    const path = typeof value.path === 'string' ? value.path : null
    if (value.dirty && !state.dirty && path && path === state.path && isAbsolute(path)) versions().edited(path, openedFiles.digest(win.id, path))
    state.path = path; state.dirty = value.dirty
    state.revision = Number.isSafeInteger(value.revision) && value.revision! >= 0 ? value.revision : undefined
    documentChanged(win, { path: state.path, dirty: state.dirty, title: typeof value.title === 'string' ? value.title.slice(0, 200) : undefined, ...(value.readOnly === true ? { readOnly: true } : {}) })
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
    if (pending?.windowId === win.id && response && typeof response.dirty === 'boolean') { queries.delete(id); pending.resolve({ dirty: response.dirty, saved: response.saved === true, revision: response.revision }) }
  })
  listen('app:close', event => owner(event).close())
  // What is typed in the other windows of the workbook belongs to it, and is asked about with it.
  ipcMain.handle('app:confirm-replace', async event => { const win = owner(event); return await finishOthers(win) && confirmDiscard(win) })
  ipcMain.handle('app:new-window', event => { owner(event); if (!isQuitPending()) createWindow() })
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
    const bytes = new Uint8Array(await readFile(path)); const digest = contentHash(bytes)
    openedFiles.record(owner(event).id, path, digest); void versions().opened(path, digest); await addRecent(path); return bytes
  })
  const saveDialog = async (win: BrowserWindow, suggested?: string, other?: { name: string; extension: 'csv' | 'ods' }) => {
    // The type a document has comes first: dialogs start with it.
    const macros = !other && !!suggested && /\.xlsm$/i.test(suggested)
    const result = await dialog.showSaveDialog(win, { defaultPath: suggested || join(app.getPath('documents'), `Untitled.${other?.extension ?? 'xlsx'}`), filters: other ? [{ name: other.name, extensions: [other.extension] }] : macros ? [...TYPES].reverse() : TYPES, properties: ['showOverwriteConfirmation', 'createDirectory'] })
    if (result.canceled || !result.filePath) return null
    return extname(result.filePath) ? result.filePath : result.filePath + (other ? `.${other.extension}` : macros ? '.xlsm' : '.xlsx')
  }
  ipcMain.handle('files:save-as-dialog', (event, suggested?: string) => saveDialog(owner(event), suggested))
  ipcMain.handle('files:save', async (event, bytes: Uint8Array, path?: string, lock?: unknown) => {
    const win = owner(event), encrypt = documentLocks.password(win.id, lock)
    if (!(bytes instanceof Uint8Array)) throw new Error('Expected workbook bytes')
    const target = path ?? await saveDialog(win)
    if (!target) return null
    const valid = checkedPath(target, true)
    const notice = await noticeForBytes(bytes)
    const chunks = await sealed([bytes], encrypt)
    await writing(valid, encrypt, () => atomicWrite(valid, chunks)); openedFiles.record(win.id, valid, contentHash(chunks))
    if (notice) win.webContents.send('io:save-notice', notice)
    announceSaved(valid, win.id)
    await addRecent(valid); return valid
  })
  // Uncompressed package parts from the renderer: zipped here with parallel native deflate
  // (JSZip's in-renderer DEFLATE took ~5 s for a 200k-row sheet).
  ipcMain.handle('files:save-package', async (event, parts: unknown, path?: unknown, lock?: unknown) => {
    const win = owner(event), encrypt = documentLocks.password(win.id, lock)
    const valid = validPackage(parts)
    const target = typeof path === 'string' ? path : await saveDialog(win)
    if (!target) return null
    const file = checkedPath(target, true)
    const zip = await buildZip(valid)
    const notice = await noticeForParts(valid)
    const chunks = await sealed(zip.chunks, encrypt)
    await writing(file, encrypt, () => atomicWrite(file, chunks)); openedFiles.record(win.id, file, contentHash(chunks))
    if (notice) win.webContents.send('io:save-notice', notice)
    announceSaved(file, win.id)
    await addRecent(file); return file
  })
  // Background save: the renderer sends a snapshot (skeleton parts + encoded cell blocks); the
  // io-host utility process writes it. Main validates everything and approves the destination.
  registerIoHostLifecycle()
  ipcMain.handle('files:save-host', async (event, request: unknown, path?: unknown, lock?: unknown) => {
    const win = owner(event), encrypt = documentLocks.password(win.id, lock)
    const valid = validRendererSave(request)
    const target = typeof path === 'string' ? path : await saveDialog(win)
    if (!target) return null
    const file = checkedPath(target, true)
    try {
      const result = await writing(file, encrypt, () => hostSave({ ...valid, path: file, namespace: `window:${win.id}`, encrypt }))
      if (result.sha256) openedFiles.record(win.id, file, result.sha256)
      else openedFiles.forget(win.id) // older io-host: use a snapshot, never a guessed file base
      if (result.notice) win.webContents.send('io:save-notice', result.notice)
      announceSaved(file, win.id)
      await addRecent(file)
      return { path: file, result }
    } catch (error) {
      // Typed failures the renderer recovers from (resend everything / classic fallback).
      if (error instanceof IoHostError) return { path: null, error: { code: error.code, message: error.message } }
      throw error
    }
  })
  // Direct renderer <-> io-host channel: main brokers the port and approves each destination;
  // the encoded blocks then travel without passing through main's JavaScript.
  onPortSaved((path, windowId, sha256, notice) => {
    if (windowId !== undefined) {
      if (sha256) openedFiles.record(windowId, path, sha256)
      else openedFiles.forget(windowId)
      const win = BrowserWindow.fromId?.(windowId)
      if (notice && win && !win.isDestroyed()) win.webContents.send('io:save-notice', notice)
    }
    announceSaved(path, windowId ?? -1)
    void addRecent(path)
  })
  ipcMain.handle('files:io-port', async event => connectWindowPort(owner(event)))
  ipcMain.handle('files:approve-host-save', async (event, path?: unknown, lock?: unknown) => {
    const win = owner(event), encrypt = documentLocks.password(win.id, lock)
    const target = typeof path === 'string' ? path : await saveDialog(win)
    if (!target) return null
    const file = checkedPath(target, true)
    await versions().hold(file)
    const token = await approvePortSave(win.id, file, encrypt, written => { if (written) void versions().saved(file, encrypt); else versions().letGo(file) })
    if (!token) versions().letGo(file)
    return token ? { token, path: file } : null
  })
  ipcMain.handle('files:drop-save-cache', (event, docId: unknown) => { const win = owner(event); if (typeof docId === 'string' && /^[A-Za-z0-9]{1,64}$/.test(docId)) dropDocument(`window:${win.id}:${docId}`) })
  ipcMain.handle('files:export-csv', async (event, text: string, suggested?: string) => {
    const target = await saveDialog(owner(event), suggested, { name: 'CSV (UTF-8)', extension: 'csv' })
    if (!target) return null
    if (typeof text !== 'string') throw new Error('Expected CSV text')
    const valid = checkedPath(target)
    if (extname(valid).toLowerCase() !== '.csv') throw new Error('CSV exports must use the .csv file extension.')
    await atomicWrite(valid, text); return valid
  })
  ipcMain.handle('files:export-ods', async (event, bytes: Uint8Array, suggested?: string) => {
    if (!(bytes instanceof Uint8Array)) throw new Error('Expected workbook bytes')
    const target = await saveDialog(owner(event), suggested, { name: 'OpenDocument Spreadsheet', extension: 'ods' })
    if (!target) return null
    const valid = checkedPath(target)
    if (extname(valid).toLowerCase() !== '.ods') throw new Error('OpenDocument exports must use the .ods file extension.')
    await atomicWrite(valid, bytes); return valid
  })
  ipcMain.handle('files:recent', event => { owner(event); return getRecentFiles() })
  registerImageIpc()
}

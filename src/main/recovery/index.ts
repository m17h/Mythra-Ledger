/**
 * AutoRecover (main side). The renderer periodically sends xlsx bytes of a dirty workbook; they are
 * kept in <userData>/AutoRecover, one entry per window, and removed on a clean save or a normal close.
 * After a crash/kill the next launch's first window gets the leftovers for its Document Recovery pane.
 * A window whose renderer crashes keeps its entry and, once reloaded, is offered it straight away.
 */
import { WORKBOOK } from '../../shared/fileTypes'
import { app, BrowserWindow, dialog, ipcMain } from 'electron'
import { isAbsolute, join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { ipcOwner as owner } from '../security'
import { RecoveryStore, validRecoveryId, type RecoveryInfo } from './store'
import { approvePortWrite, hostSave, IoHostError } from '../io/ioHost/client'
import { PortSnapshots } from './portSnapshots'
import { openedFiles } from '../io/openedFiles'
import { validRendererSave } from '../io/ioHost/protocol'
import { documentLocks } from '../locks'
import { encryptPackage } from '../crypto/office'
import { sealJournal } from '../crypto/journal'

const sessionId = randomUUID()
let store: RecoveryStore | null = null
/** Live window -> its current entry id. */
const entries = new Map<number, string>()
/** Windows whose renderer crashed (their entry must survive the eventual close). */
const crashed = new Set<number>()
/** New windows opened to show a recovered workbook. */
const openOnLoad = new Map<number, string>()
let claimedBy: number | null = null
/** Windows the user agreed to close (saved, nothing to save, or Don't Save). */
const approvedClose = new Set<number>()

/** Called by the close/quit flow once the user has agreed to close this window. */
export function markApprovedClose(windowId: number): void { approvedClose.add(windowId) }
let generation = 0

const getStore = () => (store ??= new RecoveryStore(join(app.getPath('userData'), 'AutoRecover')))

function entryFor(win: BrowserWindow): string {
  let id = entries.get(win.id)
  if (!id) { id = `${sessionId}-${win.id}-${++generation}`; entries.set(win.id, id) }
  return id
}

/** Entries not owned by a live window: previous sessions, and windows that crashed. */
async function recoverable(): Promise<RecoveryInfo[]> {
  const owned = new Set(entries.values())
  return (await getStore().list()).filter(e => !owned.has(e.id))
}

export function trackRecoveryWindow(win: BrowserWindow): void {
  const id = win.id
  win.webContents.on('render-process-gone', (_event, details) => {
    documentLocks.forget(id)
    if (details.reason === 'clean-exit') return
    crashed.add(id)
    // Keep the copy for recovery; the reloaded page autosaves under a new entry.
    entries.delete(id)
    if (win.isDestroyed()) return
    void dialog.showMessageBox(win, { type: 'warning', message: 'Mythra Ledger stopped working in this window.', detail: 'Your most recent AutoRecover copy is kept. Reload the window to recover it.', buttons: ['Reload', 'Close Window'], defaultId: 0, cancelId: 1, noLink: true })
      .then(({ response }) => {
        if (win.isDestroyed()) return
        if (response === 0) { claimedBy = id; win.webContents.reload() } else win.destroy()
      })
  })
  win.on('closed', () => {
    openedFiles.forget(id)
    documentLocks.forget(id)
    const entry = entries.get(id)
    entries.delete(id)
    openOnLoad.delete(id)
    if (claimedBy === id) claimedBy = null
    // Only a close the user approved (saved, or chose Don't Save) discards the copy, synchronously so a
    // quit that exits right after cannot leave it behind. Crashes, kills and OS log-off keep it.
    if (entry && approvedClose.has(id) && !crashed.has(id)) getStore().close(entry)
    crashed.delete(id)
    approvedClose.delete(id)
  })
}

async function encrypted(bytes: Uint8Array, password: string): Promise<Uint8Array> {
  const parts: Uint8Array[] = []
  for await (const part of encryptPackage([bytes], password)) parts.push(part)
  return Buffer.concat(parts)
}

export function registerRecoveryIpc(createWindow: () => BrowserWindow): void {
  // A save that was in flight when its window closed deletes what it wrote; let it finish first.
  let draining = false
  app.on('will-quit', event => {
    if (draining || !store?.busy) return
    event.preventDefault()
    draining = true
    void store.drain().finally(() => app.quit())
  })
  ipcMain.handle('recovery:save', async (event, bytes: unknown, meta: unknown, lock: unknown) => {
    const win = owner(event), password = documentLocks.password(win.id, lock)
    if (!(bytes instanceof Uint8Array)) throw new Error('Expected workbook bytes')
    const m = (meta && typeof meta === 'object' ? meta : {}) as { path?: unknown; title?: unknown }
    const path = typeof m.path === 'string' && m.path.length < 4096 ? m.path : null
    const title = typeof m.title === 'string' && m.title ? m.title.slice(0, 260) : 'Book1'
    const info = await getStore().save({ id: entryFor(win), sessionId, path, title, savedAt: Date.now() }, password === undefined ? bytes : await encrypted(bytes, password))
    return { savedAt: info.savedAt }
  })
  const metaOf = (meta: unknown) => {
    const m = (meta && typeof meta === 'object' ? meta : {}) as { path?: unknown; title?: unknown }
    return { path: typeof m.path === 'string' && m.path.length < 4096 ? m.path : null, title: typeof m.title === 'string' && m.title ? m.title.slice(0, 260) : 'Book1' }
  }
  // Incremental snapshot through the io-host (same request as a normal background save); main
  // decides the destination (the entry's file in the AutoRecover folder).
  ipcMain.handle('recovery:save-host', async (event, request: unknown, meta: unknown, lock: unknown) => {
    const win = owner(event), encrypt = documentLocks.password(win.id, lock)
    const valid = validRendererSave(request)
    const m = metaOf(meta)
    let failure: { code: string; message: string } | null = null
    const info = await getStore().saveSnapshot({ id: entryFor(win), sessionId, path: m.path, title: m.title, savedAt: Date.now() }, async path => {
      try { await hostSave({ ...valid, path, namespace: `window:${win.id}`, encrypt }) } catch (error) {
        if (error instanceof IoHostError && error.code !== 'failed') failure = { code: error.code, message: error.message }
        throw error
      }
    }).catch(error => { if (failure) return null; throw error })
    return info ? { savedAt: info.savedAt } : { error: failure }
  })
  // The same snapshot written by the io-host from a direct port (DocumentHost worker): main
  // approves one window-bound, expiring write to a staging file of this window's entry, and
  // commits it when the io-host reports it done. recovery:snapshot-done awaits that commit.
  let portSnapshots: PortSnapshots | null = null
  const snapshots = () => (portSnapshots ??= new PortSnapshots({ store: getStore(), approve: (windowId, path, encrypt) => approvePortWrite(windowId, path, 'snapshot', encrypt) }))
  ipcMain.handle('recovery:approve-snapshot', async (event, meta: unknown, lock: unknown) => {
    const win = owner(event), encrypt = documentLocks.password(win.id, lock)
    const m = metaOf(meta)
    return snapshots().approve(win.id, { id: entryFor(win), sessionId, path: m.path, title: m.title, savedAt: Date.now() }, encrypt)
  })
  ipcMain.handle('recovery:snapshot-done', async (event, token: unknown) => snapshots().done(owner(event).id, token))
  // Journal batch (fsynced). `fileBase`: the journal starts from the user's saved file (main
  // validates it is the window's document path and hashes it).
  ipcMain.handle('recovery:journal', async (event, text: unknown, meta: unknown, fileBase: unknown, lock: unknown) => {
    const win = owner(event), key = await documentLocks.journalKey(win.id, lock)
    if (typeof text !== 'string') throw new Error('Expected journal text')
    const m = metaOf(meta)
    const base = typeof fileBase === 'string' ? fileBase : null
    if (base !== null && (!isAbsolute(base) || !WORKBOOK.test(base) || base !== m.path)) throw new Error('Invalid journal base')
    const expectedHash = base ? openedFiles.digest(win.id, base) : undefined
    if (base && !expectedHash) throw new Error('No matching opened file identity; AutoRecover needs a snapshot')
    await getStore().appendJournal({ id: entryFor(win), sessionId, path: m.path, title: m.title, savedAt: Date.now() }, key ? sealJournal(text, key) : text, base ? { fileBase: base, expectedHash } : undefined)
    return { savedAt: Date.now() }
  })
  ipcMain.handle('recovery:clear', async event => {
    const win = owner(event), id = entries.get(win.id)
    if (id) await getStore().remove(id)
  })
  ipcMain.handle('recovery:pending', async event => {
    const win = owner(event)
    const open = openOnLoad.get(win.id)
    if (open) { openOnLoad.delete(win.id); return { entries: [], open } }
    // One Document Recovery pane per launch: the first window that asks (until it closes).
    if (claimedBy !== null && claimedBy !== win.id && BrowserWindow.fromId(claimedBy)) return { entries: [], open: null }
    const list = await recoverable()
    if (list.length) claimedBy = win.id
    return { entries: list, open: null }
  })
  /**
   * The window has loaded a recovered copy and takes over its entry: later AutoRecover saves update
   * that same entry, so the original is never deleted before a newer copy exists, and it disappears
   * only when the recovered workbook is saved normally or closed with Don't Save.
   */
  ipcMain.handle('recovery:adopt', async (event, id: unknown) => {
    const win = owner(event)
    if (!validRecoveryId(id) || !(await recoverable()).some(e => e.id === id)) throw new Error('That recovered file is no longer available.')
    const previous = entries.get(win.id)
    entries.set(win.id, id)
    if (previous && previous !== id) await getStore().remove(previous)
  })
  ipcMain.handle('recovery:read', async (event, id: unknown) => {
    owner(event)
    if (!validRecoveryId(id) || !(await recoverable()).some(e => e.id === id)) throw new Error('That recovered file is no longer available.')
    return getStore().readWithJournal(id)
  })
  ipcMain.handle('recovery:discard', async (event, id: unknown) => {
    owner(event)
    if (!validRecoveryId(id) || !(await recoverable()).some(e => e.id === id)) return
    await getStore().remove(id)
  })
  ipcMain.handle('recovery:open-in-new-window', async (event, id: unknown) => {
    owner(event)
    if (!validRecoveryId(id) || !(await recoverable()).some(e => e.id === id)) throw new Error('That recovered file is no longer available.')
    const win = createWindow()
    openOnLoad.set(win.id, id)
  })
  // The window's document worker (DocumentHost) failed or stopped answering. Its renderer is alive
  // but holds only a partial replica: treat it like a renderer crash — keep the AutoRecover copy and
  // offer to recover it (reload; the page then restores it). A hang may also just keep waiting.
  ipcMain.handle('recovery:host-failed', async (event, info: unknown) => {
    const win = owner(event)
    const i = (info && typeof info === 'object' ? info : {}) as { reason?: unknown; hung?: unknown }
    const hung = i.hung === true
    const keep = () => { entries.delete(win.id) } // detached: survives the close, recoverable on reload
    if (!hung) keep()
    const { response } = await dialog.showMessageBox(win, hung
      ? { type: 'warning', message: 'Mythra Ledger is not responding in this window.', detail: 'A long operation may still be running. You can keep waiting, or recover the document from its most recent AutoRecover copy.', buttons: ['Keep Waiting', 'Recover'], defaultId: 0, cancelId: 0, noLink: true }
      : { type: 'warning', message: 'Cellar’s document engine stopped in this window.', detail: 'Your most recent AutoRecover copy is kept. Recover reloads the window and restores it.', buttons: ['Recover', 'Close Window'], defaultId: 0, cancelId: 0, noLink: true })
    if (win.isDestroyed()) return { action: 'gone' }
    if (hung && response === 0) return { action: 'wait' }
    keep()
    if (!hung && response === 1) { win.destroy(); return { action: 'closed' } }
    claimedBy = win.id
    win.webContents.reload()
    return { action: 'recover' }
  })
}

/**
 * AutoRecover (main side). The renderer periodically sends xlsx bytes of a dirty workbook; they are
 * kept in <userData>/AutoRecover, one entry per window, and removed on a clean save or a normal close.
 * After a crash/kill the next launch's first window gets the leftovers for its Document Recovery pane.
 * A window whose renderer crashes keeps its entry and, once reloaded, is offered it straight away.
 */
import { app, BrowserWindow, dialog, ipcMain } from 'electron'
import { join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { ipcOwner as owner } from '../security'
import { RecoveryStore, validRecoveryId, type RecoveryInfo } from './store'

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
    if (details.reason === 'clean-exit') return
    crashed.add(id)
    // Keep the copy for recovery; the reloaded page autosaves under a new entry.
    entries.delete(id)
    if (win.isDestroyed()) return
    void dialog.showMessageBox(win, { type: 'warning', message: 'Cellar stopped working in this window.', detail: 'Your most recent AutoRecover copy is kept. Reload the window to recover it.', buttons: ['Reload', 'Close Window'], defaultId: 0, cancelId: 1, noLink: true })
      .then(({ response }) => {
        if (win.isDestroyed()) return
        if (response === 0) { claimedBy = id; win.webContents.reload() } else win.destroy()
      })
  })
  win.on('closed', () => {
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

export function registerRecoveryIpc(createWindow: () => BrowserWindow): void {
  // A save that was in flight when its window closed deletes what it wrote; let it finish first.
  let draining = false
  app.on('will-quit', event => {
    if (draining || !store?.busy) return
    event.preventDefault()
    draining = true
    void store.drain().finally(() => app.quit())
  })
  ipcMain.handle('recovery:save', async (event, bytes: unknown, meta: unknown) => {
    const win = owner(event)
    if (!(bytes instanceof Uint8Array)) throw new Error('Expected workbook bytes')
    const m = (meta && typeof meta === 'object' ? meta : {}) as { path?: unknown; title?: unknown }
    const path = typeof m.path === 'string' && m.path.length < 4096 ? m.path : null
    const title = typeof m.title === 'string' && m.title ? m.title.slice(0, 260) : 'Book1'
    const info = await getStore().save({ id: entryFor(win), sessionId, path, title, savedAt: Date.now() }, bytes)
    return { savedAt: info.savedAt }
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
    return getStore().read(id)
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
}

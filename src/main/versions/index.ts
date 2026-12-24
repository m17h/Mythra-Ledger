/** Version history: IPC of the window, and what saving and opening files tell the store (./store.ts). */
import { app, ipcMain, type BrowserWindow } from 'electron'
import { basename, isAbsolute, join, resolve } from 'node:path'
import { decryptPackage } from '../crypto/office'
import { sealed } from '../crypto/sealed'
import { documentLocks } from '../locks'
import { ipcOwner } from '../security'
import { WORKBOOK } from '../../shared/fileTypes'
import type { VersionInfo } from '../../shared/versions'
import { validVersionId, VersionStore } from './store'

let store: VersionStore | null = null
export const versions = (): VersionStore => (store ??= new VersionStore(join(app.getPath('userData'), 'Versions')))

/** New windows that show a version. */
const opening = new Map<number, { path: string; id: string }>()

const filePath = (v: unknown): string => {
  if (typeof v !== 'string' || v.length > 4096 || !isAbsolute(v) || v.includes('\0') || !WORKBOOK.test(v)) throw new Error('Expected the path of a workbook')
  return resolve(v)
}
/** The contents, and whether they are readable: a version of an encrypted workbook opens with the password the window has, if that is still the one. */
async function contents(win: BrowserWindow, path: string, id: unknown, lock?: unknown): Promise<{ bytes: Uint8Array; info: VersionInfo }> {
  const r = await versions().read(path, id)
  if (!r.info.encrypted || typeof lock !== 'string') return r
  const password = documentLocks.password(win.id, lock)
  try { return password === undefined ? r : { ...r, bytes: await decryptPackage(r.bytes, password) } } catch { return r }
}

export function registerVersionIpc(createWindow: () => BrowserWindow): void {
  let draining = false
  // The version of the last save is still being written.
  app.on('will-quit', (event) => {
    if (draining || !store?.busy) return
    event.preventDefault()
    draining = true
    void Promise.race([store.idle(), new Promise((ok) => setTimeout(ok, 5000))]).finally(() => app.quit())
  })
  ipcMain.handle('versions:list', (event, path: unknown) => { ipcOwner(event); return versions().list(filePath(path)) })
  ipcMain.handle('versions:read', (event, path: unknown, id: unknown, lock?: unknown) => contents(ipcOwner(event), filePath(path), id, lock))
  /** Without bytes: the file as it is on disk. */
  ipcMain.handle('versions:add', async (event, path: unknown, bytes: unknown, options: unknown, lock?: unknown) => {
    const win = ipcOwner(event), o = (options && typeof options === 'object' ? options : {}) as { name?: unknown; kept?: unknown }, file = filePath(path)
    const how = { name: o.name, kept: o.kept === true }
    if (bytes === null) return versions().addFile(file, how)
    if (!(bytes instanceof Uint8Array)) throw new Error('Expected workbook bytes')
    return versions().add(file, await sealed([bytes], documentLocks.password(win.id, lock)), how)
  })
  ipcMain.handle('versions:update', (event, path: unknown, id: unknown, change: unknown) => { ipcOwner(event); return versions().update(filePath(path), id, change && typeof change === 'object' ? change : {}) })
  ipcMain.handle('versions:remove', (event, path: unknown, ids: unknown) => { ipcOwner(event); return versions().remove(filePath(path), ids) })
  ipcMain.handle('versions:off', (event, path: unknown, off: unknown) => { ipcOwner(event); return versions().setOff(filePath(path), off === true) })
  ipcMain.handle('versions:limits', (event) => { ipcOwner(event); return versions().limits() })
  ipcMain.handle('versions:set-limits', (event, limits: unknown) => { ipcOwner(event); return versions().setLimits(limits) })
  ipcMain.handle('versions:usage', (event) => { ipcOwner(event); return versions().usage() })
  ipcMain.handle('versions:remove-all', (event) => { ipcOwner(event); return versions().removeAll() })
  ipcMain.handle('versions:open', (event, path: unknown, id: unknown) => {
    ipcOwner(event)
    const file = filePath(path)
    if (!validVersionId(id)) throw new Error('Unknown version.')
    const win = createWindow(), key = win.id
    opening.set(key, { path: file, id })
    win.on('closed', () => opening.delete(key))
  })
  /** What this window was opened to show. */
  ipcMain.handle('versions:pending', async (event) => {
    const win = ipcOwner(event), o = opening.get(win.id)
    if (!o) return null
    opening.delete(win.id)
    return { ...await contents(win, o.path, o.id), title: basename(o.path) }
  })
}

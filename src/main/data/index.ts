/**
 * IPC for everything a document reads outside itself: linked workbooks, query sources, web
 * functions. Nothing is read that the user has not allowed for the document (./grants.ts), either
 * with Enable Content in the message bar, by choosing the file in a dialog, or by typing it.
 */
import { app, BrowserWindow, dialog, ipcMain, type IpcMainInvokeEvent } from 'electron'
import { stat } from 'node:fs/promises'
import { basename, join, resolve } from 'node:path'
import { fileSource, folderSource, type Reply } from '../../shared/dataSources'
import { isOpenable, OPENABLE } from '../../shared/fileTypes'
import { ipcOwner } from '../security'
import { dataPath, listFolder, readData } from './files'
import { Grants } from './grants'
import { databaseRows, databaseTables } from './sqlite'
import { DataError, readWeb } from './web'

export const grants = new Grants(() => join(app.getPath('userData'), 'trusted-documents.json'))

const PICK = {
  workbook: { title: 'Choose a workbook', filters: [{ name: 'Workbooks', extensions: OPENABLE }] },
  text: { title: 'Import from Text/CSV', filters: [{ name: 'Text files', extensions: ['csv', 'tsv', 'txt', 'prn'] }] },
  json: { title: 'Import from JSON', filters: [{ name: 'JSON files', extensions: ['json'] }] },
  sqlite: { title: 'Import from a SQLite database', filters: [{ name: 'SQLite databases', extensions: ['db', 'db3', 'sqlite', 'sqlite3'] }] },
  folder: { title: 'Choose a folder', filters: [] }
} as const
export type PickKind = keyof typeof PICK

const running = new Map<string, AbortController>()
const text = (v: unknown, max = 4096): string => { if (typeof v !== 'string' || !v || v.length > max) throw new DataError('refused', 'Unexpected request.'); return v }

/** Answers with a value or with a failure the window can explain; nothing is thrown across. */
async function reply<T>(fn: () => Promise<T>): Promise<Reply<T>> {
  try { return { ok: await fn() } } catch (e) {
    if (e instanceof DataError) return { failure: e.failure, message: e.message }
    console.error('Reading data failed:', e)
    return { failure: 'failed', message: 'The data could not be read.' }
  }
}

function cancellable<T>(windowId: number, id: unknown, fn: (signal: AbortSignal) => Promise<T>): Promise<T> {
  const key = `${windowId}:${text(id, 64)}`, c = new AbortController()
  running.set(key, c)
  return fn(c.signal).finally(() => { if (running.get(key) === c) running.delete(key) })
}

/** `openFile`: show a workbook in a new window. */
export function registerDataIpc(openFile: (path: string) => void): void {
  const seen = new WeakSet<BrowserWindow>()
  const owner = (event: IpcMainInvokeEvent): BrowserWindow => {
    const win = ipcOwner(event), id = win.id
    if (!seen.has(win)) {
      seen.add(win)
      win.on('closed', () => { grants.close(id); for (const [k, c] of running) if (k.startsWith(`${id}:`)) c.abort() })
    }
    return win
  }
  const path = (v: unknown) => (typeof v === 'string' && v ? resolve(v) : null)
  ipcMain.handle('data:document', (event, doc: unknown, file: unknown) => grants.document(owner(event).id, text(doc, 64), path(file)))
  ipcMain.handle('data:allow', (event, doc: unknown, file: unknown, sources: unknown) => grants.allow(owner(event).id, text(doc, 64), path(file), sources))
  ipcMain.handle('data:forget', (event) => { owner(event); return grants.clear() })
  ipcMain.handle('data:pick', async (event, kind: unknown, start?: unknown): Promise<string | null> => {
    const win = owner(event), p = Object.hasOwn(PICK, kind as string) ? PICK[kind as PickKind] : null
    if (!p) throw new Error('Unexpected request')
    const r = await dialog.showOpenDialog(win, { title: p.title, properties: [kind === 'folder' ? 'openDirectory' : 'openFile'], filters: [...p.filters.map((f) => ({ name: f.name, extensions: [...f.extensions] })), ...(kind === 'folder' ? [] : [{ name: 'All files', extensions: ['*'] }])], ...(typeof start === 'string' && start ? { defaultPath: start } : {}) })
    return r.canceled ? null : r.filePaths[0] ?? null
  })
  const need = (win: BrowserWindow, source: string, what: string) => { if (!grants.has(win.id, source)) throw new DataError('refused', `Reading “${what}” was not allowed for this workbook.`) }
  ipcMain.handle('data:file', (event, id: unknown, file: unknown) => {
    const win = owner(event)
    return reply(() => cancellable(win.id, id, (signal) => { const p = dataPath(file); need(win, fileSource(p), basename(p)); return readData(p, signal) }))
  })
  ipcMain.handle('data:folder', (event, id: unknown, folder: unknown) => {
    const win = owner(event)
    return reply(() => cancellable(win.id, id, (signal) => { const p = resolve(text(folder)); need(win, folderSource(p), p); return listFolder(p, signal) }))
  })
  ipcMain.handle('data:sqlite', (event, id: unknown, file: unknown, table?: unknown) => {
    const win = owner(event)
    return reply<unknown>(() => cancellable(win.id, id, async (signal) => { const p = dataPath(file); need(win, fileSource(p), basename(p)); return table === undefined ? databaseTables(p, signal) : databaseRows(p, text(table, 1000), undefined, signal) }))
  })
  ipcMain.handle('data:web', (event, id: unknown, url: unknown, options: unknown) => {
    const win = owner(event), o = (options ?? {}) as { maxBytes?: unknown; timeoutMs?: unknown; accept?: unknown }
    const within = (v: unknown, fallback: number, max: number) => (typeof v === 'number' && v > 0 && v <= max ? v : fallback)
    return reply(() => cancellable(win.id, id, (signal) => readWeb(text(url, 8192), {
      granted: (host) => grants.web(win.id, `http://${host}/`), signal,
      maxBytes: within(o.maxBytes, 10 * 1024 * 1024, 200 * 1024 * 1024), timeoutMs: within(o.timeoutMs, 30_000, 300_000),
      ...(typeof o.accept === 'string' && /^[\w\-+./*,;= ]{1,200}$/.test(o.accept) ? { accept: o.accept } : {})
    })))
  })
  ipcMain.handle('data:open', (event, file: unknown) => {
    const win = owner(event)
    return reply(async () => {
      const p = dataPath(file)
      need(win, fileSource(p), basename(p))
      if (!isOpenable(p)) throw new DataError('refused', 'This type of file cannot be opened here.')
      await stat(p).catch(() => { throw new DataError('missing', `“${p}” was not found.`) })
      openFile(p)
      return null
    })
  })
  ipcMain.on('data:cancel', (event, id: unknown) => { try { running.get(`${ipcOwner(event as never).id}:${String(id)}`)?.abort() } catch { /* not ours */ } })
}

/** Tell the other windows that a file was saved, so that workbooks linked to it can take the new values. */
export function announceSaved(path: string, from: number): void {
  for (const win of BrowserWindow.getAllWindows?.() ?? []) if (win.id !== from && !win.isDestroyed()) win.webContents.send('data:saved', path)
}

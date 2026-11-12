/** Retry-safe file:// -> app:// preference handoff. Only acknowledged keys are retired. */
import { app, BrowserWindow, ipcMain, type IpcMainEvent } from 'electron'
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { randomUUID } from 'node:crypto'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { ipcOwner } from './security'

const dir = () => app.getPath('userData')
const marker = () => join(dir(), 'storage-migrated-v1')
const dataFile = () => join(dir(), 'legacy-localstorage.json')
interface Handoff { id: string; values: Record<string, string> }
let handoff: Handoff | null = null
let migrating = false
let probeWindow: BrowserWindow | null = null
let probeUrl = ''
export const isMigratingStorage = (): boolean => migrating

function values(raw: unknown): Record<string, string> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new Error('Invalid preference handoff')
  const result: Record<string, string> = {}
  for (const [key, value] of Object.entries(raw)) {
    if (!key.startsWith('cellar.') || typeof value !== 'string' || value.length > 10_000_000) throw new Error('Invalid preference')
    result[key] = value
  }
  return result
}
function persist(): void {
  const temp = dataFile() + '.tmp'
  writeFileSync(temp, JSON.stringify(handoff))
  renameSync(temp, dataFile())
}
function complete(): void {
  writeFileSync(marker(), new Date().toISOString())
  rmSync(dataFile(), { force: true })
  handoff = null
}
export async function migrateLegacyStorage(): Promise<void> {
  if (existsSync(dataFile())) {
    try {
      const raw = JSON.parse(readFileSync(dataFile(), 'utf8'))
      handoff = raw && typeof raw.id === 'string' && raw.values
        ? { id: raw.id, values: values(raw.values) }
        : { id: randomUUID(), values: values(raw) }
      persist()
      return
    } catch { /* retry extraction; never mark a corrupt/failed handoff complete */ }
  } else if (existsSync(marker())) return
  const probe = join(dir(), 'legacy-storage-probe.html')
  migrating = true
  try {
    mkdirSync(dir(), { recursive: true })
    writeFileSync(probe, '<!doctype html><title>migrate</title>')
    probeUrl = pathToFileURL(probe).href
    probeWindow = new BrowserWindow({ show: false, webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false, javascript: true } })
    await probeWindow.loadFile(probe)
    const json: unknown = await probeWindow.webContents.executeJavaScript(
      `(() => { const o = {}; for (let i = 0; i < localStorage.length; i++) { const k = localStorage.key(i); if (k && k.startsWith('cellar.')) o[k] = localStorage.getItem(k) } return JSON.stringify(o) })()`
    )
    if (typeof json !== 'string') throw new Error('Preference probe failed')
    handoff = { id: randomUUID(), values: values(JSON.parse(json)) }
    if (Object.keys(handoff.values).length) persist()
    else complete()
  } catch {
    handoff = null
  } finally {
    probeWindow?.destroy(); probeWindow = null; probeUrl = ''
    try { rmSync(probe, { force: true }) } catch { /* retry next launch */ }
    setTimeout(() => { migrating = false }, 0)
  }
}
function trusted(event: IpcMainEvent, allowProbe = false): boolean {
  try { ipcOwner(event); return true } catch { /* only our own blank probe may be an exception */ }
  return allowProbe && !!probeWindow && event.sender === probeWindow.webContents &&
    event.senderFrame === event.sender.mainFrame && event.senderFrame?.url === probeUrl
}
export function registerStorageMigrationIpc(): void {
  ipcMain.on('app:legacy-storage', event => {
    event.returnValue = trusted(event, true) ? handoff : null
  })
  ipcMain.on('app:legacy-storage-ack', (event, ack: unknown) => {
    if (!trusted(event) || !handoff || !ack || typeof ack !== 'object') return
    const value = ack as { id?: unknown; keys?: unknown }
    if (value.id !== handoff.id || !Array.isArray(value.keys) || !value.keys.every(k => typeof k === 'string')) return
    try {
      const remaining = { ...handoff.values }
      for (const key of value.keys as string[]) delete remaining[key]
      handoff = { id: handoff.id, values: remaining }
      if (Object.keys(remaining).length) persist()
      else complete()
    } catch { /* keep disk handoff; existing destination keys are never overwritten on retry */ }
  })
}

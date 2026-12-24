/**
 * The regional settings of the system for the renderer (state/region.ts): the language tag, and on Windows what the user
 * set for numbers, dates and currency in the Control Panel, which no Electron or browser interface tells.
 * The page asks synchronously before it shows anything; the answer is prepared while the app starts.
 */
import { app, ipcMain } from 'electron'
import { execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { ipcOwner } from './security'

export interface SystemRegion {
  tag: string
  /** Values of HKCU\Control Panel\International by name. */
  windows?: Record<string, string>
}

/** The text values of the first key in what `reg export` writes. */
export function parseRegFile(text: string): Record<string, string> {
  const out: Record<string, string> = {}
  const first = text.replace(/^\ufeff/, '').split(/\r?\n(?=\[)/)[1] ?? ''
  for (const m of first.matchAll(/^"((?:[^"\\]|\\.)*)"="((?:[^"\\]|\\.)*)"\r?$/gm)) out[m[1].replace(/\\(.)/g, '$1')] = m[2].replace(/\\(.)/g, '$1').slice(0, 100)
  return out
}

const LIMIT = 1500

async function windowsValues(): Promise<Record<string, string> | undefined> {
  // A file, because what reg.exe prints loses signs that are not in the console's code page (€, no-break space).
  const file = join(app.getPath('temp'), `mythra-region-${randomUUID()}.reg`)
  try {
    await new Promise<void>((resolve, reject) => {
      execFile(join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'reg.exe'), ['export', 'HKCU\\Control Panel\\International', file, '/y'], { timeout: LIMIT, windowsHide: true }, (error) => (error ? reject(error) : resolve()))
    })
    const values = parseRegFile(await readFile(file, 'utf16le'))
    return Object.keys(values).length ? values : undefined
  } catch {
    return undefined
  } finally {
    await rm(file, { force: true }).catch(() => {})
  }
}

async function read(): Promise<SystemRegion> {
  const tag = (app.getSystemLocale?.() || app.getLocale() || 'en-US').replace('_', '-')
  const windows = process.platform === 'win32' ? await windowsValues() : undefined
  return { tag, ...(windows ? { windows } : {}) }
}

export function registerRegionIpc(): void {
  let ready: Promise<SystemRegion> | null = read()
  ipcMain.on('app:region', (event) => {
    try { ipcOwner(event) } catch { event.returnValue = null; return }
    // A window opened later gets the settings as they are then.
    const answer = ready ?? read()
    ready = null
    void answer.then((v) => { if (!event.sender.isDestroyed()) event.returnValue = v }, () => { event.returnValue = null })
  })
}

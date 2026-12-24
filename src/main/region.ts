/**
 * The regional settings of the system for the renderer (state/region.ts): the language tag, and on Windows what the user
 * set for numbers, dates and currency in the Control Panel, on macOS in System Settings, which no Electron or browser interface tells.
 * The page asks synchronously before it shows anything; the answer is prepared while the app starts.
 */
import { app, ipcMain } from 'electron'
import { execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import type { MacSettings } from '../core/locale/region'
import { ipcOwner } from './security'

export interface SystemRegion {
  tag: string
  /** Values of HKCU\Control Panel\International by name. */
  windows?: Record<string, string>
  /** What the user changed in the settings of macOS. */
  mac?: MacSettings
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

/**
 * The settings of Language & Region in the global preferences of macOS (`defaults export -g -`, a property list). Only
 * the few keys that matter are looked at; whatever is missing or looks odd is left to the region of the system.
 */
export function parseMacDefaults(plist: string): MacSettings {
  const text = (s: string | undefined) => s?.replace(/&#(x?)([0-9a-f]+);/gi, (_, x, n) => { const c = parseInt(n, x ? 16 : 10); return c > 0 && c < 0x110000 ? String.fromCodePoint(c) : '' }).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')
  const after = (key: string) => { const at = plist.indexOf(`<key>${key}</key>`); return at < 0 ? '' : plist.slice(at + key.length + 11).trimStart() }
  const dict = (key: string) => { const s = after(key); return s.startsWith('<dict>') ? s.slice(6, s.indexOf('</dict>')) : '' }
  const entry = (d: string, k: number | string) => text(new RegExp(`<key>${k}</key>\\s*<string>([^<]{1,60})</string>`).exec(d)?.[1])
  const sign = (s: string | undefined) => (s && [...s].length === 1 && !/[\dA-Za-z<>"]/.test(s) ? s : undefined)
  const yes = (key: string) => /^<(true\/|integer>1<|string>(1|YES|true)<)/i.test(after(key))
  // The signs ICU knows by number: 0 is the decimal sign, 1 the one between groups.
  const signs = dict('AppleICUNumberSymbols'), dates = dict('AppleICUDateFormatStrings'), week = Number(/<key>gregorian<\/key>\s*<integer>([1-7])<\/integer>/.exec(dict('AppleFirstWeekday'))?.[1])
  const out: MacSettings = { decimal: sign(entry(signs, 0)), thousands: sign(entry(signs, 1)), shortDate: entry(dates, 1), longDate: entry(dates, 4), hours: yes('AppleICUForce24HourTime') ? 24 : yes('AppleICUForce12HourTime') ? 12 : undefined, firstDay: week || undefined }
  if (out.decimal && out.decimal === out.thousands) delete out.thousands
  return Object.fromEntries(Object.entries(out).filter(([, v]) => v !== undefined))
}

function macValues(): Promise<MacSettings | undefined> {
  return new Promise((resolve) => {
    try {
      execFile('/usr/bin/defaults', ['export', '-g', '-'], { timeout: LIMIT, maxBuffer: 8 * 1024 * 1024, encoding: 'utf8' }, (error, out) => {
        try { const m = error ? {} : parseMacDefaults(out); resolve(Object.keys(m).length ? m : undefined) } catch { resolve(undefined) }
      })
    } catch { resolve(undefined) }
  })
}

async function read(): Promise<SystemRegion> {
  const tag = (app.getSystemLocale?.() || app.getLocale() || 'en-US').replace('_', '-')
  const windows = process.platform === 'win32' ? await windowsValues() : undefined
  const mac = process.platform === 'darwin' ? await macValues() : undefined
  return { tag, ...(windows ? { windows } : {}), ...(mac ? { mac } : {}) }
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

/**
 * Spelling. The window's Chromium spellchecker (macOS: the system NSSpellChecker; Linux: Hunspell)
 * underlines text fields and, where it is reachable from JS (webFrame), powers Review › Spelling.
 * On Windows Chromium uses the native Windows spellchecker, which webFrame cannot query, so the
 * Spelling dialog falls back to a bundled en-US Hunspell dictionary (nspell + dictionary-en). It is
 * loaded lazily, the first time the dialog needs it, never at startup.
 */
import { app, BrowserWindow, ipcMain, Menu, type MenuItemConstructorOptions } from 'electron'
import { readFile, writeFile, mkdir } from 'node:fs/promises'
import { join } from 'node:path'
import { ipcOwner as owner } from './security'

const word = (v: unknown) => typeof v === 'string' && v.length > 0 && v.length <= 100 && !/\s/.test(v) ? v : null
const customFile = () => join(app.getPath('userData'), 'custom-dictionary.json')

interface Hunspell { correct(w: string): boolean; suggest(w: string): string[]; add(w: string): unknown }
let fallback: Promise<Hunspell> | null = null
let custom: Set<string> | null = null

async function customWords(): Promise<Set<string>> {
  if (custom) return custom
  try { const v = JSON.parse(await readFile(customFile(), 'utf8')); custom = new Set(Array.isArray(v) ? v.filter((x): x is string => !!word(x)) : []) } catch { custom = new Set() }
  return custom
}

/** The bundled dictionary (resolved from node_modules, inside app.asar when packaged). */
export function loadFallbackChecker(): Promise<Hunspell> {
  fallback ??= (async () => {
    const [{ default: nspell }, { default: dictionary }] = await Promise.all([import('nspell'), import('dictionary-en')])
    const checker = nspell(dictionary) as Hunspell
    for (const w of await customWords()) checker.add(w)
    return checker
  })().catch((error) => { fallback = null; throw error })
  return fallback
}

/**
 * Add to Dictionary, from anywhere (text-field right-click menu or Review › Spelling): the window's
 * native dictionary, the persisted custom word list, and the built-in checker if it is loaded.
 */
export async function addCustomWord(session: Pick<Electron.Session, 'addWordToSpellCheckerDictionary'>, w: unknown): Promise<boolean> {
  const v = word(w)
  if (!v) return false
  try { session.addWordToSpellCheckerDictionary(v) } catch { /* no native dictionary */ }
  const words = await customWords()
  if (!words.has(v)) {
    words.add(v)
    if (fallback) (await fallback).add(v)
    try { await mkdir(app.getPath('userData'), { recursive: true }); await writeFile(customFile(), JSON.stringify([...words])) } catch { /* read-only profile */ }
  }
  return true
}

export function attachSpellMenu(win: BrowserWindow): void {
  win.webContents.on('context-menu', (_event, params) => {
    // The grid, sheet tabs and ribbon draw their own menus (and prevent this event); this is the
    // native menu for text fields: cell editor, formula bar, dialogs, Claude.
    if (!params.isEditable) return
    const items: MenuItemConstructorOptions[] = []
    if (params.misspelledWord) {
      const suggestions = params.dictionarySuggestions.slice(0, 6)
      for (const s of suggestions) items.push({ label: s, click: () => win.webContents.replaceMisspelling(s) })
      if (!suggestions.length) items.push({ label: 'No spelling suggestions', enabled: false })
      items.push({ label: 'Add to Dictionary', click: () => { void addCustomWord(win.webContents.session, params.misspelledWord) } }, { type: 'separator' })
    }
    items.push({ role: 'cut', enabled: params.editFlags.canCut }, { role: 'copy', enabled: params.editFlags.canCopy }, { role: 'paste', enabled: params.editFlags.canPaste }, { type: 'separator' }, { role: 'selectAll' })
    Menu.buildFromTemplate(items).popup({ window: win })
  })
}

export function registerSpellIpc(): void {
  ipcMain.handle('spell:add-word', async (event, w: unknown) => {
    return addCustomWord(owner(event).webContents.session, w)
  })
  /** Fallback check: misspelled words (of up to 500) with suggestions. */
  ipcMain.handle('spell:check', async (event, words: unknown) => {
    owner(event)
    if (!Array.isArray(words)) return {}
    const checker = await loadFallbackChecker()
    const out: Record<string, string[]> = {}
    for (const w of words.slice(0, 500)) {
      const v = word(w)
      if (!v || v in out || checker.correct(v)) continue
      // nspell ranks by edit distance only; typed-too-fast transpositions ("teh") come first, like Office.
      const swaps: string[] = []
      for (let i = 0; i < v.length - 1; i++) { const c: string = v.slice(0, i) + v[i + 1] + v[i] + v.slice(i + 2); if (c !== v && checker.correct(c)) swaps.push(c) }
      out[v] = [...new Set([...swaps, ...checker.suggest(v)])].slice(0, 8)
    }
    return out
  })
  ipcMain.handle('spell:languages', event => {
    const s = owner(event).webContents.session
    const mac = process.platform === 'darwin'
    return { available: mac ? [] : s.availableSpellCheckerLanguages, current: mac ? [] : s.getSpellCheckerLanguages(), systemManaged: mac }
  })
  ipcMain.handle('spell:set-language', (event, lang: unknown) => {
    const s = owner(event).webContents.session
    if (process.platform === 'darwin' || typeof lang !== 'string' || !s.availableSpellCheckerLanguages.includes(lang)) return false
    s.setSpellCheckerLanguages([lang])
    return true
  })
}

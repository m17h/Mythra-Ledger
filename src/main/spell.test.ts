import { afterAll, describe, expect, it, vi } from 'vitest'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

const mock = vi.hoisted(() => ({ dir: '', template: [] as any[], handlers: new Map<string, (...a: any[]) => any>() }))
vi.mock('electron', () => ({
  app: { getPath: () => mock.dir },
  ipcMain: { handle: (ch: string, fn: (...a: any[]) => any) => mock.handlers.set(ch, fn) },
  Menu: { buildFromTemplate: (t: any[]) => { mock.template = t; return { popup: () => {} } } },
  BrowserWindow: {}
}))
vi.mock('./security', () => ({ ipcOwner: (e: any) => e.win }))
mock.dir = mkdtempSync(join(tmpdir(), 'cellar-spell-'))
const { addCustomWord, attachSpellMenu, loadFallbackChecker, registerSpellIpc } = await import('./spell')
afterAll(() => rmSync(mock.dir, { recursive: true, force: true }))

function fakeWindow() {
  const native: string[] = []
  let onMenu: ((e: unknown, p: unknown) => void) | null = null
  const session = { addWordToSpellCheckerDictionary: (w: string) => { native.push(w); return true } }
  const win = { webContents: { session, on: (_: string, fn: any) => { onMenu = fn }, replaceMisspelling: () => {} } }
  return { win, native, menu: (word: string) => onMenu!({}, { isEditable: true, misspelledWord: word, dictionarySuggestions: [], editFlags: {} }) }
}

describe('Add to Dictionary (review fix: one dictionary everywhere)', () => {
  it('the text-field menu and Review › Spelling both update the native dictionary, the saved list and the built-in checker', async () => {
    const checker = await loadFallbackChecker()
    expect(checker.correct('cellarish')).toBe(false)
    const a = fakeWindow()
    attachSpellMenu(a.win as any)
    a.menu('cellarish')
    await mock.template.find((i) => i.label === 'Add to Dictionary').click()
    await new Promise((r) => setTimeout(r, 50))
    expect(a.native).toEqual(['cellarish'])
    expect(checker.correct('cellarish')).toBe(true)
    expect(JSON.parse(readFileSync(join(mock.dir, 'custom-dictionary.json'), 'utf8'))).toEqual(['cellarish'])
    // The Spelling dialog's IPC goes through the same helper.
    registerSpellIpc()
    const b = fakeWindow()
    expect(await mock.handlers.get('spell:add-word')!({ win: b.win }, 'qwertyish')).toBe(true)
    expect(b.native).toEqual(['qwertyish'])
    expect(checker.correct('qwertyish')).toBe(true)
    expect(await mock.handlers.get('spell:check')!({ win: b.win }, ['qwertyish', 'cellarish', 'teh'])).toEqual({ teh: expect.arrayContaining(['the']) })
    expect(JSON.parse(readFileSync(join(mock.dir, 'custom-dictionary.json'), 'utf8'))).toEqual(['cellarish', 'qwertyish'])
    expect(await addCustomWord(b.win.webContents.session, 'two words')).toBe(false)
  })
})

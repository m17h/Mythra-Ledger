/** What main puts on disk for an encrypted workbook: nothing readable, on every route, and nothing at all when a request forgets the lock. */
import { EventEmitter } from 'node:events'
import { mkdtempSync } from 'node:fs'
import { readdir, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({ handlers: new Map<string, (...a: any[]) => any>(), listeners: new Map<string, (...a: any[]) => any>(), windows: new Map<object, any>(), dir: '' }))
vi.mock('electron', () => ({
  app: { getPath: () => mock.dir, addRecentDocument: () => {}, on: () => {} },
  BrowserWindow: { fromWebContents: (c: object) => mock.windows.get(c), fromId: () => null, getAllWindows: () => [] },
  dialog: {}, shell: {},
  ipcMain: { handle: (n: string, f: (...a: any[]) => any) => mock.handlers.set(n, f), on: (n: string, f: (...a: any[]) => any) => mock.listeners.set(n, f) }
}))
import * as cmd from '../core/commands'
import { createEngine } from '../core/engine'
import { beginHostSave, exportLeanPackage } from '../core/io/save/prepare'
import { SaveMirror } from '../core/io/save/mirror'
import { importXlsx } from '../core/io/xlsx'
import { Workbook } from '../core/model/workbook'
import { attachSession, registerFileIpc } from './io/session'
import { registerPasswordIpc } from './passwords'
import { registerRecoveryIpc, trackRecoveryWindow } from './recovery'
import { isEncryptedFile } from './crypto/office'

mock.dir = mkdtempSync(join(tmpdir(), 'cellar-enc-'))
const win = Object.assign(new EventEmitter(), { id: 1, isDestroyed: () => false, setTitle: () => {} })
const contents = Object.assign(new EventEmitter(), { mainFrame: { url: 'app://cellar/index.html' }, isDestroyed: () => false, send: () => {} })
Object.assign(win, { webContents: contents })
mock.windows.set(contents, win)
const event = { sender: contents, senderFrame: contents.mainFrame }
const call = (channel: string, ...args: unknown[]) => Promise.resolve().then(() => mock.handlers.get(channel)!(event, ...args))
const send = (channel: string, ...args: unknown[]) => mock.listeners.get(channel)!(event, ...args)

let wb: Workbook, lock: string
const meta = { path: null, title: 'Secret plans' }
const request = async () => { const { docId, parts, hostSheets, blocks } = await beginHostSave(wb, new SaveMirror(wb)).request(); return { docId, parts, hostSheets, blocks } }
const recovery = () => join(mock.dir, 'AutoRecover')
/** Every file written, by name. */
async function files(): Promise<Map<string, Buffer>> {
  const out = new Map<string, Buffer>()
  for (const e of await readdir(mock.dir, { recursive: true, withFileTypes: true })) if (e.isFile()) out.set(e.name, await readFile(join(e.parentPath, e.name)))
  return out
}
beforeAll(() => {
  registerFileIpc(() => win as never); registerRecoveryIpc(() => win as never); registerPasswordIpc()
  attachSession(win as never); trackRecoveryWindow(win as never)
})
beforeEach(async () => {
  wb = new Workbook()
  createEngine(wb)
  cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, 'topsecret')
  lock = await call('security:lock', 'test-pass')
  send('security:current', lock)
})
afterAll(() => rm(mock.dir, { recursive: true, force: true }))

describe('an encrypted workbook on disk', { timeout: 60_000 }, () => {
  it('is encrypted whichever way it is saved', async () => {
    const path = (n: string) => join(mock.dir, n)
    await call('files:save', await (await import('../core/io/xlsx')).exportXlsx(wb), path('a.xlsx'), lock)
    await call('files:save-package', await exportLeanPackage(wb), path('b.xlsx'), lock)
    expect(await call('files:save-host', await request(), path('c.xlsx'), lock)).toMatchObject({ path: path('c.xlsx') })
    for (const n of ['a.xlsx', 'b.xlsx', 'c.xlsx']) {
      const bytes = new Uint8Array(await readFile(path(n)))
      expect(isEncryptedFile(bytes), n).toBe(true)
      expect(await call('security:decrypt', bytes, 'nope')).toMatchObject({ failure: 'password' })
      const back = await call('security:decrypt', bytes, 'test-pass')
      expect((await importXlsx(back.bytes)).sheets[0].getValue(0, 0)).toBe('topsecret')
    }
  })

  it('leaves recovery copies that need the password', async () => {
    await call('recovery:save', await (await import('../core/io/xlsx')).exportXlsx(wb), meta, lock)
    await call('recovery:save-host', await request(), meta, lock)
    await call('recovery:journal', '{"v":"topsecret"}\n', meta, undefined, lock)
    const all = await files()
    const [base] = [...all].filter(([n]) => /\.g-.*\.xlsx$/.test(n)), [journal] = [...all].filter(([n]) => n.endsWith('.journal'))
    expect(isEncryptedFile(new Uint8Array(base[1]))).toBe(true)
    const back = await call('security:decrypt', new Uint8Array(base[1]), 'test-pass', journal[1].toString('utf8'))
    expect(back.journal).toBe('{"v":"topsecret"}\n')
    expect((await readdir(recovery())).filter((n) => n.endsWith('.tmp'))).toEqual([])
    for (const [name, bytes] of all) for (const text of ['topsecret', 'test-pass']) {
      expect(bytes.includes(text), name).toBe(false)
      expect(bytes.includes(Buffer.from(text, 'utf16le')), name).toBe(false)
    }
  })

  it('is not written at all by a request that forgets the lock, or names one that is gone', async () => {
    const before = [...(await files()).keys()].sort(), path = join(mock.dir, 'leak.xlsx')
    const tries: [string, unknown[]][] = [['files:save', [new Uint8Array([1]), path]], ['files:save-package', [await exportLeanPackage(wb), path]], ['files:save-host', [await request(), path]], ['files:approve-host-save', [path]],
      ['recovery:save', [new Uint8Array([1]), meta]], ['recovery:save-host', [await request(), meta]], ['recovery:approve-snapshot', [meta]], ['recovery:journal', ['x\n', meta, undefined]]]
    for (const [channel, args] of tries) {
      await expect(call(channel, ...args), channel).rejects.toThrow('is encrypted')
      await expect(call(channel, ...args, 'not-a-lock'), channel).rejects.toThrow('no longer known')
    }
    expect([...(await files()).keys()].sort()).toEqual(before)
    // Once a plain document is shown, plain writing is fine again.
    send('security:current', null)
    await call('recovery:save', new Uint8Array([1, 2]), meta)
  })
})

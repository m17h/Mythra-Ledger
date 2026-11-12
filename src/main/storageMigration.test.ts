import { afterEach, expect, it, vi } from 'vitest'
import { mkdtempSync, existsSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
const m = vi.hoisted(() => ({ dir: '', fail: false, attempts: 0, handlers: new Map<string, any>(), probe: null as any }))
vi.mock('electron', () => ({
  app: { getPath: () => m.dir }, ipcMain: { on: (name: string, fn: any) => m.handlers.set(name, fn) },
  BrowserWindow: class {
    webContents = { mainFrame: { url: '' }, executeJavaScript: async () => JSON.stringify({ 'cellar.a': 'a', 'cellar.b': 'b' }) }
    constructor() { m.probe = this; m.attempts++ }
    async loadFile(path: string) { if (m.fail) throw Error('transient'); this.webContents.mainFrame.url = new URL('file:///' + path.replaceAll('\\', '/')).href }
    destroy() {}
  }
}))
vi.mock('./security', () => ({ ipcOwner: (event: any) => { if (!event.trusted) throw Error('Untrusted') } }))
import { migrateLegacyStorage, registerStorageMigrationIpc } from './storageMigration'
const dirs: string[] = []
function profile() { m.dir = mkdtempSync(join(tmpdir(), 'cellar-migration-')); dirs.push(m.dir); m.fail = false; registerStorageMigrationIpc() }
function read(trusted = true) { const e = { trusted, returnValue: undefined }; m.handlers.get('app:legacy-storage')(e); return e.returnValue as any }
afterEach(() => { for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true }) })
it('does not prevent startup when the preferences directory cannot be created', async () => {
  profile(); const blocked = join(m.dir, 'not-a-directory'); writeFileSync(blocked, 'file'); m.dir = blocked
  await expect(migrateLegacyStorage()).resolves.toBeUndefined()
})
it('retries a transient extraction failure without writing the completion marker', async () => {
  profile(); m.fail = true; const before = m.attempts
  await migrateLegacyStorage(); expect(existsSync(join(m.dir, 'storage-migrated-v1'))).toBe(false)
  m.fail = false; await migrateLegacyStorage(); expect(m.attempts - before).toBe(2)
  expect(read().values).toEqual({ 'cellar.a': 'a', 'cellar.b': 'b' })
})
it('requires trusted, matching acknowledgements and persists partial progress for restart', async () => {
  profile(); await migrateLegacyStorage(); const handoff = read()
  expect(read(false)).toBeNull()
  m.handlers.get('app:legacy-storage-ack')({ trusted: false }, { id: handoff.id, keys: Object.keys(handoff.values) })
  m.handlers.get('app:legacy-storage-ack')({ trusted: true }, { id: 'wrong', keys: Object.keys(handoff.values) })
  expect(read().values).toEqual(handoff.values)
  m.handlers.get('app:legacy-storage-ack')({ trusted: true }, { id: handoff.id, keys: ['cellar.a'] })
  expect(JSON.parse(readFileSync(join(m.dir, 'legacy-localstorage.json'), 'utf8')).values).toEqual({ 'cellar.b': 'b' })
  await migrateLegacyStorage(); expect(read().values).toEqual({ 'cellar.b': 'b' })
  expect(existsSync(join(m.dir, 'storage-migrated-v1'))).toBe(false)
  m.handlers.get('app:legacy-storage-ack')({ trusted: true }, { id: handoff.id, keys: ['cellar.b'] })
  expect(existsSync(join(m.dir, 'storage-migrated-v1'))).toBe(true)
  expect(existsSync(join(m.dir, 'legacy-localstorage.json'))).toBe(false)
})

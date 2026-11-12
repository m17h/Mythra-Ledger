/**
 * AutoRecover snapshots over a direct io-host port, end to end in-process: the real PortSessions
 * (io-host side), PortSaveWaiters (main's token bookkeeping) and RecoveryStore, wired the way
 * client.ts and recovery/index.ts wire them.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { Workbook } from '../../core/model/workbook'
import { importXlsx } from '../../core/io/xlsx'
import { SaveMirror } from '../../core/io/save/mirror'
import { beginHostSave } from '../../core/io/save/prepare'
import { HostState } from '../io/ioHost/hostCore'
import { PortSessions } from '../io/ioHost/portSessions'
import { PortSaveWaiters } from '../io/ioHost/portWaiters'
import { RecoveryStore } from './store'
import { PortSnapshots } from './portSnapshots'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-portsnap-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

async function request(text: string) {
  const wb = new Workbook()
  wb.setCell(wb.sheets[0].id, 0, 0, { value: text })
  return beginHostSave(wb, new SaveMirror(wb)).request()
}

function setup(timeoutMs = 130_000) {
  const store = new RecoveryStore(join(dir, 'AutoRecover'))
  const waiters = new PortSaveWaiters()
  const kinds: (string | null)[] = []
  const sessions = new PortSessions(new HostState(), m => { if (m.phase !== 'start') kinds.push(waiters.settle(m)) })
  const snaps = new PortSnapshots({
    store,
    approve: async (windowId, path) => {
      const token = randomUUID()
      const done = waiters.register(token, 'snapshot', timeoutMs)
      sessions.approve(token, path, windowId)
      return { token, done }
    }
  })
  return { store, sessions, snaps, waiters, kinds }
}
const info = (id: string) => ({ id, sessionId: 's', path: null, title: 'Book1', savedAt: 1 })
const files = async () => (await readdir(join(dir, 'AutoRecover'))).map(n => n.replace(/\.g-[0-9a-f-]{36}/, '')).sort()

describe('AutoRecover snapshots over a direct port', () => {
  it('commits the io-host write as the new base and drops the journal, only once it is done', async () => {
    const { store, sessions, snaps, kinds } = setup()
    // An existing entry: snapshot base + journal.
    await store.saveSnapshot(info('e1'), async path => { await writeFile(path, new Uint8Array([1, 2, 3])) })
    await store.appendJournal(info('e1'), '{"t":"c","s":"Sheet1","k":0,"v":1}\n')
    const approval = await snaps.approve(4, info('e1'))
    expect(approval?.token).toMatch(/^[0-9a-f-]{36}$/)
    // Approved but not yet written: the entry is untouched (old base, old journal).
    let entry = await store.readWithJournal('e1')
    expect(entry.bytes).toEqual(new Uint8Array([1, 2, 3]))
    expect(entry.journal).not.toBe('')
    // The producer (DocumentHost worker) sends the snapshot on its port.
    const reply = await sessions.handle(4, { type: 'save', id: 1, token: approval!.token, request: await request('snapshot via port') })
    expect(reply).toMatchObject({ type: 'saved', id: 1 })
    const outcome = await snaps.done(4, approval!.token)
    expect(outcome).toMatchObject({ savedAt: expect.any(Number) })
    entry = await store.readWithJournal('e1')
    expect(entry.journal).toBe('')
    expect((await importXlsx(entry.bytes)).sheets[0].getValue(0, 0)).toBe('snapshot via port')
    expect(await files()).toEqual(['e1.json', 'e1.xlsx'])
    // Never reported as a user save (recent files).
    expect(kinds).toEqual(['snapshot'])
    // The token was single-use.
    expect(await sessions.handle(4, { type: 'save', id: 2, token: approval!.token, request: await request('again') })).toMatchObject({ code: 'denied' })
  })

  it('is bound to the approving window; a refused or invalid write leaves the entry as it was', async () => {
    const { store, sessions, snaps } = setup()
    await store.saveSnapshot(info('e2'), async path => { await writeFile(path, new Uint8Array([9])) })
    const a = await snaps.approve(4, info('e2'))
    // Another window cannot use (or ask about) it.
    expect(await sessions.handle(5, { type: 'save', id: 1, token: a!.token, request: await request('x') })).toMatchObject({ code: 'denied' })
    expect(await snaps.done(5, a!.token)).toMatchObject({ error: { code: 'unknown' } })
    expect(await snaps.done(4, a!.token)).toMatchObject({ error: { code: 'denied' } })
    // An invalid request spends the approval and fails at once.
    const b = await snaps.approve(4, info('e2'))
    expect(await sessions.handle(4, { type: 'save', id: 2, token: b!.token, request: { docId: 'x', parts: [{ name: '../evil', data: new Uint8Array(1) }], hostSheets: [], blocks: {} } })).toMatchObject({ code: 'failed' })
    expect(await snaps.done(4, b!.token)).toMatchObject({ error: { code: 'denied' } })
    expect((await store.readWithJournal('e2')).bytes).toEqual(new Uint8Array([9]))
    expect(await files()).toEqual(['e2.json', 'e2.xlsx'])
    expect(await snaps.done(4, 'not-a-token')).toMatchObject({ error: { code: 'unknown' } })
  })

  it('an approval never used expires, and its staging file is removed', async () => {
    const { snaps } = setup(50)
    const a = await snaps.approve(4, info('e3'))
    expect(await snaps.done(4, a!.token)).toMatchObject({ error: { code: 'timeout' } })
    expect(await files()).toEqual([])
  })

  it('a window closed while its snapshot was being written leaves nothing behind', async () => {
    const { store, sessions, snaps } = setup()
    const a = await snaps.approve(4, info('e4'))
    store.close('e4')
    await sessions.handle(4, { type: 'save', id: 1, token: a!.token, request: await request('late') })
    expect(await snaps.done(4, a!.token)).toMatchObject({ error: { message: expect.stringMatching(/closed/) } })
    expect(await files()).toEqual([])
  })

  it('no io-host: approve returns null and reserves nothing', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const snaps = new PortSnapshots({ store, approve: async () => null })
    expect(await snaps.approve(1, info('e5'))).toBeNull()
    expect(await files()).toEqual([])
  })
})

describe('PortSaveWaiters', () => {
  it('settles by token and kind, and fails everything when the io-host exits', async () => {
    const w = new PortSaveWaiters()
    const file = w.register('f', 'file', 10_000), snap = w.register('s', 'snapshot', 10_000)
    expect(w.settle({ phase: 'start', token: 'f' })).toBe('file')
    expect(w.settle({ phase: 'end', token: 'f', ok: true, path: '/x.xlsx' })).toBe('file')
    await expect(file).resolves.toBe('/x.xlsx')
    expect(w.settle({ phase: 'end', token: 'unknown', ok: true, path: '/y' })).toBeNull()
    w.failAll('gone')
    await expect(snap).rejects.toMatchObject({ code: 'crashed' })
    expect(w.size).toBe(0)
  })
})

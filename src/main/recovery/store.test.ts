import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { RecoveryStore, STALE_MS, validRecoveryId } from './store'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-recovery-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

const bytes = (n: number, fill = 7) => new Uint8Array(n).fill(fill)
const meta = (id: string, savedAt = 1000) => ({ id, sessionId: 's1', path: 'C:\\Users\\me\\Budget.xlsx', title: 'Budget.xlsx', savedAt })

describe('RecoveryStore', () => {
  it('saves, lists newest first, reads back and removes entries', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    expect(await store.list()).toEqual([])
    await store.save(meta('a', 1000), bytes(10))
    await store.save(meta('b', 2000), bytes(20, 1))
    const list = await store.list()
    expect(list.map(e => [e.id, e.size])).toEqual([['b', 20], ['a', 10]])
    expect(list[0]).toMatchObject({ sessionId: 's1', path: 'C:\\Users\\me\\Budget.xlsx', title: 'Budget.xlsx' })
    const read = await store.read('b')
    expect(Array.from(read.bytes.slice(0, 3))).toEqual([1, 1, 1])
    await store.remove('b')
    expect((await store.list()).map(e => e.id)).toEqual(['a'])
    store.removeSync('a')
    expect(await store.list()).toEqual([])
  })
  it('overwrites an entry on each save and serialises save/remove', async () => {
    const store = new RecoveryStore(dir)
    const first = store.save(meta('w1', 1), bytes(5))
    const second = store.save(meta('w1', 2), bytes(8))
    const cleared = store.remove('w1')
    await Promise.all([first, second, cleared])
    expect(await store.list()).toEqual([])
    await store.save(meta('w1', 3), bytes(8))
    expect((await store.list())[0]).toMatchObject({ savedAt: 3, size: 8 })
  })
  it('never writes outside its folder and only ever its own files', async () => {
    const store = new RecoveryStore(dir)
    expect(validRecoveryId('../evil')).toBe(false)
    expect(validRecoveryId('a/b')).toBe(false)
    expect(validRecoveryId('2f3c-1-1')).toBe(true)
    await expect(store.save({ ...meta('a'), id: '../escape' }, bytes(3))).rejects.toThrow(/Invalid/)
    await store.save(meta('ok'), bytes(3))
    expect((await readdir(dir)).map(n => n.replace(/\.g-[0-9a-f-]{36}/, '')).sort()).toEqual(['ok.json', 'ok.xlsx'])
    // The real workbook path is metadata only; nothing is written there.
    expect(existsSync('C:\\Users\\me\\Budget.xlsx')).toBe(false)
  })
  it('ignores incomplete or damaged entries and cleans leftovers', async () => {
    // A clock past the staleness threshold: these leftovers are abandoned.
    const store = new RecoveryStore(dir, () => Date.now() + STALE_MS * 2)
    await store.save(meta('good'), bytes(4))
    await writeFile(join(dir, 'orphan.xlsx'), bytes(4))           // crashed between the two writes
    await writeFile(join(dir, 'bad.json'), '{not json')
    await writeFile(join(dir, 'bad.xlsx'), bytes(4))
    await writeFile(join(dir, 'nodata.json'), JSON.stringify(meta('nodata')))
    await writeFile(join(dir, 'x.xlsx.123.tmp'), 'partial')
    expect((await store.list()).map(e => e.id)).toEqual(['good'])
    const files = await readdir(dir)
    expect(files).not.toContain('orphan.xlsx')
    expect(files).not.toContain('x.xlsx.123.tmp')
    await expect(store.read('bad')).rejects.toThrow()
  })
  it('rejects empty payloads', async () => {
    const store = new RecoveryStore(dir)
    await expect(store.save(meta('e'), new Uint8Array(0))).rejects.toThrow()
    expect(await store.list()).toEqual([])
  })
})

describe('RecoveryStore concurrency (review fixes)', () => {
  it('never deletes a temp file or half-written copy that may still be in use', async () => {
    const store = new RecoveryStore(dir)
    await store.save(meta('good'), bytes(4))
    // Another writer's fresh temp and a first save whose metadata is not written yet.
    await writeFile(join(dir, 'other.xlsx.abc.tmp'), 'partial')
    await writeFile(join(dir, 'writing.xlsx'), bytes(4))
    expect((await store.list()).map(e => e.id)).toEqual(['good'])
    expect((await readdir(dir)).map(n => n.replace(/\.g-[0-9a-f-]{36}/, '')).sort()).toEqual(['good.json', 'good.xlsx', 'other.xlsx.abc.tmp', 'writing.xlsx'])
  })
  it('a list() during a save does not break the save (its temp file is in use)', async () => {
    const store = new RecoveryStore(dir, () => Date.now() + STALE_MS * 2)
    const big = bytes(4 * 1024 * 1024)
    const saving = store.save(meta('w'), big)
    const listing = store.list()
    await expect(saving).resolves.toMatchObject({ size: big.length })
    await listing
    expect((await store.list()).map(e => e.id)).toEqual(['w'])
  })
  it('closing an entry while a save is in flight leaves nothing behind, and later saves are refused', async () => {
    const store = new RecoveryStore(dir)
    const saving = store.save(meta('c'), bytes(2 * 1024 * 1024))
    store.close('c')
    await expect(saving).rejects.toThrow(/closed/)
    await store.drain()
    expect(await readdir(dir)).toEqual([])
    await expect(store.save(meta('c'), bytes(4))).rejects.toThrow(/closed/)
    expect(await readdir(dir)).toEqual([])
    expect(store.busy).toBe(false)
  })
  it('closing mid-write (after the copy hit the disk) still removes it', async () => {
    const store = new RecoveryStore(dir)
    const saving = store.save(meta('m'), bytes(8 * 1024 * 1024))
    for (let i = 0; i < 2000 && !(await readdir(dir)).length; i++) await new Promise(r => setImmediate(r))
    expect((await readdir(dir)).length).toBeGreaterThan(0)
    store.close('m')
    await saving.catch(() => {})
    await store.drain()
    expect(await readdir(dir)).toEqual([])
  })
  it('close() removes an existing entry synchronously', async () => {
    const store = new RecoveryStore(dir)
    await store.save(meta('d'), bytes(4))
    store.close('d')
    expect(await readdir(dir)).toEqual([])
  })
})

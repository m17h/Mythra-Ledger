import { afterEach, beforeEach, expect, it } from 'vitest'
import { mkdtemp, open, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { RecoveryStore, MAX_RECOVERY_BYTES, STALE_MS, type RecoveryBoundary } from './store'

let dir: string
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-generations-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })
const info = { id: 'entry', sessionId: 'session', path: null, title: 'Book', savedAt: 1 }
const journal = '{"t":"c","s":"Sheet1","k":0,"v":42}\n'
const boundaries: RecoveryBoundary[] = ['base-written', 'base-renamed', 'directory-synced', 'manifest-written', 'manifest-renamed', 'manifest-synced', 'old-generation-removed']
const committed = (step: RecoveryBoundary) => ['manifest-renamed', 'manifest-synced', 'old-generation-removed'].includes(step)

for (const fileBase of [false, true]) for (const step of boundaries) it(`keeps a consistent ${fileBase ? 'file' : 'snapshot'} base/journal after failure at ${step}`, async () => {
  let armed = false
  const store = new RecoveryStore(dir, Date.now, { checkpoint: s => { if (armed && s === step) throw new Error('injected') } })
  if (fileBase) {
    const path = join(dir, 'original.xlsx')
    await writeFile(path, new Uint8Array([1]))
    await store.appendJournal({ ...info, path }, journal, { fileBase: path })
  } else { await store.save(info, new Uint8Array([1])); await store.appendJournal(info, journal) }
  armed = true
  await expect(store.save({ ...info, savedAt: 2 }, new Uint8Array([2]))).rejects.toThrow('injected')
  // A fresh process reads just the manifest, never guesses from filenames or combines generations.
  const restarted = new RecoveryStore(dir)
  const read = await restarted.readWithJournal(info.id)
  expect([...read.bytes]).toEqual(committed(step) ? [2] : [1])
  expect(read.journal).toBe(committed(step) ? '' : journal)
  expect(await restarted.list()).toHaveLength(1)
})

it('commits external staging files and the legacy byte-save API with identical generation semantics', async () => {
  const store = new RecoveryStore(dir)
  const first = await store.save(info, new Uint8Array([1]))
  expect(first.generation).toMatch(/^[0-9a-f-]{36}$/)
  await store.appendJournal(info, journal)
  const stage = await store.reserveSnapshot(info.id)
  await writeFile(stage, new Uint8Array([2]))
  const next = await store.commitSnapshot(info, stage)
  expect(next.generation).not.toBe(first.generation)
  expect((await store.readWithJournal(info.id)).journal).toBe('')
  expect((await readdir(dir)).sort()).toEqual([`entry.g-${next.generation}.xlsx`, 'entry.json'])
})

for (const fileBase of [false, true]) it(`migrates a legacy ${fileBase ? 'file' : 'snapshot'} entry without losing its journal`, async () => {
  const path = join(dir, 'original.xlsx')
  await writeFile(fileBase ? path : join(dir, 'entry.xlsx'), new Uint8Array([7]))
  const { createHash } = await import('node:crypto')
  const legacy = { ...info, size: 1, ...(fileBase ? { path, base: 'file', baseHash: createHash('sha256').update(new Uint8Array([7])).digest('hex') } : {}) }
  await writeFile(join(dir, 'entry.json'), JSON.stringify(legacy))
  await writeFile(join(dir, 'entry.journal'), journal)
  const store = new RecoveryStore(dir)
  expect((await store.readWithJournal('entry')).journal).toBe(journal)
  await store.appendJournal(info, journal)
  const read = await new RecoveryStore(dir).readWithJournal('entry')
  expect(read.info.generation).toBeTruthy()
  expect([...read.bytes]).toEqual([7])
  expect(read.journal).toBe(journal + journal)
  expect(await readdir(dir)).not.toContain('entry.journal')
})

for (const step of ['base-written', 'journal-written', 'directory-synced', 'manifest-written', 'manifest-renamed', 'manifest-synced', 'old-generation-removed'] as RecoveryBoundary[]) it(`migration is restartable at ${step}`, async () => {
  await writeFile(join(dir, 'entry.xlsx'), new Uint8Array([3]))
  await writeFile(join(dir, 'entry.journal'), journal)
  await writeFile(join(dir, 'entry.json'), JSON.stringify({ ...info, size: 1 }))
  const store = new RecoveryStore(dir, Date.now, { checkpoint: s => { if (s === step) throw new Error('injected') } })
  await expect(store.appendJournal(info, 'next\n')).rejects.toThrow('injected')
  const read = await new RecoveryStore(dir).readWithJournal('entry')
  expect([...read.bytes]).toEqual([3])
  expect(read.journal).toBe(journal)
})

it('does not discard a prior recovery entry for an oversized, empty, or missing staging file', async () => {
  const store = new RecoveryStore(dir)
  await store.save(info, new Uint8Array([4])); await store.appendJournal(info, journal)
  for (const size of [0, MAX_RECOVERY_BYTES + 1]) {
    const staging = await store.reserveSnapshot('entry'), fh = await open(staging, 'w')
    try { await fh.truncate(size) } finally { await fh.close() }
    await expect(store.commitSnapshot(info, staging)).rejects.toThrow()
    expect((await store.readWithJournal('entry')).journal).toBe(journal)
  }
  const staging = await store.reserveSnapshot('entry')
  await expect(store.commitSnapshot(info, staging)).rejects.toThrow()
  expect([...(await store.read('entry')).bytes]).toEqual([4])
})

it('collects stale unreferenced generations but retains the current generation', async () => {
  const store = new RecoveryStore(dir)
  const current = await store.save(info, new Uint8Array([5]))
  await writeFile(join(dir, 'entry.g-00000000-0000-0000-0000-000000000000.xlsx'), 'orphan')
  await new RecoveryStore(dir, () => Date.now() + 2 * STALE_MS).list()
  expect(await readdir(dir)).toEqual(expect.arrayContaining(['entry.json', `entry.g-${current.generation}.xlsx`]))
  expect(await readdir(dir)).not.toContain('entry.g-00000000-0000-0000-0000-000000000000.xlsx')
  expect(JSON.parse(await readFile(join(dir, 'entry.json'), 'utf8')).generation).toBe(current.generation)
})

it('serializes recovery reads with manifest publication and old-generation collection', async () => {
  let release!: () => void, reached!: () => void, armed = false
  const gate = new Promise<void>(r => { release = r }), ready = new Promise<void>(r => { reached = r })
  const store = new RecoveryStore(dir, Date.now, { checkpoint: async step => {
    if (armed && step === 'manifest-written') { reached(); await gate }
  } })
  await store.save(info, new Uint8Array([1])); await store.appendJournal(info, journal)
  armed = true
  const saving = store.save(info, new Uint8Array([2]))
  await ready
  let readFinished = false
  const reading = store.readWithJournal('entry').then(read => { readFinished = true; return read })
  await new Promise(r => setTimeout(r, 10))
  expect(readFinished).toBe(false)
  release(); await saving
  const read = await reading
  expect([...read.bytes]).toEqual([2])
  expect(read.journal).toBe('')
})

it('invalidates continuation when manifest publication fails after selecting a file journal', async () => {
  let armed = false
  const store = new RecoveryStore(dir, Date.now, { checkpoint: step => {
    if (armed && step === 'manifest-renamed') throw new Error('sync failed')
  } })
  const path = join(dir, 'original.xlsx')
  await writeFile(path, new Uint8Array([1]))
  armed = true
  await expect(store.appendJournal(info, journal, { fileBase: path })).rejects.toThrow('sync failed')
  await expect(store.appendJournal(info, journal)).rejects.toThrow('snapshot is required')
  armed = false
  await store.save(info, new Uint8Array([2]))
  await expect(store.appendJournal(info, journal)).resolves.toBeUndefined()
})

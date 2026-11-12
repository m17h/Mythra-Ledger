import { afterEach, expect, it } from 'vitest'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { contentHash, OpenedFiles } from './openedFiles'
import { RecoveryStore } from '../recovery/store'
let dir = ''
afterEach(async () => { if (dir) await rm(dir, { recursive: true, force: true }) })
it('binds recovery to the bytes opened, not a replacement before the first flush', async () => {
  dir = await mkdtemp(join(tmpdir(), 'cellar-opened-'))
  const path = join(dir, 'café-😀.xlsx'), identities = new OpenedFiles()
  await writeFile(path, 'opened bytes')
  identities.record(1, path, contentHash(new Uint8Array(await readFile(path))))
  expect(identities.digest(2, path)).toBeUndefined()
  expect(identities.digest(1, join(dir, 'other.xlsx'))).toBeUndefined()
  const store = new RecoveryStore(join(dir, 'recovery'))
  await writeFile(path, 'external replacement')
  await expect(store.appendJournal({ id: 'entry', sessionId: 's', path, title: 'Book', savedAt: 1 }, '{}\n', { fileBase: path, expectedHash: identities.digest(1, path) })).rejects.toThrow(/changed since it was opened/)
  expect(await store.list()).toEqual([])
  // A successfully saved revision replaces the identity; it does not re-hash unrelated disk bytes.
  identities.record(1, path, contentHash(new TextEncoder().encode('external replacement')))
  await store.appendJournal({ id: 'entry', sessionId: 's', path, title: 'Book', savedAt: 1 }, '{}\n', { fileBase: path, expectedHash: identities.digest(1, path) })
  expect(await store.list()).toHaveLength(1)
  identities.forget(1)
  expect(identities.digest(1, path)).toBeUndefined()
})
it('hashes chunked save output without joining it', () => {
  const a = new TextEncoder().encode('hello'), b = new TextEncoder().encode('😀')
  expect(contentHash([a, b])).toBe(contentHash(new TextEncoder().encode('hello😀')))
})

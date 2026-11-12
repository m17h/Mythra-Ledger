import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { atomicWrite, writeFileAtomic } from './atomicFile'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-atomic-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

describe('writeFileAtomic (PDF export)', () => {
  it('preserves the old destination and cleans a partially written stream on producer failure', async () => {
    const path = join(dir, 'stream.xlsx')
    await writeFile(path, 'old')
    async function* chunks() { yield new Uint8Array(5 * 1024 * 1024).fill(1); throw new Error('Injected stream failure') }
    await expect(atomicWrite(path, chunks())).rejects.toThrow('Injected stream failure')
    expect(await readFile(path, 'utf8')).toBe('old')
    expect(await readdir(dir)).toEqual(['stream.xlsx'])
  })
  for (const name of ['a'.repeat(225) + '.xlsx', 'café-東京-😀.xlsx']) it(`atomically replaces a valid ${name.startsWith('aaa') ? 'long' : 'Unicode'} filename`, async () => {
    const path = join(dir, name)
    await writeFile(path, 'previous')
    await atomicWrite(path, [new TextEncoder().encode('hello '), new TextEncoder().encode('😀')])
    expect(await readFile(path, 'utf8')).toBe('hello 😀')
    expect(await readdir(dir)).toEqual([name])
  })
  it('creates and replaces files without leaving temp files', async () => {
    const target = join(dir, 'Report.pdf')
    await writeFileAtomic(target, 'one')
    await writeFileAtomic(target, 'two')
    expect(await readFile(target, 'utf8')).toBe('two')
    expect(await readdir(dir)).toEqual(['Report.pdf'])
  })
  it('keeps the previous file when the replace fails, and cleans up', async () => {
    // A directory at the target path makes the final rename fail after the data was written.
    const target = join(dir, 'Report.pdf')
    await mkdir(target)
    await writeFile(join(target, 'keep.txt'), 'old')
    await expect(writeFileAtomic(target, 'new')).rejects.toThrow()
    expect(await readFile(join(target, 'keep.txt'), 'utf8')).toBe('old')
    expect(await readdir(dir)).toEqual(['Report.pdf'])
  })
})

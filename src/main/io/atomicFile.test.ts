import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { writeFileAtomic } from './atomicFile'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-atomic-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

describe('writeFileAtomic (PDF export)', () => {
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

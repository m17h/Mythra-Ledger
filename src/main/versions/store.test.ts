import { mkdtemp, mkdir, readdir, readFile, rename, rm, stat, utimes, writeFile, copyFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createHash } from 'node:crypto'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { decryptPackage, isEncryptedFile } from '../crypto/office'
import { sealed } from '../crypto/sealed'
import { DEFAULT_LIMITS, type VersionInfo } from '../../shared/versions'
import { atomicWrite } from '../io/atomicFile'
import { VersionStore } from './store'
import { fit, thin } from './thin'

const MB = 1024 * 1024, HOUR = 3600_000, DAY = 24 * HOUR
let root: string, dir: string, file: string, clock: number, free: number, store: VersionStore, logged: string[]
const sha = (s: string) => createHash('sha256').update(s).digest('hex')
const make = () => new VersionStore(dir, { now: () => clock, free: async () => free, log: (w) => logged.push(w) })
beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), 'ledger-versions-'))
  dir = join(root, 'Versions'); file = join(root, 'Book.xlsx')
  clock = 1_800_000_000_000; free = 1e12; logged = []
  store = make()
})
afterEach(async () => { await store.idle(); await rm(root, { recursive: true, force: true }) })
const save = async (text: string, path = file, password?: string) => { clock += HOUR; await store.hold(path); await writeFile(path, text); return store.saved(path, password) }
const texts = async (path = file, s = store) => Promise.all((await s.list(path)).versions.map(async (v) => Buffer.from((await s.read(path, v.id)).bytes).toString()))
const folder = async () => { const b = (await readdir(dir)).filter((n) => /^[0-9a-f]{32}$/.test(n)); expect(b).toHaveLength(1); return join(dir, b[0]) }

describe('versions of a workbook', () => {
  it('are stored after a save, once for the same contents, newest first', async () => {
    await save('one'); await save('one'); await save('two')
    expect(await texts()).toEqual(['two', 'one'])
    const { versions } = await store.list(file)
    expect(versions[0]).toMatchObject({ savedAt: clock, size: 3, kind: 'save', hash: sha('two') })
    expect(await store.usage()).toEqual({ workbooks: 1, versions: 2, bytes: 6 })
    // Known to the next start of the app too.
    expect(await texts(file, make())).toEqual(['two', 'one'])
    if (process.platform !== 'win32') {
      expect((await stat(dir)).mode & 0o777).toBe(0o700)
      for (const f of await readdir(await folder())) expect((await stat(join(await folder(), f))).mode & 0o777).toBe(0o600)
    }
  })
  it('begin with the file as it was before the first change', async () => {
    await writeFile(file, 'from Excel')
    const then = new Date(clock - 400 * DAY)
    await utimes(file, then, then)
    store.edited(file, sha('from Excel')); store.edited(file, sha('from Excel'))
    await save('mine')
    expect(await texts()).toEqual(['mine', 'from Excel'])
    expect((await store.list(file)).versions[1]).toMatchObject({ kind: 'original', savedAt: then.getTime() })
    store.edited(file, sha('mine'))
    await save('mine 2')
    expect(await texts()).toEqual(['mine 2', 'mine', 'from Excel'])
  })
  it('are of workbooks only, and not of one the user leaves out', async () => {
    const csv = join(root, 'a.csv')
    expect(await save('1,2', csv)).toBeNull()
    await save('one')
    await store.setOff(file, true)
    await save('two')
    expect(await store.list(file)).toMatchObject({ off: true, versions: [{ hash: sha('one') }] })
    await store.remove(file, (await store.list(file)).versions.map((v) => v.id))
    expect((await make().list(file)).off).toBe(true)
    await store.setOff(file, false)
    expect((await store.list(file)).off).toBe(false)
    expect((await readdir(dir)).filter((n) => n.length === 32)).toEqual([])
    await store.setLimits({ ...DEFAULT_LIMITS, on: false })
    await save('three')
    expect((await store.list(file)).versions).toEqual([])
  })
  it('follow a file that is renamed or moved, not one that is copied', async () => {
    await save('one'); await save('two')
    const moved = join(root, 'Budget.xlsx'), copy = join(root, 'Copy.xlsx')
    await copyFile(file, copy)
    await store.opened(copy, sha('two'))
    expect(await texts(copy)).toEqual([])
    await rename(file, moved)
    await store.opened(moved, sha('two'))
    expect(await texts(moved)).toEqual(['two', 'one'])
    expect(await texts(file)).toEqual([])
    await save('three', moved)
    expect(await texts(moved, make())).toEqual(['three', 'two', 'one'])
    expect(await texts(file)).toEqual([])
    // Changed by another program and then moved: the same file on the disk.
    await writeFile(moved, 'by Excel')
    await rename(moved, file)
    await store.opened(file, sha('by Excel'))
    expect(await texts(file)).toEqual(['three', 'two', 'one'])
  })
  it('can be named, kept and deleted', async () => {
    await save('one'); await save('two')
    const [two, one] = (await store.list(file)).versions
    await store.update(file, one.id, { name: '  Before the audit  ' })
    await store.update(file, two.id, { kept: true })
    expect((await make().list(file)).versions).toMatchObject([{ kept: true }, { name: 'Before the audit' }])
    await store.update(file, one.id, { name: '' })
    expect((await store.list(file)).versions[1].name).toBeUndefined()
    await store.remove(file, [two.id, '../../x', 5])
    expect(await texts()).toEqual(['one'])
    await expect(store.update(file, two.id, { kept: true })).rejects.toThrow('no longer there')
    await expect(store.read(file, '../index')).rejects.toThrow('no longer there')
    const kept = await store.add(file, [Buffer.from('shown')], { name: 'Now', kept: true })
    expect(kept).toMatchObject({ kind: 'current', name: 'Now', kept: true })
    expect(await texts()).toEqual(['shown', 'one'])
    await store.addFile(file, { name: 'On disk' })
    expect((await store.list(file)).versions.map((v) => v.name)).toEqual(['On disk', 'Now', undefined])
    await store.removeAll()
    expect(await store.usage()).toEqual({ workbooks: 0, versions: 0, bytes: 0 })
  })
  it('have a summary only as long as the version it is about is there', async () => {
    await save('one'); await save('two'); await save('three')
    const [three, two] = (await store.list(file)).versions
    await store.update(file, three.id, { summary: { against: two.id, cells: 2, sheets: [{ name: 'A', change: 'changed', cells: 2 }, { name: 5, change: 'x' }] } })
    expect((await make().list(file)).versions[0].summary).toEqual({ against: two.id, cells: 2, sheets: [{ name: 'A', change: 'changed', cells: 2 }] })
    await store.remove(file, [two.id])
    expect((await store.list(file)).versions[0].summary).toBeUndefined()
  })
})

describe('limits', () => {
  const v = (at: number, more: Partial<VersionInfo> = {}): VersionInfo => ({ id: `${at}-00000000`, savedAt: at, size: 1, hash: '', kind: 'save', ...more })
  it('make old versions sparser, and the same when applied again', () => {
    const now = 1_800_000_000_000, all = Array.from({ length: 3000 }, (_, i) => v(now - i * 30 * 60_000 - 1000)), limits = { ...DEFAULT_LIMITS, perWorkbook: 1000 }
    const gone = thin(all, limits, now), left = all.filter((x) => !gone.has(x.id))
    expect(left.slice(0, 48)).toEqual(all.slice(0, 48)) // half an hour apart: all of a day
    expect(left.length).toBeGreaterThan(48 + 6 * 24); expect(left.length).toBeLessThan(48 + 7 * 24 + 60)
    expect(thin(left, limits, now).size).toBe(0)
    expect(all.length - thin(all, DEFAULT_LIMITS, now).size).toBe(50)
  })
  it('spare what the user keeps', () => {
    const now = 1_800_000_000_000, old = now - 200 * DAY
    expect([...thin([v(now), v(old, { kept: true }), v(old - 1, { name: 'x' }), v(old - 2)], DEFAULT_LIMITS, now)]).toEqual([`${old - 2}-00000000`])
    const a = { versions: [v(5, { size: 10 }), v(1, { size: 10, kept: true })] }, b = { versions: [v(4, { size: 10 }), v(3, { size: 10 }), v(2, { size: 10 })] }
    expect(fit([a, b], 30).map(([, x]) => x.savedAt)).toEqual([2, 3])
    expect(fit([a, b], 5).map(([, x]) => x.savedAt)).toEqual([2, 3, 4, 5])
  })
  it('of the space hold for all workbooks together, and large files are left out with the reason', async () => {
    await store.setLimits({ on: true, perWorkbook: 50, days: 0, totalMB: 10 })
    const other = join(root, 'Other.xlsx'), big = (c: string, mb: number) => c.repeat(mb * MB)
    await save(big('a', 2), other)
    for (const c of 'bcdef') await save(big(c, 2))
    expect((await store.usage()).bytes).toBeLessThanOrEqual(10 * MB)
    expect((await store.list(other)).versions).toHaveLength(1)
    expect((await store.list(file)).versions).toHaveLength(4)
    await save(big('g', 3))
    expect(await store.list(file)).toMatchObject({ problem: expect.stringContaining('3 MB'), versions: { length: 4 } })
    await save('small again')
    expect((await store.list(file)).problem).toBeUndefined()
    for (const x of (await store.list(file)).versions) await store.update(file, x.id, { kept: true })
    await store.update(other, (await store.list(other)).versions[0].id, { kept: true })
    await expect(store.add(file, [Buffer.alloc(2 * MB)], {})).rejects.toThrow('fill the space')
    free = 100
    await store.removeAll()
    await save('no space')
    expect((await store.list(file)).problem).toContain('free space')
  })
  it('are read from a damaged file as the standard ones', async () => {
    await mkdir(dir)
    await writeFile(join(dir, 'settings.json'), '{"on":true,"perWorkbook":-5,"days":"x","totalMB":1e99}')
    expect(await store.limits()).toEqual({ on: true, perWorkbook: 1, days: 90, totalMB: 1024 * 1024 })
    await writeFile(join(dir, 'settings.json'), '{')
    expect(await make().limits()).toEqual(DEFAULT_LIMITS)
  })
})

describe('a damaged or tampered folder', () => {
  it('is read again from the files, and what is there is kept', async () => {
    await save('one'); await save('two')
    for (const bad of ['', '{', 'null', '{"path":5,"versions":[]}', '[]']) {
      await writeFile(join(await folder(), 'index.json'), bad)
      const again = make(), { versions } = await again.list(file)
      expect(await texts(file, again)).toEqual(['two', 'one'])
      expect(versions.every((v) => v.kept)).toBe(true)
    }
    await rm(join(await folder(), 'index.json'))
    store = make()
    await save('three')
    expect(await texts()).toEqual(['three', 'two', 'one'])
  })
  it('never leads outside it, and leaves out what is not a version', async () => {
    await save('one')
    const f = await folder(), index = JSON.parse(await readFile(join(f, 'index.json'), 'utf8'))
    await writeFile(join(root, 'secret.xlsx'), 'secret')
    index.versions.push({ ...index.versions[0], id: '../../secret' }, { ...index.versions[0], id: '1800000000000-ffffffff' }, null, 7, { ...index.versions[0], id: undefined })
    index.versions[0].name = { toString: 1 }; index.versions[0].summary = { against: 5 }
    await writeFile(join(f, 'index.json'), JSON.stringify(index))
    await writeFile(join(f, '1800000000001-aaaaaaaa.xlsx'), 'left by a crash')
    await writeFile(join(f, '.half.tmp'), 'half')
    await mkdir(join(f, '1800000000002-aaaaaaaa.xlsx'))
    store = make()
    const { versions } = await store.list(file)
    expect(versions).toHaveLength(2)
    expect(versions.some((v) => v.kept || v.name || v.summary)).toBe(false)
    expect((await readdir(f)).some((n) => n.startsWith('.half'))).toBe(false)
    await expect(store.read(file, '../../secret')).rejects.toThrow()
    await store.remove(file, ['../../secret'])
    expect(await readFile(join(root, 'secret.xlsx'), 'utf8')).toBe('secret')
  })
  it('does not open a version that was changed', async () => {
    await save('one')
    const { versions: [v] } = await store.list(file)
    await writeFile(join(await folder(), `${v.id}.xlsx`), 'two')
    await expect(store.read(file, v.id)).rejects.toThrow('damaged')
  })
})

describe('encrypted workbooks', () => {
  it('are stored as they are, and older versions are encrypted once there is a password', async () => {
    await save('open one'); await save('open two')
    const [two] = (await store.list(file)).versions
    await store.update(file, two.id, { name: 'Named', summary: { against: null, cells: 1, sheets: [{ name: 'Secret plans', change: 'added', cells: 1 }] } })
    const chunks = await sealed([Buffer.from('locked')], 'pw')
    clock += HOUR
    await atomicWrite(file, chunks)
    await store.saved(file, 'pw'); await store.idle()
    const { versions } = await store.list(file)
    expect(versions.map((v) => v.encrypted)).toEqual([true, true, true])
    expect(versions[1]).toMatchObject({ name: 'Named', savedAt: two.savedAt })
    expect(versions[1].summary).toBeUndefined()
    for (const [i, text] of ['locked', 'open two', 'open one'].entries()) {
      const { bytes } = await store.read(file, versions[i].id)
      expect(isEncryptedFile(bytes)).toBe(true)
      expect(Buffer.from(await decryptPackage(bytes, 'pw')).toString()).toBe(text)
    }
    const f = await folder()
    for (const n of await readdir(f)) { const b = await readFile(join(f, n)); for (const s of ['open one', 'open two', 'locked', 'Secret plans']) expect(b.includes(s)).toBe(false) }
    expect(logged).toEqual([])
  })
})

describe('saving', () => {
  it('never waits for more than the copy of the same file, and is not blocked by it', async () => {
    const other = join(root, 'Other.xlsx')
    await writeFile(other, 'x'.repeat(8 * MB)); await writeFile(file, 'y'.repeat(8 * MB))
    store.edited(other, undefined); store.edited(file, undefined)
    await store.hold(file)
    await atomicWrite(file, 'new')
    expect(await readFile(file, 'utf8')).toBe('new')
    await store.saved(file)
    expect((await texts()).map((t) => t.length)).toEqual([3, 8 * MB])
  })
  it('that fails leaves the next one to be stored', async () => {
    await save('one')
    await store.hold(file); store.letGo(file)
    await save('two')
    expect(await texts()).toEqual(['two', 'one'])
    // Held: the file may be half written.
    await store.hold(file)
    store.edited(file, undefined); await store.idle()
    expect(await texts()).toEqual(['two', 'one'])
  })
  it('of a file that is gone again is only noted', async () => {
    expect(await store.saved(join(root, 'never.xlsx'))).toBeNull()
    expect(logged).toHaveLength(1)
    expect(store.busy).toBe(false)
  })
})

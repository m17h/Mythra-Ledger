/**
 * Versions of saved workbooks, on this computer only: <dir>/<workbook>/index.json and one file per
 * version, byte for byte as the workbook was saved (so an encrypted workbook stays encrypted).
 * Files are for the user alone (0600 in a 0700 folder; on Windows the profile's own rights).
 * A workbook is known by its path; one that was renamed or moved is recognised when it is opened.
 * The index is replaced in one go; a damaged one is built again from the file names.
 * Plain Node (no Electron), so it is testable.
 */
import { createHash, randomBytes, randomUUID, type Hash } from 'node:crypto'
import { chmod, mkdir, open, readdir, readFile, rename, rm, stat, statfs, type FileHandle } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { writeAndSync, writeFileAtomic } from '../io/atomicFile'
import { encryptPackage } from '../crypto/office'
import { WORKBOOK } from '../../shared/fileTypes'
import { MAX_VERSION_NAME, maxFileBytes, readLimits, readSummary, type VersionInfo, type VersionKind, type VersionLimits, type VersionList, type VersionSummary, type VersionUsage } from '../../shared/versions'
import { fit, isKept, thin } from './thin'

interface Book { id: string; path: string; created: number; ino: number; off?: boolean; versions: VersionInfo[] }

const BOOK = /^[0-9a-f]{32}$/, VERSION = /^\d{10,16}-[0-9a-f]{8}$/, HASH = /^(?:[0-9a-f]{64})?$/
const KINDS: readonly VersionKind[] = ['save', 'original', 'current']
const MAX_INDEX = 4 * 1024 * 1024, MAX_VERSIONS = 5000, CHUNK = 1024 * 1024
/** Always left free on the disk. */
const SPARE = 1024 * 1024 * 1024
/** A save waits this long at most for a copy of the same file. */
const HOLD_WAIT = 1500, HOLD_FOR = 120_000
const MB = 1024 * 1024

export const validVersionId = (id: unknown): id is string => typeof id === 'string' && VERSION.test(id)
const samePath = (a: string, b: string): boolean => keyOf(a) === keyOf(b)
const keyOf = (p: string): string => (process.platform === 'linux' ? resolve(p) : resolve(p).toLowerCase())
const isEncrypted = (head: Uint8Array): boolean => [0xd0, 0xcf, 0x11, 0xe0].every((x, i) => head[i] === x)
const newest = (a: VersionInfo, b: VersionInfo): number => b.savedAt - a.savedAt || (a.id < b.id ? 1 : -1)
const nameOf = (v: unknown): string | undefined => (typeof v === 'string' && v.trim() ? v.trim().slice(0, MAX_VERSION_NAME) : undefined)
const sizeText = (n: number): string => (n >= 1024 * MB ? `${(n / 1024 / MB).toFixed(1)} GB` : `${Math.max(1, Math.round(n / MB))} MB`)

function readVersion(v: unknown): VersionInfo | null {
  const o = v as Partial<VersionInfo> | null
  if (!o || typeof o !== 'object' || !validVersionId(o.id) || !Number.isFinite(o.savedAt) || typeof o.hash !== 'string' || !HASH.test(o.hash)) return null
  const name = nameOf(o.name), summary = readSummary(o.summary)
  return { id: o.id, savedAt: o.savedAt!, size: 0, hash: o.hash, kind: KINDS.includes(o.kind!) ? o.kind! : 'save', ...(name ? { name } : {}), ...(o.kept === true ? { kept: true } : {}), ...(o.encrypted === true ? { encrypted: true } : {}), ...(summary && !o.encrypted ? { summary } : {}) }
}

export interface StoreOptions { now?: () => number; free?: (dir: string) => Promise<number>; log?: (what: string, error: unknown) => void }
interface Job { done: Promise<unknown>; abort: AbortController; started?: boolean }

export class VersionStore {
  private books: Promise<Map<string, Book>> | null = null
  private limitsNow: Promise<VersionLimits> | null = null
  private chain: Promise<unknown> = Promise.resolve()
  private waiting = 0
  /** Copies of a file that wait or run, and files that are about to be written. */
  private jobs = new Map<string, Set<Job>>()
  private held = new Map<string, number>()
  private problems = new Map<string, string>()
  private readonly now: () => number
  private readonly free: (dir: string) => Promise<number>
  private readonly log: (what: string, error: unknown) => void

  constructor(readonly dir: string, o: StoreOptions = {}) {
    this.now = o.now ?? Date.now
    this.free = o.free ?? (async (dir) => { const s = await statfs(dir); return s.bavail * s.bsize })
    this.log = o.log ?? ((what, error) => console.error(what, error))
  }

  // ----- reading what is there ------------------------------------------------------------

  private file(book: Book, id: string): string { if (!validVersionId(id)) throw new Error('Unknown version.'); return join(this.dir, book.id, `${id}.xlsx`) }
  private all(): Promise<Map<string, Book>> { return (this.books ??= this.load()) }
  private async load(): Promise<Map<string, Book>> {
    const books = new Map<string, Book>()
    const names = await readdir(this.dir).catch(() => [] as string[])
    const ids = names.filter((n) => BOOK.test(n))
    for (let i = 0; i < ids.length; i += 8) for (const b of await Promise.all(ids.slice(i, i + 8).map((id) => this.loadBook(id)))) if (b) books.set(b.id, b)
    return books
  }
  private async loadBook(id: string): Promise<Book | null> {
    const folder = join(this.dir, id)
    try {
      const files = await readdir(folder)
      let index: Partial<Book> | null = null
      try {
        if ((await stat(join(folder, 'index.json'))).size > MAX_INDEX) throw new Error('too large')
        const data: unknown = JSON.parse(await readFile(join(folder, 'index.json'), 'utf8'))
        if (data && typeof data === 'object' && typeof (data as Book).path === 'string' && Array.isArray((data as Book).versions)) index = data as Partial<Book>
      } catch { /* damaged or missing */ }
      const known = new Map<string, VersionInfo>()
      for (const raw of index?.versions?.slice(0, MAX_VERSIONS) ?? []) { const v = readVersion(raw); if (v) known.set(v.id, v) }
      const versions: VersionInfo[] = []
      for (const f of files) {
        // What a crash left half written.
        if (f.startsWith('.')) { await rm(join(folder, f), { force: true }).catch(() => {}); continue }
        const vid = f.endsWith('.xlsx') ? f.slice(0, -5) : ''
        if (!validVersionId(vid)) continue
        const info = await stat(join(folder, f)).catch(() => null)
        if (!info?.isFile() || !info.size) continue
        // Not in the index: written just before a crash. Without an index nobody knows what the
        // user wanted to keep, so everything is kept.
        const v = known.get(vid) ?? { id: vid, savedAt: Number(vid.split('-')[0]), size: 0, hash: '', kind: 'save' as const, ...(index ? {} : { kept: true }), ...(await this.sniff(join(folder, f)) ? { encrypted: true } : {}) }
        versions.push({ ...v, size: info.size })
      }
      if (!versions.length && !index?.off) { await rm(folder, { recursive: true, force: true }).catch(() => {}); return null }
      const path = typeof index?.path === 'string' && index.path.length < 4096 ? index.path : await this.pathNote(folder)
      return { id, path, created: Number(index?.created) || 0, ino: Number(index?.ino) || 0, ...(index?.off === true ? { off: true } : {}), versions: versions.sort(newest) }
    } catch (e) { this.log('Could not read versions:', e); return null }
  }
  private async sniff(file: string): Promise<boolean> {
    const fh = await open(file, 'r').catch(() => null)
    if (!fh) return false
    try { const b = Buffer.alloc(8); await fh.read(b, 0, 8, 0); return isEncrypted(b) } finally { await fh.close() }
  }
  /** The path, in a file of its own that is written once: it finds the workbook again when the index is lost. */
  private async pathNote(folder: string): Promise<string> { return (await readFile(join(folder, 'path.txt'), 'utf8').catch(() => '')).slice(0, 4096) }

  private async bookOf(path: string): Promise<Book | undefined> { for (const b of (await this.all()).values()) if (b.path && samePath(b.path, path)) return b; return undefined }
  private async need(path: string, id: unknown): Promise<{ book: Book; v: VersionInfo }> {
    const book = await this.bookOf(path), v = book?.versions.find((x) => x.id === id)
    if (!book || !v) throw new Error('This version is no longer there.')
    return { book, v }
  }

  // ----- writing ----------------------------------------------------------------------------

  private serial<T>(work: () => Promise<T>): Promise<T> {
    this.waiting++
    const next = this.chain.then(work).finally(() => { this.waiting-- })
    this.chain = next.catch(() => {})
    return next
  }
  get busy(): boolean { return this.waiting > 0 }
  async idle(): Promise<void> { while (this.waiting) await this.chain }

  private async make(folder: string): Promise<void> {
    await mkdir(folder, { recursive: true, mode: 0o700 })
    if (process.platform !== 'win32') await chmod(folder, 0o700)
  }
  private async write(book: Book): Promise<void> {
    const folder = join(this.dir, book.id)
    if (!book.versions.length && !book.off) { (await this.all()).delete(book.id); await rm(folder, { recursive: true, force: true }); return }
    await this.make(this.dir); await this.make(folder)
    if (await this.pathNote(folder) !== book.path) await writeFileAtomic(join(folder, 'path.txt'), book.path, { mode: 0o600 })
    await writeFileAtomic(join(folder, 'index.json'), JSON.stringify({ version: 1, path: book.path, created: book.created, ino: book.ino, ...(book.off ? { off: true } : {}), versions: book.versions }), { mode: 0o600 })
  }
  private async ensure(path: string): Promise<Book> {
    const found = await this.bookOf(path)
    if (found) return found
    const book: Book = { id: randomUUID().replaceAll('-', ''), path: resolve(path), created: 0, ino: 0, versions: [] }
    ;(await this.all()).set(book.id, book)
    return book
  }
  private async discard(gone: [Book, VersionInfo][]): Promise<void> {
    const touched = new Set<Book>()
    for (const [book, v] of gone) { book.versions = book.versions.filter((x) => x !== v); touched.add(book) }
    // The index first: a version it does not name would come back.
    for (const [book, v] of gone) await rm(this.file(book, v.id), { force: true }).catch((e) => this.log('Could not delete a version:', e))
    for (const book of touched) await this.write(book)
  }
  private async prune(): Promise<void> {
    const limits = await this.limits(), books = await this.all(), gone: [Book, VersionInfo][] = []
    for (const b of books.values()) { const out = thin(b.versions, limits, this.now()); for (const v of b.versions) if (out.has(v.id)) gone.push([b, v]) }
    await this.discard(gone)
    await this.discard(fit(books.values(), limits.totalMB * MB))
  }

  /** Why `size` more bytes are not stored, or null. */
  private async refusal(size: number): Promise<string | null> {
    const limits = await this.limits()
    if (size > maxFileBytes(limits)) return `This workbook has ${sizeText(size)}. Versions are kept of workbooks of up to ${sizeText(maxFileBytes(limits))} (a fifth of the space for versions, which you can change in Options).`
    let kept = 0
    for (const b of (await this.all()).values()) for (const v of b.versions) if (isKept(v)) kept += v.size
    if (kept + size > limits.totalMB * MB) return 'The versions you chose to keep fill the space for versions. Delete some, or allow more in Options.'
    await this.make(this.dir)
    if (await this.free(this.dir) < size + SPARE) return 'There is too little free space on the disk to keep more versions.'
    return null
  }

  /** `write` puts the contents into a new file and says what they are. Null: not stored. */
  private async store(book: Book, savedAt: number, kind: VersionKind, more: { name?: string; kept?: boolean }, write: (temp: string) => Promise<{ hash: string; size: number; encrypted: boolean } | null>): Promise<VersionInfo | null> {
    const folder = join(this.dir, book.id), temp = join(folder, `.${randomUUID()}.tmp`)
    await this.make(folder)
    try {
      const made = await write(temp)
      if (!made) return null
      const last = book.versions[0], extra = { ...(more.name ? { name: more.name } : {}), ...(more.kept ? { kept: true } : {}) }
      // The same contents again: one version is enough.
      const same = book.versions.find((v) => v.hash === made.hash && (v === last || kind === 'original'))
      if (same) { Object.assign(same, extra); await this.write(book); return same }
      // Two in one millisecond keep their order: the id decides between equal times.
      let at = Math.max(1e10, Math.floor(this.now()))
      while (book.versions.some((v) => v.id.startsWith(`${at}-`))) at++
      const v: VersionInfo = { id: `${at}-${randomBytes(4).toString('hex')}`, savedAt, size: made.size, hash: made.hash, kind, ...extra, ...(made.encrypted ? { encrypted: true } : {}) }
      await rename(temp, this.file(book, v.id))
      book.versions = [...book.versions, v].sort(newest)
      await this.write(book)
      await this.prune()
      return v
    } finally {
      await rm(temp, { force: true }).catch(() => {})
      if (!book.versions.length) await this.write(book).catch(() => {})
    }
  }

  /** Copy the file as it is on disk, in pieces, without keeping a save of it waiting. */
  private async copyFrom(path: string, temp: string, signal: AbortSignal, size: number): Promise<{ hash: string; size: number; encrypted: boolean } | null> {
    let from: FileHandle | undefined, to: FileHandle | undefined
    const hash: Hash = createHash('sha256'), buffer = Buffer.allocUnsafe(CHUNK)
    let done = 0, encrypted = false
    try {
      from = await open(path, 'r')
      const before = await from.stat()
      to = await open(temp, 'wx', 0o600)
      for (;;) {
        if (signal.aborted) return null
        const { bytesRead } = await from.read(buffer, 0, CHUNK, done)
        if (!bytesRead) break
        if (!done) encrypted = isEncrypted(buffer)
        const piece = buffer.subarray(0, bytesRead)
        hash.update(piece)
        await to.writev([piece])
        done += bytesRead
        if (done > size * 2 + CHUNK) return null
      }
      const after = await from.stat()
      // Another program wrote to it meanwhile.
      if (after.mtimeMs !== before.mtimeMs || after.size !== before.size || done !== after.size || !done) return null
      await from.close(); from = undefined
      await to.sync()
      return { hash: hash.digest('hex'), size: done, encrypted }
    } finally { await from?.close(); await to?.close() }
  }

  /** A copy of the file, once the work before it is done. */
  private capture(path: string, kind: VersionKind, skip: (book: Book | undefined) => boolean): Promise<VersionInfo | null> {
    const key = keyOf(path), abort = new AbortController(), job: Job = { done: Promise.resolve(), abort }
    const done = this.serial(async () => {
      job.started = true
      if (abort.signal.aborted || this.held.has(key) || !(await this.limits()).on) return null
      const known = await this.bookOf(path)
      if (known?.off || skip(known)) return null
      const info = await stat(path)
      const no = await this.refusal(info.size)
      if (no) { this.problems.set(key, no); return null }
      this.problems.delete(key)
      const book = known ?? await this.ensure(path)
      book.created = Math.floor(info.birthtimeMs); book.ino = info.ino
      return this.store(book, kind === 'original' ? info.mtimeMs : this.now(), kind, {}, (temp) => this.copyFrom(path, temp, abort.signal, info.size))
    }).catch((e) => { this.log('Could not keep a version:', e); return null })
    job.done = done
    const set = this.jobs.get(key) ?? new Set()
    this.jobs.set(key, set.add(job))
    void done.finally(() => { set.delete(job); if (!set.size && this.jobs.get(key) === set) this.jobs.delete(key) })
    return done
  }

  // ----- what the rest of main tells ----------------------------------------------------------

  /** Before the file is written. Windows cannot replace a file that is being read, so copies of it end first. */
  async hold(path: string): Promise<void> {
    const key = keyOf(path), jobs = [...this.jobs.get(key) ?? []]
    if (jobs.length) {
      let timer: ReturnType<typeof setTimeout> | undefined
      await Promise.race([Promise.all(jobs.map((j) => j.done)), new Promise<void>((ok) => { timer = setTimeout(ok, HOLD_WAIT) })])
      clearTimeout(timer)
      for (const j of jobs) j.abort.abort()
      // One that has not begun will do nothing.
      await Promise.all(jobs.map((j) => (j.started ? j.done : undefined)))
    }
    const until = this.now() + HOLD_FOR
    this.held.set(key, until)
    // A save that failed without telling.
    setTimeout(() => { if (this.held.get(key) === until) this.held.delete(key) }, HOLD_FOR).unref?.()
  }
  letGo(path: string): void { this.held.delete(keyOf(path)) }

  /** The file was opened: one that was renamed or moved brings its versions along. */
  opened(path: string, hash: string): Promise<void> {
    return this.serial(async () => {
      if (!WORKBOOK.test(path) || await this.bookOf(path)) return
      const books = [...(await this.all()).values()]
      if (!books.length) return
      const info = await stat(path)
      for (const b of books) {
        const same = b.versions[0]?.hash === hash || (b.ino !== 0 && b.ino === info.ino && b.created === Math.floor(info.birthtimeMs))
        // Still there under its old name: this one is a copy, with a history of its own.
        if (!same || !b.path || await stat(b.path).then(() => true, () => false)) continue
        b.path = resolve(path)
        return this.write(b)
      }
    }).catch((e) => this.log('Could not look for versions:', e))
  }
  /** The first change since it was opened or saved: what is in the file now will be written over. `hash`: its contents as opened. */
  edited(path: string, hash: string | undefined): void { if (WORKBOOK.test(path)) void this.capture(path, 'original', (b) => !!hash && !!b?.versions.some((v) => v.hash === hash)) }
  /** It was saved. With a password, versions from before it had one are encrypted now too. */
  saved(path: string, password?: string): Promise<VersionInfo | null> {
    this.letGo(path)
    const done = WORKBOOK.test(path) ? this.capture(path, 'save', () => false) : Promise.resolve(null)
    if (password !== undefined) void this.serial(() => this.encryptOld(path, password)).catch((e) => this.log('Could not encrypt older versions:', e))
    return done
  }
  private async encryptOld(path: string, password: string): Promise<void> {
    const book = await this.bookOf(path)
    for (const v of book?.versions.filter((x) => !x.encrypted) ?? []) {
      const old = this.file(book!, v.id), id = `${v.id.split('-')[0]}-${randomBytes(4).toString('hex')}`, hash = createHash('sha256')
      const parts: Uint8Array[] = []
      for await (const part of encryptPackage([await readFile(old)], password)) { hash.update(part); parts.push(part) }
      const size = await writeAndSync(this.file(book!, id), parts, { mode: 0o600 }), { summary: _s, ...rest } = v
      book!.versions = book!.versions.map((x) => (x === v ? { ...rest, id, size, hash: hash.digest('hex'), encrypted: true } : x))
      await this.write(book!)
      await rm(old, { force: true })
    }
  }

  // ----- what the window asks -----------------------------------------------------------------

  async list(path: string): Promise<VersionList> {
    await this.chain
    const book = await this.bookOf(path), limits = await this.limits()
    const versions = (book?.versions ?? []).map((v, i, all) => {
      const { summary, ...rest } = v
      return { ...rest, ...(summary && summary.against === (all[i + 1]?.id ?? null) ? { summary } : {}) }
    })
    let problem = limits.on && !book?.off ? this.problems.get(keyOf(path)) : undefined
    if (limits.on && !problem) { const info = await stat(path).catch(() => null); if (info && info.size > maxFileBytes(limits)) problem = await this.refusal(info.size) ?? undefined }
    return { versions, off: !!book?.off, limits, ...(problem ? { problem } : {}) }
  }
  async read(path: string, id: unknown): Promise<{ bytes: Uint8Array; info: VersionInfo }> {
    await this.chain
    const { book, v } = await this.need(path, id)
    const bytes = new Uint8Array(await readFile(this.file(book, v.id)))
    if (v.hash && createHash('sha256').update(bytes).digest('hex') !== v.hash) throw new Error('This version is damaged and cannot be opened.')
    return { bytes, info: v }
  }
  /** What the window shows now, as bytes of a file (already encrypted when the workbook is). */
  add(path: string, chunks: Uint8Array[], o: { name?: unknown; kept?: boolean }): Promise<VersionInfo> {
    return this.serial(async () => {
      const size = chunks.reduce((n, c) => n + c.length, 0), no = size ? await this.refusal(size) : 'There is nothing to keep.'
      if (no) throw new Error(no)
      const hash = createHash('sha256')
      for (const c of chunks) hash.update(c)
      const v = await this.store(await this.ensure(path), this.now(), 'current', { name: nameOf(o.name), kept: o.kept }, async (temp) => { await writeAndSync(temp, chunks, { mode: 0o600 }); return { hash: hash.digest('hex'), size, encrypted: isEncrypted(chunks[0]) } })
      if (!v) throw new Error('The version could not be stored.')
      return v
    })
  }
  /** The file as it is on disk, to keep. */
  addFile(path: string, o: { name?: unknown; kept?: boolean }): Promise<VersionInfo> {
    return this.serial(async () => {
      const info = await stat(path), no = await this.refusal(info.size)
      if (no) throw new Error(no)
      const book = await this.ensure(path)
      const v = await this.store(book, this.now(), 'save', { name: nameOf(o.name), kept: o.kept }, (temp) => this.copyFrom(path, temp, new AbortController().signal, info.size))
      if (!v) throw new Error('The version could not be stored.')
      return v
    })
  }
  update(path: string, id: unknown, change: { name?: unknown; kept?: unknown; summary?: unknown }): Promise<void> {
    return this.serial(async () => {
      const { book, v } = await this.need(path, id)
      if ('name' in change) { const name = nameOf(change.name); if (name) v.name = name; else delete v.name }
      if ('kept' in change) { if (change.kept === true) v.kept = true; else delete v.kept }
      if ('summary' in change && !v.encrypted) { const s: VersionSummary | undefined = readSummary(change.summary); if (s) v.summary = s }
      await this.write(book)
    })
  }
  remove(path: string, ids: unknown): Promise<void> {
    return this.serial(async () => {
      const book = await this.bookOf(path)
      if (book && Array.isArray(ids)) await this.discard(book.versions.filter((v) => ids.includes(v.id)).map((v) => [book, v]))
    })
  }
  setOff(path: string, off: boolean): Promise<void> {
    return this.serial(async () => {
      const book = off ? await this.ensure(path) : await this.bookOf(path)
      if (!book || !!book.off === off) return
      if (off) book.off = true; else delete book.off
      await this.write(book)
    })
  }
  /** Every version of every workbook, also those to keep. */
  removeAll(): Promise<void> {
    return this.serial(async () => { await this.discard([...(await this.all()).values()].flatMap((b) => b.versions.map((v): [Book, VersionInfo] => [b, v]))) })
  }
  async usage(): Promise<VersionUsage> {
    await this.chain
    const books = [...(await this.all()).values()].filter((b) => b.versions.length)
    return { workbooks: books.length, versions: books.reduce((n, b) => n + b.versions.length, 0), bytes: books.reduce((n, b) => n + b.versions.reduce((m, v) => m + v.size, 0), 0) }
  }
  limits(): Promise<VersionLimits> { return (this.limitsNow ??= readFile(join(this.dir, 'settings.json'), 'utf8').then((t) => readLimits(JSON.parse(t)), () => readLimits(null)).catch(() => readLimits(null))) }
  setLimits(raw: unknown): Promise<VersionLimits> {
    return this.serial(async () => {
      const limits = readLimits(raw)
      await this.make(this.dir)
      await writeFileAtomic(join(this.dir, 'settings.json'), JSON.stringify(limits), { mode: 0o600 })
      this.limitsNow = Promise.resolve(limits)
      this.problems.clear()
      await this.prune()
      return limits
    })
  }
}

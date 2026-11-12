/**
 * Recovery generations: <id>.json atomically selects <id>.g-<uuid>.xlsx/.journal.
 * Never destroy the previous base/journal until the new manifest is durable.
 * Legacy entries remain readable and migrate by copying before manifest replacement.
 */
import { copyFile, mkdir, open, readdir, readFile, rename, rm, stat } from 'node:fs/promises'
import { readdirSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import { createHash, randomUUID } from 'node:crypto'
import { syncDir, writeAndSync } from '../io/atomicFile'
import { JOURNAL_MAX_BATCH_CHARS } from '../../core/io/journal'

export interface RecoveryInfo {
  id: string
  sessionId: string
  path: string | null
  title: string
  savedAt: number
  size: number
  base?: 'snapshot' | 'file'
  baseHash?: string
  generation?: string
}
type Info = Omit<RecoveryInfo, 'size' | 'base' | 'baseHash' | 'generation'>
export const MAX_RECOVERY_BYTES = 512 * 1024 * 1024
export const STALE_MS = 10 * 60_000
const ID = /^[A-Za-z0-9-]{1,120}$/
const GEN = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/
export const validRecoveryId = (id: unknown): id is string => typeof id === 'string' && ID.test(id)
export type RecoveryBoundary = 'base-written' | 'base-renamed' | 'directory-synced' | 'journal-written' | 'manifest-written' | 'manifest-renamed' | 'manifest-synced' | 'old-generation-removed'
export interface RecoveryHooks { checkpoint?(step: RecoveryBoundary): void | Promise<void> }
function parse(json: string, id: string): RecoveryInfo | null {
  try {
    const v = JSON.parse(json) as Partial<RecoveryInfo>
    if (v.id !== id || typeof v.sessionId !== 'string' || !Number.isFinite(v.savedAt) || typeof v.title !== 'string') return null
    if (v.generation !== undefined && (typeof v.generation !== 'string' || !GEN.test(v.generation))) return null
    if (v.base === 'file' && (typeof v.path !== 'string' || typeof v.baseHash !== 'string' || !/^[0-9a-f]{64}$/.test(v.baseHash))) return null
    return { id, sessionId: v.sessionId, path: typeof v.path === 'string' ? v.path : null, title: v.title.slice(0, 260), savedAt: v.savedAt!, size: typeof v.size === 'number' ? v.size : 0,
      ...(v.generation ? { generation: v.generation } : {}), ...(v.base === 'file' ? { base: 'file', baseHash: v.baseHash } : {}) }
  } catch { return null }
}
export class RecoveryStore {
  private queues = new Map<string, Promise<unknown>>()
  private activeTemps = new Set<string>()
  private closed = new Set<string>()
  private poisoned = new Set<string>()
  constructor(readonly dir: string, private now: () => number = Date.now, private hooks: RecoveryHooks = {}) {}
  private checkpoint(step: RecoveryBoundary): Promise<void> { return Promise.resolve(this.hooks.checkpoint?.(step)) }
  private file(id: string, ext: 'xlsx' | 'json' | 'journal', generation?: string): string {
    if (!validRecoveryId(id) || (generation !== undefined && !GEN.test(generation))) throw new Error('Invalid recovery id')
    return join(this.dir, `${id}${generation && ext !== 'json' ? `.g-${generation}` : ''}.${ext}`)
  }
  private base(info: RecoveryInfo): string { return this.file(info.id, 'xlsx', info.generation) }
  private journal(info: RecoveryInfo): string { return this.file(info.id, 'journal', info.generation) }
  private metadata(id: string): Promise<RecoveryInfo | null> {
    return readFile(this.file(id, 'json'), 'utf8').then(t => parse(t, id)).catch(e => { if (e.code === 'ENOENT') return null; throw e })
  }
  private checkOpen(id: string): void { if (this.closed.has(id)) throw new Error('This recovery entry was closed') }
  private queue<T>(id: string, work: () => Promise<T>): Promise<T> {
    if (!validRecoveryId(id)) return Promise.reject(new Error('Invalid recovery id'))
    const next = (this.queues.get(id) ?? Promise.resolve()).catch(() => {}).then(work)
    this.queues.set(id, next)
    void next.finally(() => { if (this.queues.get(id) === next) this.queues.delete(id) }).catch(() => {})
    return next
  }
  /** Never delete generation files on publication failure: rename may already have landed. */
  private async publish(info: RecoveryInfo): Promise<void> {
    const target = this.file(info.id, 'json'), temp = `${target}.${randomUUID()}.tmp`
    this.activeTemps.add(temp)
    try {
      await writeAndSync(temp, JSON.stringify(info))
      await this.checkpoint('manifest-written')
      this.checkOpen(info.id)
      await rename(temp, target)
      await this.checkpoint('manifest-renamed')
      await syncDir(this.dir)
      await this.checkpoint('manifest-synced')
      this.poisoned.delete(info.id)
    } finally {
      await rm(temp, { force: true }).catch(() => {})
      this.activeTemps.delete(temp)
      if (this.closed.has(info.id)) this.removeFiles(info.id)
    }
  }
  private async collectPrevious(previous: RecoveryInfo | null, current: RecoveryInfo): Promise<void> {
    if (!previous || previous.generation === current.generation) return
    await rm(this.base(previous), { force: true }).catch(() => {})
    await rm(this.journal(previous), { force: true }).catch(() => {})
    await this.checkpoint('old-generation-removed')
  }
  save(info: Omit<RecoveryInfo, 'size'>, bytes: Uint8Array): Promise<RecoveryInfo> {
    return this.saveSnapshot(info, async path => {
      if (!(bytes instanceof Uint8Array) || !bytes.length) throw new Error('Expected workbook bytes')
      if (bytes.length > MAX_RECOVERY_BYTES) throw new Error('Workbook too large for AutoRecover')
      await writeAndSync(path, bytes)
      await this.checkpoint('base-written')
    })
  }
  saveSnapshot(info: Info, write: (path: string) => Promise<void>): Promise<RecoveryInfo> {
    return this.queue(info.id, async () => {
      this.checkOpen(info.id)
      const staging = await this.reserveSnapshot(info.id)
      try { await write(staging); return await this.commitStaged(info, staging) }
      finally { await this.discardSnapshot(staging) }
    })
  }
  async reserveSnapshot(id: string): Promise<string> {
    this.file(id, 'xlsx'); this.checkOpen(id)
    await mkdir(this.dir, { recursive: true })
    this.checkOpen(id)
    const path = join(this.dir, `${id}.snap-${randomUUID()}.tmp`)
    this.activeTemps.add(path)
    return path
  }
  commitSnapshot(info: Info, staging: string): Promise<RecoveryInfo> { return this.queue(info.id, () => this.commitStaged(info, staging)) }
  async discardSnapshot(staging: string): Promise<void> {
    if (!this.isStaging(staging)) return
    await rm(staging, { force: true }).catch(() => {})
    this.activeTemps.delete(staging)
  }
  private isStaging(path: string): boolean { return this.activeTemps.has(path) && /\.snap-[0-9a-f-]{36}\.tmp$/.test(path) }
  private async commitStaged(info: Info, staging: string): Promise<RecoveryInfo> {
    if (this.closed.has(info.id)) { this.removeFiles(info.id); this.checkOpen(info.id) }
    if (!this.isStaging(staging) || !staging.startsWith(join(this.dir, `${info.id}.snap-`))) throw new Error('Unknown snapshot staging file')
    try {
      this.checkOpen(info.id)
      const size = (await stat(staging)).size
      if (!size || size > MAX_RECOVERY_BYTES) throw new Error('Workbook empty or too large for AutoRecover')
      const previous = await this.metadata(info.id)
      const full: RecoveryInfo = { id: info.id, sessionId: info.sessionId, path: info.path, title: String(info.title).slice(0, 260), savedAt: info.savedAt, size, generation: randomUUID() }
      const fh = await open(staging, 'r+')
      try { await fh.sync() } finally { await fh.close() }
      await rename(staging, this.base(full))
      await this.checkpoint('base-renamed')
      await syncDir(this.dir)
      await this.checkpoint('directory-synced')
      await this.publish(full)
      await this.collectPrevious(previous, full)
      return full
    } finally {
      await rm(staging, { force: true }).catch(() => {})
      this.activeTemps.delete(staging)
      if (this.closed.has(info.id)) this.removeFiles(info.id)
    }
  }
  private async migrate(info: RecoveryInfo): Promise<RecoveryInfo> {
    if (info.generation) return info
    const full = { ...info, generation: randomUUID() }
    const copySynced = async (source: string, target: string) => {
      await copyFile(source, target)
      const fh = await open(target, 'r+')
      try { await fh.sync() } finally { await fh.close() }
    }
    if (info.base !== 'file') { await copySynced(this.base(info), this.base(full)); await this.checkpoint('base-written') }
    try { await copySynced(this.journal(info), this.journal(full)) } catch (e) { if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw e }
    await this.checkpoint('journal-written')
    await syncDir(this.dir)
    await this.checkpoint('directory-synced')
    await this.publish(full)
    await this.collectPrevious(info, full)
    return full
  }
  appendJournal(info: Info, text: string, start?: { fileBase: string; expectedHash?: string }): Promise<void> {
    return this.queue(info.id, async () => {
      try {
      this.checkOpen(info.id)
      if (typeof text !== 'string' || text.length > JOURNAL_MAX_BATCH_CHARS) throw new Error(`Invalid journal batch (${typeof text === 'string' ? `${text.length} chars, limit ${JOURNAL_MAX_BATCH_CHARS}` : typeof text})`)
      await mkdir(this.dir, { recursive: true })
      if (start) {
        const hash = createHash('sha256').update(await readFile(start.fileBase)).digest('hex')
        if (start.expectedHash !== undefined && hash !== start.expectedHash) throw new Error('The file changed since it was opened; AutoRecover needs a snapshot')
        const previous = await this.metadata(info.id)
        const full: RecoveryInfo = { ...info, title: String(info.title).slice(0, 260), path: start.fileBase, size: 0, base: 'file', baseHash: hash, generation: randomUUID() }
        await writeAndSync(this.journal(full), text)
        await this.checkpoint('journal-written')
        await syncDir(this.dir)
        await this.checkpoint('directory-synced')
        await this.publish(full)
        await this.collectPrevious(previous, full)
      } else {
        if (this.poisoned.has(info.id)) throw new Error('AutoRecover journal append failed; a snapshot is required')
        const previous = await this.metadata(info.id)
        if (!previous) throw new Error('AutoRecover journal has no base')
        const meta = await this.migrate(previous)
        const path = this.journal(meta), existed = await stat(path).then(() => true, e => { if (e.code === 'ENOENT') return false; throw e })
        const fh = await open(path, 'a')
        try { await fh.appendFile(text, 'utf8'); await fh.sync() }
        finally { await fh.close() }
        if (!existed) await syncDir(this.dir)
      }
      if (this.closed.has(info.id)) this.removeFiles(info.id)
      } catch (error) {
        // This includes close/directory-sync/publication errors, not only appendFile errors.
        // A rejected batch may already be on disk; no caller may continue that generation.
        this.poisoned.add(info.id)
        throw error
      }
    })
  }
  readWithJournal(id: string): Promise<{ info: RecoveryInfo; bytes: Uint8Array; journal: string }> {
    return this.queue(id, async () => {
    const info = await this.metadata(id)
    if (!info) throw new Error('This recovered file is damaged.')
    const bytes = new Uint8Array(await readFile(info.base === 'file' ? info.path! : this.base(info)))
    if (info.base === 'file' && createHash('sha256').update(bytes).digest('hex') !== info.baseHash) throw new Error(`"${info.path}" changed after these unsaved edits were made, so they cannot be replayed onto it.`)
    const journal = await readFile(this.journal(info), 'utf8').catch(e => { if (e.code === 'ENOENT') return ''; throw e })
    return { info, bytes, journal }
    })
  }
  async read(id: string): Promise<{ info: RecoveryInfo; bytes: Uint8Array }> {
    const { info, bytes } = await this.readWithJournal(id)
    return { info, bytes }
  }
  private owned(name: string, id: string): boolean {
    return name === `${id}.json` || name === `${id}.xlsx` || name === `${id}.journal` || name.startsWith(`${id}.g-`) || name.startsWith(`${id}.snap-`) || name.startsWith(`${id}.json.`)
  }
  private removeFiles(id: string): void {
    this.file(id, 'json')
    try {
      rmSync(this.file(id, 'json'), { force: true })
      for (const name of readdirSync(this.dir)) if (this.owned(name, id)) rmSync(join(this.dir, name), { force: true })
    } catch { /* best effort on close; in-flight writers check closed again */ }
    for (const path of this.activeTemps) if (path.startsWith(join(this.dir, `${id}.snap-`))) this.activeTemps.delete(path)
  }
  close(id: string): void { this.closed.add(id); this.removeFiles(id) }
  removeSync(id: string): void { this.close(id) }
  remove(id: string): Promise<void> {
    return this.queue(id, async () => {
      await rm(this.file(id, 'json'), { force: true })
      for (const name of await readdir(this.dir).catch(() => [] as string[])) if (this.owned(name, id)) await rm(join(this.dir, name), { force: true })
      for (const path of this.activeTemps) if (path.startsWith(join(this.dir, `${id}.snap-`))) this.activeTemps.delete(path)
      this.poisoned.delete(id)
      await syncDir(this.dir)
    })
  }
  async drain(): Promise<void> { while (this.queues.size) await Promise.allSettled([...this.queues.values()]) }
  get busy(): boolean { return this.queues.size > 0 }
  async list(): Promise<RecoveryInfo[]> {
    let names: string[]
    try { names = await readdir(this.dir) } catch { return [] }
    const out: RecoveryInfo[] = [], live = new Set<string>()
    const stale = async (name: string) => !this.activeTemps.has(join(this.dir, name)) && this.now() - (await stat(join(this.dir, name))).mtimeMs > STALE_MS
    for (const name of names) {
      const match = /^(.+)\.json$/.exec(name)
      if (!match || !validRecoveryId(match[1])) continue
      const id = match[1]
      if (this.queues.has(id)) await this.queues.get(id)!.catch(() => {})
      try {
        const info = await this.metadata(id)
        if (!info) continue
        live.add(this.base(info)); live.add(this.journal(info))
        const size = (await stat(info.base === 'file' ? this.journal(info) : this.base(info))).size
        if (size > 0) out.push({ ...info, size })
      } catch { /* incomplete or unavailable entry */ }
    }
    for (const name of names) {
      const gen = /^(.+)\.g-[0-9a-f-]{36}\.(xlsx|journal)$/.exec(name)
      const legacy = /^(.+)\.(xlsx|journal)$/.exec(name)
      const id = gen?.[1] ?? legacy?.[1]
      if (!name.endsWith('.tmp') && (!id || !validRecoveryId(id) || live.has(join(this.dir, name)) || this.queues.has(id))) continue
      try { if (await stale(name)) await rm(join(this.dir, name), { force: true }) } catch { /* best effort GC */ }
    }
    return out.sort((a, b) => b.savedAt - a.savedAt)
  }
}

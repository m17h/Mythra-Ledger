/**
 * AutoRecover store (main process, plain Node; no Electron import so it is unit-testable).
 *
 * Each open, dirty workbook has one entry in `<userData>/AutoRecover`:
 *   <id>.xlsx  the recovery copy (never the user's real file)
 *   <id>.json  metadata, written last: an entry without metadata is incomplete and ignored
 * Entries are removed when the workbook is saved cleanly or its window closes normally, so anything
 * still present at the next launch was left behind by a crash or a forced quit.
 */
import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { rmSync } from 'node:fs'
import { join } from 'node:path'
import { randomUUID } from 'node:crypto'

export interface RecoveryInfo {
  id: string
  /** App launch that wrote the entry. */
  sessionId: string
  /** The workbook's real location when it had one (only ever used as a Save As suggestion). */
  path: string | null
  title: string
  /** ms since epoch of the last recovery save. */
  savedAt: number
  size: number
}

export const MAX_RECOVERY_BYTES = 512 * 1024 * 1024
/** Leftover temp files / half-written copies older than this belong to no live write. */
export const STALE_MS = 10 * 60_000
const ID = /^[A-Za-z0-9-]{1,120}$/

export function validRecoveryId(id: unknown): id is string {
  return typeof id === 'string' && ID.test(id)
}

function parse(json: string, id: string): RecoveryInfo | null {
  try {
    const v = JSON.parse(json) as Partial<RecoveryInfo>
    if (v.id !== id || typeof v.sessionId !== 'string' || typeof v.savedAt !== 'number' || typeof v.title !== 'string') return null
    return { id, sessionId: v.sessionId, path: typeof v.path === 'string' ? v.path : null, title: v.title.slice(0, 260), savedAt: v.savedAt, size: typeof v.size === 'number' ? v.size : 0 }
  } catch {
    return null
  }
}

export class RecoveryStore {
  private queues = new Map<string, Promise<unknown>>()
  /** Temp files being written right now (never cleaned by list()). */
  private activeTemps = new Set<string>()
  /** Entries whose window closed for good: no save may (re)create them. */
  private closed = new Set<string>()
  constructor(readonly dir: string, private now: () => number = Date.now) {}

  private file(id: string, ext: 'xlsx' | 'json'): string {
    if (!validRecoveryId(id)) throw new Error('Invalid recovery id')
    return join(this.dir, `${id}.${ext}`)
  }

  /** Serialise work per entry so a slow save can never land after a later clear. */
  private queue<T>(id: string, work: () => Promise<T>): Promise<T> {
    const prev = this.queues.get(id) ?? Promise.resolve()
    const next = prev.catch(() => {}).then(work)
    this.queues.set(id, next)
    void next.finally(() => { if (this.queues.get(id) === next) this.queues.delete(id) }).catch(() => {})
    return next
  }

  private async atomic(path: string, data: Uint8Array | string): Promise<void> {
    const temp = `${path}.${randomUUID()}.tmp`
    this.activeTemps.add(temp)
    try {
      await writeFile(temp, data)
      await rename(temp, path)
    } finally {
      await rm(temp, { force: true }).catch(() => {})
      this.activeTemps.delete(temp)
    }
  }

  save(info: Omit<RecoveryInfo, 'size'>, bytes: Uint8Array): Promise<RecoveryInfo> {
    return this.queue(info.id, async () => {
      if (this.closed.has(info.id)) throw new Error('This recovery entry was closed')
      if (!(bytes instanceof Uint8Array) || !bytes.length) throw new Error('Expected workbook bytes')
      if (bytes.length > MAX_RECOVERY_BYTES) throw new Error('Workbook too large for AutoRecover')
      await mkdir(this.dir, { recursive: true })
      const full: RecoveryInfo = { ...info, title: String(info.title).slice(0, 260), size: bytes.length }
      await this.atomic(this.file(info.id, 'xlsx'), bytes)
      if (this.closed.has(info.id)) { this.removeFiles(info.id); throw new Error('This recovery entry was closed') }
      await this.atomic(this.file(info.id, 'json'), JSON.stringify(full))
      // Closed while writing (window closed normally): don't leave a "recoverable" copy behind.
      if (this.closed.has(info.id)) { this.removeFiles(info.id); throw new Error('This recovery entry was closed') }
      return full
    })
  }

  private removeFiles(id: string): void {
    try { rmSync(this.file(id, 'json'), { force: true }); rmSync(this.file(id, 'xlsx'), { force: true }) } catch { /* best effort */ }
  }

  /**
   * The entry's window closed normally: delete it now (synchronously, in case the app exits next),
   * refuse any later save, and make an in-flight save delete what it wrote. Await `drain()` before
   * exiting to let such a save finish its cleanup.
   */
  close(id: string): void {
    this.closed.add(id)
    this.removeFiles(id)
  }

  /** Resolves when every queued save/remove has finished. */
  async drain(): Promise<void> {
    while (this.queues.size) await Promise.allSettled([...this.queues.values()])
  }

  get busy(): boolean { return this.queues.size > 0 }

  remove(id: string): Promise<void> {
    return this.queue(id, async () => {
      // Metadata first: a half-removed entry is then invisible rather than "recoverable" but empty.
      await rm(this.file(id, 'json'), { force: true })
      await rm(this.file(id, 'xlsx'), { force: true })
    })
  }

  /** @deprecated use close(); kept for callers that only need the synchronous delete. */
  removeSync(id: string): void { this.close(id) }

  async read(id: string): Promise<{ info: RecoveryInfo; bytes: Uint8Array }> {
    const info = parse(await readFile(this.file(id, 'json'), 'utf8'), id)
    if (!info) throw new Error('This recovered file is damaged.')
    return { info, bytes: new Uint8Array(await readFile(this.file(id, 'xlsx'))) }
  }

  /** Complete entries, newest first. Leftover temp files and orphaned copies are cleaned up. */
  async list(): Promise<RecoveryInfo[]> {
    let names: string[]
    try { names = await readdir(this.dir) } catch { return [] }
    const out: RecoveryInfo[] = []
    const ids = new Set<string>()
    // Only leftovers nobody is writing: not one of our in-flight temps, and old enough that no other
    // writer (another window's save, another app instance) can still be using it.
    const stale = async (name: string) => {
      const path = join(this.dir, name)
      if (this.activeTemps.has(path)) return false
      try { return this.now() - (await stat(path)).mtimeMs > STALE_MS } catch { return false }
    }
    for (const name of names) {
      if (name.endsWith('.tmp')) { if (await stale(name)) await rm(join(this.dir, name), { force: true }).catch(() => {}); continue }
      const m = /^(.+)\.json$/.exec(name)
      if (!m || !validRecoveryId(m[1])) continue
      ids.add(m[1])
      if (this.queues.has(m[1])) await this.queues.get(m[1])!.catch(() => {})
      try {
        const info = parse(await readFile(join(this.dir, name), 'utf8'), m[1])
        const size = (await stat(this.file(m[1], 'xlsx'))).size
        if (info && size > 0) out.push({ ...info, size })
      } catch { /* incomplete entry */ }
    }
    for (const name of names) {
      const m = /^(.+)\.xlsx$/.exec(name)
      if (m && validRecoveryId(m[1]) && !ids.has(m[1]) && !this.queues.has(m[1]) && await stale(name)) await rm(join(this.dir, name), { force: true }).catch(() => {})
    }
    return out.sort((a, b) => b.savedAt - a.savedAt)
  }
}

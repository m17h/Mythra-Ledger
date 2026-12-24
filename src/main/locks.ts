/**
 * Passwords of the encrypted workbooks that are open, in this process's memory only. The renderer
 * holds just the id of a "lock"; every request that writes a document names it. A window whose
 * document is locked cannot write without naming one, so a forgotten argument fails instead of
 * putting the contents on disk in the clear.
 */
import { randomUUID } from 'node:crypto'
import { MAX_PASSWORD } from '../core/crypto/passwords'
import { newJournalKey, type JournalKey } from './crypto/journal'

interface Lock { password: string; journal?: Promise<JournalKey> }
interface WindowLocks { current: string | null; locks: Map<string, Lock> }

export class DocumentLocks {
  private windows = new Map<number, WindowLocks>()
  private of(windowId: number): WindowLocks {
    let w = this.windows.get(windowId)
    if (!w) this.windows.set(windowId, (w = { current: null, locks: new Map() }))
    return w
  }
  create(windowId: number, password: unknown): string {
    if (typeof password !== 'string' || !password || password.length > MAX_PASSWORD) throw new Error(`Type a password of 1 to ${MAX_PASSWORD} characters.`)
    const w = this.of(windowId)
    if (w.locks.size >= 64) throw new Error('Too many encrypted workbooks were opened in this window.')
    const id = randomUUID()
    w.locks.set(id, { password })
    return id
  }
  /** The document now shown in the window has this lock (null: it is not encrypted). */
  setCurrent(windowId: number, id: unknown): void {
    const w = this.of(windowId)
    // An unknown id keeps the window locked: nothing can be written until it names a real one.
    w.current = typeof id === 'string' ? id : null
  }
  isLocked(windowId: number): boolean { return !!this.windows.get(windowId)?.current }
  release(windowId: number, id: unknown): void {
    const w = this.windows.get(windowId)
    if (w && typeof id === 'string' && id !== w.current) w.locks.delete(id)
  }
  /** The window closed or its page was reloaded. */
  forget(windowId: number): void { this.windows.delete(windowId) }

  private lock(windowId: number, id: unknown): Lock | undefined {
    const w = this.windows.get(windowId)
    if (id === undefined || id === null) {
      if (w?.current) throw new Error('This workbook is encrypted, but the request to write it did not say so. Nothing was written.')
      return undefined
    }
    const lock = typeof id === 'string' ? w?.locks.get(id) : undefined
    if (!lock) throw new Error('The password of this workbook is no longer known. Set it again with File > Info > Encrypt with Password, then save.')
    return lock
  }
  /** The password a document must be written with; undefined for one that is not encrypted. */
  password(windowId: number, id: unknown): string | undefined { return this.lock(windowId, id)?.password }
  journalKey(windowId: number, id: unknown): Promise<JournalKey> | undefined {
    const lock = this.lock(windowId, id)
    return lock && (lock.journal ??= newJournalKey(lock.password))
  }
}
export const documentLocks = new DocumentLocks()

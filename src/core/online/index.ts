/**
 * Answers of the web to WEBSERVICE and IMAGE. The functions only look here: what is not known yet
 * makes the cell wait (#BUSY!) and is asked for. Whoever listens (renderer/src/data/online.ts)
 * decides whether the document may read the address, fetches it, and gives the answer back
 * (commands/online.ts); the cells that asked are calculated again. Without a listener nothing is
 * read, and cells keep the values they were opened with. Not part of the undo history: like Excel's
 * results, an answer belongs to the formula that asked.
 */
import type { ErrorCode } from '../model/types'

/** `text <address>` for WEBSERVICE, `image <address>` for IMAGE. */
export type OnlineKey = string
export const onlineKey = (kind: 'text' | 'image', url: string): OnlineKey => `${kind} ${url}`
export function readKey(key: OnlineKey): { kind: 'text' | 'image'; url: string } {
  const at = key.indexOf(' ')
  return { kind: key.slice(0, at) as 'text' | 'image', url: key.slice(at + 1) }
}

export type OnlineAnswer =
  | { text: string }
  /** A data URL. */
  | { image: string }
  | { error: ErrorCode }
  /** The user has not allowed this document to read the address. */
  | { blocked: true }

export class Online {
  readonly answers = new Map<OnlineKey, OnlineAnswer>()
  /** Pictures in cells, by address: data URLs. */
  readonly pictures = new Map<string, string>()
  private listener: ((keys: OnlineKey[]) => void) | null = null
  private waiting = new Set<OnlineKey>()
  private told = false

  /** Somebody answers. */
  get heard(): boolean { return this.listener !== null }

  /** A cell needs these answers. The listener hears of them once this thread is done calculating. */
  want(keys: Iterable<OnlineKey>): void {
    for (const k of keys) this.waiting.add(k)
    this.tell()
  }

  /** One listener: the window of this document, or the thread that passes on to it. */
  listen(cb: ((keys: OnlineKey[]) => void) | null): void {
    this.listener = cb
    this.tell()
  }

  private tell(): void {
    if (this.told || !this.listener || !this.waiting.size) return
    this.told = true
    queueMicrotask(() => {
      this.told = false
      if (!this.listener || !this.waiting.size) return
      const keys = [...this.waiting]
      this.waiting.clear()
      this.listener(keys)
    })
  }
}

/** Longest address Excel takes, and longest text a cell holds. */
export const MAX_URL = 2048
export const MAX_ANSWER = 32767

/** The address as it is asked for, or null when it is none these functions read. */
export function webAddress(text: string): URL | null {
  if (!text || text.length > MAX_URL) return null
  try {
    const u = new URL(text)
    return (u.protocol === 'https:' || u.protocol === 'http:') && !u.username && !u.password ? u : null
  } catch { return null }
}

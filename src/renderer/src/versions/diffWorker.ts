/// <reference lib="webworker" />
/** Web Worker: what differs between two stored versions, off the window's thread. */
import { compareBooks, type BookDiff } from '@core/versions'
import { readBook } from '../host/versionOps'

const scope = self as unknown as DedicatedWorkerGlobalScope
export interface DiffRequest { older: Uint8Array; newer: Uint8Array; limit: number }
export type DiffReply = { done: BookDiff } | { error: string }
scope.onmessage = (e: MessageEvent<DiffRequest>) => {
  const { older, newer, limit } = e.data ?? {}
  if (!(older instanceof Uint8Array) || !(newer instanceof Uint8Array)) return
  void Promise.all([readBook(older), readBook(newer)]).then(([a, b]) => compareBooks(a, b, limit)).then(
    (done) => scope.postMessage({ done } satisfies DiffReply),
    (error) => scope.postMessage({ error: error instanceof Error ? error.message : String(error) } satisfies DiffReply)
  )
}

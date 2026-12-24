/// <reference lib="webworker" />
/** Web Worker: turns a workbook of another format into an .xlsx package, off the window's thread. */
import { convertForeign, type Converted } from '@core/io/foreign'

const scope = self as unknown as DedicatedWorkerGlobalScope
export type ForeignReply = { done: Converted | undefined } | { error: string }
scope.onmessage = (e: MessageEvent<Uint8Array>) => {
  if (!(e.data instanceof Uint8Array)) return
  void convertForeign(e.data).then(
    (done) => scope.postMessage({ done } satisfies ForeignReply, done ? [done.bytes.buffer as ArrayBuffer] : []),
    (error) => scope.postMessage({ error: error instanceof Error ? error.message : String(error) } satisfies ForeignReply)
  )
}

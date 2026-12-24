/// <reference lib="webworker" />
/** Web Worker: calculates queries off the window's thread. Stopping it is how a query is cancelled. */
import { serveQueries, type ToServer } from './queryServe'

const scope = self as unknown as DedicatedWorkerGlobalScope
const serve = serveQueries((m) => scope.postMessage(m))
scope.onmessage = (e: MessageEvent<ToServer>) => serve(e.data)

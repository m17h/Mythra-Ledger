/**
 * Other windows on the document (View > New Window). The document has one owner; every other window
 * runs a DocClient with a replica, as with the DocumentHost, over a MessagePort to a HostCore of its
 * own that works on the owner's Workbook: in the owner's page, or in its worker when it has one.
 */
import { createWorkerRpc, serveWorkerRpc } from '../workers/rpc'
import type { Transport } from './client'
import type { HostOutput, HostResult } from './hostCore'
import { isHostPush, type HostPush, type HostReply, type HostRequest } from './protocol'

interface ViewCore { handle(req: HostRequest): HostResult | Promise<HostResult>; detach(): void }

/** Serve one window. Ports between processes carry copies: nothing is transferred. */
export function serveView(port: MessagePort, make: (out: HostOutput) => ViewCore): () => void {
  let open = true
  const core = make({ post: (message) => {
    if (!open) return
    // One window that cannot be told must not stop the document or the other windows.
    try { port.postMessage(message) } catch (e) { console.error('Could not update another window of this workbook:', e) }
  } })
  const stop = serveWorkerRpc<HostRequest, HostReply>({
    postMessage: (m) => port.postMessage(m), addEventListener: (t, l) => port.addEventListener(t, l), removeEventListener: (t, l) => port.removeEventListener(t, l)
  }, (req) => core.handle(req))
  port.start()
  return () => { if (!open) return; open = false; stop(); core.detach(); port.close() }
}

/** The other end. Requests wait until the port is there. */
export function portTransport(arrives: Promise<MessagePort>): Transport {
  const push: ((p: HostPush) => void)[] = [], fatal: ((reason: string) => void)[] = []
  const rpc = arrives.then((port) => {
    port.addEventListener('message', (e: MessageEvent) => { if (isHostPush(e.data)) for (const fn of push) fn(e.data) })
    port.addEventListener('close', () => { for (const fn of fatal) fn('The first window of this workbook was closed') })
    const r = createWorkerRpc<HostRequest, HostReply>({
      postMessage: (m: unknown) => port.postMessage(m), terminate: () => port.close(),
      addEventListener: (t: string, l: EventListener) => { if (t === 'message') port.addEventListener(t, l) },
      removeEventListener: (t: string, l: EventListener) => port.removeEventListener(t, l)
    } as unknown as Worker, 10 * 60_000)
    port.start()
    return r
  })
  return { request: (v) => rpc.then((r) => r.request(v)), onPush: (fn) => push.push(fn), onFatal: (fn) => { fatal.push(fn) }, dispose: () => { void rpc.then((r) => r.dispose()) } }
}

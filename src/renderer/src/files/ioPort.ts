/**
 * Direct MessagePort to the io-host (brokered by main). Save requests (encoded block buffers) go
 * over it straight to the io-host: main's JavaScript never receives or copies them.
 * Main still approves each destination (one-time token) and the io-host validates every message.
 */
import type { HostSaveRequestData } from '@core/io/save/prepare'

type Reply =
  | { type: 'saved'; id: number; path: string; result: { bytes: number; ms: number; blocks: number; reusedBlocks: number } }
  | { type: 'failed'; id: number; code: 'missing' | 'failed' | 'denied'; message: string }

let port: MessagePort | null = null
let waiting: ((p: MessagePort | null) => void)[] = []
let nextId = 1
const pending = new Map<number, { resolve: (r: Reply) => void; reject: (e: Error) => void; ackTimer?: ReturnType<typeof setTimeout> }>()

export class PortGoneError extends Error { constructor() { super('The background saver restarted') } }

function dropPort(): void {
  port?.close()
  port = null
  for (const [id, p] of pending) { pending.delete(id); p.reject(new PortGoneError()) }
}

const exitListeners = new Set<() => void>()
/** The io-host went away (its port, wherever it was handed, is dead). */
export function onIoHostExit(fn: () => void): () => void { exitListeners.add(fn); return () => exitListeners.delete(fn) }

let listening = false
function listen(): void {
  if (listening || typeof window === 'undefined') return
  listening = true
  window.addEventListener('message', (e: MessageEvent) => {
    // Only our own preload posts these (same window).
    if (e.source !== window || !e.data || typeof e.data !== 'object') return
    if ((e.data as { cellarIoHostExit?: boolean }).cellarIoHostExit) { dropPort(); for (const fn of exitListeners) fn(); return }
    if (!(e.data as { cellarIoPort?: boolean }).cellarIoPort || !e.ports[0]) return
    dropPort()
    port = e.ports[0]
    port.onmessage = (m: MessageEvent<Reply>) => {
      const r = m.data as Reply | { type: 'ack'; id: number }
      const p = r && pending.get(r.id)
      if (!p) return
      clearTimeout(p.ackTimer)
      if (r.type === 'ack') return
      pending.delete(r.id)
      p.resolve(r)
    }
    port.start()
    for (const w of waiting.splice(0)) w(port)
  })
}

/** The direct port, requesting one from main if needed (null when unavailable). */
export async function getIoPort(request: () => Promise<boolean>): Promise<MessagePort | null> {
  listen()
  if (port) return port
  const got = new Promise<MessagePort | null>(resolve => {
    waiting.push(resolve)
    setTimeout(() => { waiting = waiting.filter(w => w !== resolve); resolve(null) }, 3000)
  })
  if (!await request().catch(() => false)) return null
  return got
}

/**
 * Send a save over the port. Electron's cross-process MessagePorts carry only ports in the transfer
 * list, so the buffers are serialised once here and delivered straight to the io-host (main's
 * JavaScript never sees them).
 */
export function saveOverPort(p: MessagePort, token: string, request: HostSaveRequestData): Promise<Reply> {
  const id = nextId++
  return new Promise((resolve, reject) => {
    // No receipt within 5 s: the message was lost (port broken) — callers fall back to IPC.
    const ackTimer = setTimeout(() => { if (pending.delete(id)) { dropPort(); reject(new PortGoneError()) } }, 5000)
    pending.set(id, { resolve, reject, ackTimer })
    try { p.postMessage({ type: 'save', id, token, request }) } catch (e) { clearTimeout(ackTimer); pending.delete(id); reject(e as Error) }
  })
}

/**
 * Hand the port to another owner (the DocumentHost worker, which sends saves without the block
 * buffers ever touching this thread). This module forgets it; the next getIoPort asks main again.
 * Tokens still come from main (approveHostSave) through the UI, and the io-host validates as before.
 */
export async function detachIoPort(request: () => Promise<boolean>): Promise<MessagePort | null> {
  const p = await getIoPort(request)
  if (!p) return null
  if (port === p) {
    p.onmessage = null
    port = null
  }
  return p
}

/** Tests only. */
export function resetIoPortForTest(): void { dropPort(); waiting = []; listening = false }

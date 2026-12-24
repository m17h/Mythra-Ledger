/**
 * io-host: Electron utilityProcess entry (built to out/main/ioHost.js). Receives validated,
 * path-approved save requests from main, writes the workbook in the background and keeps the
 * per-block caches between saves. Never chooses a destination itself.
 */
import { isAbsolute, join } from 'node:path'
import { HostState, runHostSave } from './hostCore'
import { XmlPool } from './xmlPool'
import { PortSessions } from './portSessions'
import { MissingBlocksError } from '../../../core/io/save/assemble'
import type { HostToMain, MainToHost } from './protocol'

// Block XML renders on a worker_threads pool (out/main/ioXmlWorker.js, next to this file).
const pool = new XmlPool(join(import.meta.dirname, 'ioXmlWorker.js'))
const state = new HostState(pool.render, () => pool.diagnostics)
interface RendererPort { on(e: 'message', cb: (m: { data: unknown }) => void): void; on(e: 'close', cb: () => void): void; postMessage(m: unknown): void; start(): void }
const port = (process as unknown as { parentPort: { on(e: 'message', cb: (m: { data: unknown; ports?: RendererPort[] }) => void): void; postMessage(m: HostToMain): void } }).parentPort
let queue: Promise<void> = Promise.resolve()
/** One write at a time (IPC and direct-port saves alike): saves of the same file land in order. */
const serial = <T>(work: () => Promise<T>): Promise<T> => { const next = queue.then(work); queue = next.then(() => {}, () => {}); return next }
const sessions = new PortSessions(state, m => port.postMessage({ type: 'portSave', ...m }))

port.on('message', ({ data, ports }) => {
  const msg = data as MainToHost
  if (!msg || typeof msg !== 'object') return
  if (msg.type === 'drop' && typeof msg.docId === 'string') { state.cache.drop(msg.docId); state.zipCache.dropPrefix(msg.docId + ':'); return }
  if (msg.type === 'approve') { sessions.approve(msg.token, msg.path, msg.windowId, msg.encrypt); return }
  if (msg.type === 'port' && Number.isInteger(msg.windowId) && ports?.[0]) {
    // A renderer's direct channel: encoded blocks arrive here without passing through main.
    const rp = ports[0], windowId = msg.windowId
    rp.on('message', ({ data: m }) => {
      // Receipt first, so the renderer can tell a lost message from a long save.
      const mid = (m as { id?: unknown })?.id
      if (typeof mid === 'number') rp.postMessage({ type: 'ack', id: mid })
      if (process.env.CELLAR_IO_TRACE) console.error('[io-host] port message', typeof m, (m as { type?: string })?.type); void serial(() => sessions.handle(windowId, m)).then(reply => { if (process.env.CELLAR_IO_TRACE) console.error('[io-host] reply', JSON.stringify(reply)?.slice(0, 300)); if (reply) rp.postMessage(reply) }, e => console.error('[io-host] port save crashed', e)) })
    rp.start()
    return
  }
  if (msg.type !== 'save' || typeof msg.id !== 'number') return
  void serial(async () => {
    try {
      if (typeof msg.request?.path !== 'string' || !isAbsolute(msg.request.path)) throw new Error('Unapproved save path')
      const result = await runHostSave(msg.request, state)
      port.postMessage({ type: 'saved', id: msg.id, result })
    } catch (error) {
      port.postMessage({ type: 'failed', id: msg.id, message: error instanceof Error ? error.message : String(error), missing: error instanceof MissingBlocksError ? error.keys : undefined })
    }
  })
})
port.postMessage({ type: 'ready' })

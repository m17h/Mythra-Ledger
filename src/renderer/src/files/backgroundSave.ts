/**
 * Background save (renderer side). Ctrl+S takes a snapshot synchronously and returns to the event
 * loop; dirty blocks are encoded in small slices, the package skeleton is built, and the io-host
 * utility process writes the file. Unchanged blocks are sent as references to the host's cache.
 *
 * Recovery: if the host lost its cache (restart) or crashed, the save is retried once with every
 * block; if that fails too the caller falls back to the in-renderer exporter + native zip in main.
 */
import type { Workbook } from '@core/model/workbook'
import { SaveMirror } from '@core/io/save/mirror'
import { beginHostSave, type HostSaveRequestData } from '@core/io/save/prepare'
import { getIoPort, PortGoneError, saveOverPort } from './ioPort'
import { hostFor, isStaleReplica } from '../host/current'
import type { DocClient } from '../host/client'
import { saveViaHostPort } from '../host/ioRoute'
import { lockArg } from './lock'
import { workbookFormat } from '../../../shared/fileTypes'

export interface HostBridge {
  saveHost(request: unknown, path?: string, lock?: string): Promise<{ path: string | null; result?: { bytes: number; ms: number; blocks: number; reusedBlocks: number }; error?: { code: 'crashed' | 'missing' | 'failed'; message: string } } | null>
  dropSaveCache?(docId: string): Promise<void>
  /** Direct io-host port (preferred): main brokers it and approves each destination. */
  ioPort?(): Promise<boolean>
  approveHostSave?(path?: string, lock?: string): Promise<{ token: string; path: string } | null>
}

type SaveReply = Awaited<ReturnType<HostBridge['saveHost']>>

/** Over the direct port when available (blocks transferred, not copied through main), else IPC. */
async function send(bridge: HostBridge, request: HostSaveRequestData, path: string, lock: [] | [string]): Promise<SaveReply> {
  performance.mark('cellar-save-request')
  const port = bridge.ioPort && bridge.approveHostSave ? await getIoPort(() => bridge.ioPort!()) : null
  if (!port) return bridge.saveHost(request, path, ...lock)
  performance.mark('cellar-save-port')
  const approval = await bridge.approveHostSave!(path, ...lock)
  performance.mark('cellar-save-approved')
  if (!approval) return null
  try {
    const r = await saveOverPort(port, approval.token, request)
    if (r.type === 'saved') return { path: r.path, result: r.result }
    return { path: null, error: { code: r.code === 'missing' ? 'missing' : 'failed', message: r.message } }
  } catch (e) {
    if (e instanceof PortGoneError) return { path: null, error: { code: 'crashed', message: e.message } }
    throw e
  }
}

const mirrors = new WeakMap<Workbook, SaveMirror>()
export function mirrorFor(wb: Workbook): SaveMirror {
  let m = mirrors.get(wb)
  if (!m) mirrors.set(wb, (m = new SaveMirror(wb)))
  return m
}
/** The workbook is no longer open: stop tracking it and let the host drop its cached blocks. */
export function releaseMirror(wb: Workbook, bridge?: HostBridge): void {
  const m = mirrors.get(wb)
  if (!m) return
  mirrors.delete(wb)
  m.dispose()
  void bridge?.dropSaveCache?.(m.docId).catch(() => {})
}

export type BackgroundSaveOutcome =
  | { kind: 'saved'; path: string; token: object; stats?: { bytes: number; ms: number; blocks: number; reusedBlocks: number } }
  | { kind: 'cancelled' }
  | { kind: 'fallback'; reason: string }

const locks = new WeakMap<Workbook, Promise<unknown>>()
/** Snapshots of one workbook's mirror never overlap (user saves and AutoRecover share it). */
export function withSaveLock<T>(wb: Workbook, work: () => Promise<T>): Promise<T> {
  const next = (locks.get(wb) ?? Promise.resolve()).catch(() => {}).then(work)
  locks.set(wb, next)
  return next
}

/** Save `wb` to `path` (already chosen; main re-validates it) through the io-host. */
export function backgroundSave(wb: Workbook, path: string, bridge: HostBridge): Promise<BackgroundSaveOutcome> {
  return withSaveLock(wb, () => saveUnlocked(wb, path, bridge))
}

async function saveUnlocked(wb: Workbook, path: string, bridge: HostBridge): Promise<BackgroundSaveOutcome> {
  // A replica of a replaced document: nothing to save (never the partial replica, never the
  // replacement document).
  if (isStaleReplica(wb)) return { kind: 'cancelled' }
  const docHost = hostFor(wb), lock = lockArg(wb)
  if (docHost) return saveFromDocHost(docHost, path, bridge, docHost.epoch, lock)
  let reason = 'unknown'
  for (let attempt = 0; attempt < 2; attempt++) {
    const mirror = mirrorFor(wb)
    const job = beginHostSave(wb, mirror, { format: workbookFormat(path) })
    performance.mark('cellar-save-snapshot')
    let res: SaveReply
    try {
      res = await send(bridge, await job.request(), path, lock)
    } catch (error) {
      job.abandon()
      throw error
    }
    if (!res) { job.abandon(); return { kind: 'cancelled' } }
    if (res.path) { job.commit(); return { kind: 'saved', path: res.path, token: job.token, stats: res.result } }
    job.abandon()
    if (res.error?.code === 'failed') throw new Error(res.error.message)
    // Host restarted or evicted our blocks: send everything once more.
    reason = res.error?.message ?? 'io-host unavailable'
    mirror.invalidate()
  }
  return { kind: 'fallback', reason }
}

/**
 * DocumentHost (experimental): the snapshot is taken in the document worker (its own SaveMirror);
 * the encoded request is forwarded to the io-host unchanged.
 */
async function saveFromDocHost(host: DocClient, path: string, bridge: HostBridge, epoch: number, lock: [] | [string]): Promise<BackgroundSaveOutcome> {
  // Preferred: the worker posts the request over its io-host port (token from main via this thread).
  if (bridge.ioPort && bridge.approveHostSave) {
    const r = await saveViaHostPort(host, bridge, () => bridge.approveHostSave!(path, ...lock), { epoch, format: workbookFormat(path) })
    if (r.kind === 'stale') return { kind: 'cancelled' }
    // Diagnostics (bench/dochost): which route the last save took.
    ;(globalThis as { __cellarLastSaveRoute?: string }).__cellarLastSaveRoute = r.kind === 'saved' ? 'worker-port' : r.kind
    if (r.kind === 'saved') return { kind: 'saved', path: r.path, token: r.token, stats: r.stats }
    if (r.kind === 'cancelled') return { kind: 'cancelled' }
  }
  let reason = 'unknown'
  for (let attempt = 0; attempt < 2; attempt++) {
    if (host.epoch !== epoch) return { kind: 'cancelled' }
    let snap: Awaited<ReturnType<DocClient['saveSnapshot']>>
    try {
      snap = await host.saveSnapshot({ epoch, format: workbookFormat(path) })
    } catch (error) {
      if (host.epoch !== epoch) return { kind: 'cancelled' } // replaced while we asked
      throw error
    }
    performance.mark('cellar-save-snapshot')
    let res: SaveReply
    try {
      res = await send(bridge, snap.request as HostSaveRequestData, path, lock)
    } catch (error) {
      await host.saveDone(snap.jobId, false, { epoch: snap.epoch }).catch(() => {})
      throw error
    }
    if (!res) { await host.saveDone(snap.jobId, false, { epoch: snap.epoch }); return { kind: 'cancelled' } }
    if (res.path) { await host.saveDone(snap.jobId, true, { epoch: snap.epoch }); return { kind: 'saved', path: res.path, token: snap.token, stats: res.result } }
    const missing = res.error?.code !== 'failed'
    await host.saveDone(snap.jobId, false, { epoch: snap.epoch, invalidate: missing })
    if (!missing) throw new Error(res.error?.message ?? 'Save failed')
    reason = res.error?.message ?? 'io-host unavailable'
  }
  return { kind: 'fallback', reason }
}

/**
 * Saves from the DocumentHost straight to the io-host: the UI hands the io-host MessagePort to the
 * worker once, and for each save asks main for a window-bound, expiring destination token, which
 * it passes to the worker. The worker never chooses paths; the io-host validates every message as
 * before. Block buffers (tens of MB for a big snapshot) never visit the UI thread.
 */
import { detachIoPort, onIoHostExit } from '../files/ioPort'
import type { DocClient } from './client'

export interface PortBridge {
  ioPort?(): Promise<boolean>
}

let attachedTo: DocClient | null = null
let attaching: Promise<boolean> | null = null
let unsubscribe: (() => void) | null = null

/** Make sure the host holds a live io-host port (false: unavailable — use the IPC path). */
export function ensureHostIoPort(host: DocClient, bridge: PortBridge): Promise<boolean> {
  if (!bridge.ioPort || host.fullMirror) return Promise.resolve(false)
  if (attachedTo === host) return Promise.resolve(true)
  attaching ??= (async () => {
    try {
      const port = await detachIoPort(() => bridge.ioPort!())
      if (!port) return false
      const ok = await host.attachIoPort(port)
      if (ok) {
        attachedTo = host
        unsubscribe ??= onIoHostExit(() => portLost())
      }
      return ok
    } finally {
      attaching = null
    }
  })()
  return attaching
}

/** The io-host restarted or the worker's port broke: the next save attaches a fresh one. */
export function portLost(): void {
  const host = attachedTo
  attachedTo = null
  void host?.attachIoPort(null).catch(() => {})
}

export type PortSaveOutcome =
  | { kind: 'saved'; path: string; token: object; stats: { bytes: number; ms: number; blocks: number; reusedBlocks: number }; destToken: string; journalGen: number }
  | { kind: 'cancelled' }
  /** The port path is unavailable or broke: fall back to the IPC path. */
  | { kind: 'fallback' }
  /** The document was replaced while the save waited (e.g. for the destination): nothing written. */
  | { kind: 'stale' }

/**
 * Save through the worker's port. `approve` asks main for a token for the destination (null:
 * cancelled). A save the io-host lost its cached blocks for is retried once with everything.
 */
export async function saveViaHostPort(host: DocClient, bridge: PortBridge, approve: () => Promise<{ token: string } | null>, opts: { journalReset?: boolean; nullApprovalFallsBack?: boolean; epoch?: number; format?: 'xlsx' | 'xlsm' } = {}): Promise<PortSaveOutcome> {
  const epoch = opts.epoch ?? host.epoch
  if (host.epoch !== epoch) return { kind: 'stale' }
  if (!(await ensureHostIoPort(host, bridge).catch(() => false))) return { kind: 'fallback' }
  for (let attempt = 0; attempt < 2; attempt++) {
    const approval = await approve()
    if (!approval) return { kind: opts.nullApprovalFallsBack ? 'fallback' : 'cancelled' }
    // Re-check after every wait: the save is for the document it started on, never its replacement.
    if (host.epoch !== epoch) return { kind: 'stale' }
    const r = await host.saveToIo(approval.token, { journalReset: opts.journalReset, epoch, format: opts.format }).catch((e: Error) => {
      if (host.epoch !== epoch) return { kind: 'stale' as const }
      throw e
    })
    if (r.kind === 'stale') return { kind: 'stale' }
    if (r.kind === 'saved') return { kind: 'saved', path: r.path, token: r.token, stats: r.result, destToken: approval.token, journalGen: r.journalGen }
    if (r.kind === 'failed') {
      if (r.code === 'missing') continue
      throw new Error(r.message)
    }
    portLost()
    return { kind: 'fallback' }
  }
  return { kind: 'fallback' }
}

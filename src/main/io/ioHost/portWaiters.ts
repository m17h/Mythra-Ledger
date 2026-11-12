/**
 * Main-process bookkeeping for direct-port approvals (plain Node, unit-testable): which tokens are
 * outstanding, what kind of write each approved, and a promise per token that settles when the
 * io-host reports the save ended, was refused, or never arrived.
 */
import type { PortSaveEvent } from './protocol'

/** 'file': a user save (recent files etc.); 'snapshot': an AutoRecover snapshot (staging file). */
export type PortSaveKind = 'file' | 'snapshot'

export class PortSaveError extends Error {
  constructor(message: string, readonly code: 'denied' | 'failed' | 'timeout' | 'crashed') { super(message) }
}

interface Waiter { kind: PortSaveKind; resolve: (path: string) => void; reject: (e: PortSaveError) => void; timer: ReturnType<typeof setTimeout>; running: boolean; runningTimeoutMs: number }

export class PortSaveWaiters {
  private waiters = new Map<string, Waiter>()
  /** Production terminates a stalled io-host, then failAll settles only after process exit.
   * Never discard a staging file while its writer is still alive. */
  constructor(private onRunningTimeout: (token: string) => void = token => console.warn('[io-host] save watchdog expired', token)) {}

  /**
   * Track `token`. The promise resolves with the written path on success and rejects on failure,
   * refusal, or when nothing is reported within `timeoutMs` (the io-host's approval TTL plus a
   * margin, so an unused approval cannot hold resources forever). Never rejects unobserved.
   */
  register(token: string, kind: PortSaveKind, timeoutMs: number, runningTimeoutMs = 10 * 60_000): Promise<string> {
    const done = new Promise<string>((resolve, reject) => {
      const timer = setTimeout(() => { this.waiters.delete(token); reject(new PortSaveError('The save was not received in time.', 'timeout')) }, timeoutMs)
      ;(timer as { unref?: () => void }).unref?.()
      this.waiters.set(token, { kind, resolve, reject, timer, running: false, runningTimeoutMs })
    })
    done.catch(() => {})
    return done
  }

  /** Apply an io-host event; returns the kind of the token it concerned (null: none we issued). */
  settle(m: Omit<PortSaveEvent, 'type'>): PortSaveKind | null {
    if (typeof m.token !== 'string') return null
    const w = this.waiters.get(m.token)
    if (!w) return null
    if (m.phase === 'start') {
      if (!w.running) {
        clearTimeout(w.timer)
        w.running = true
        const token = m.token
        w.timer = setTimeout(() => this.onRunningTimeout(token), w.runningTimeoutMs)
        w.timer.unref?.()
      }
      return w.kind
    }
    this.waiters.delete(m.token)
    clearTimeout(w.timer)
    if (m.phase === 'end' && m.ok && m.path) w.resolve(m.path)
    else w.reject(new PortSaveError(m.message || (m.phase === 'denied' ? 'The save was not approved.' : 'The save failed.'), m.phase === 'denied' ? 'denied' : 'failed'))
    return w.kind
  }

  /** The io-host went away: every outstanding approval fails. */
  failAll(message: string): void {
    for (const [token, w] of this.waiters) { this.waiters.delete(token); clearTimeout(w.timer); w.reject(new PortSaveError(message, 'crashed')) }
  }

  get size(): number { return this.waiters.size }
}

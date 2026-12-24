/**
 * io-host side of the direct renderer ports (plain Node, testable). A save over a port must
 * present a one-time token that MAIN issued for that window and destination (main validated the
 * path); the request itself gets exactly the validation main applies to IPC saves.
 */
import { isAbsolute } from 'node:path'
import { MissingBlocksError } from '../../../core/io/save/assemble'
import { runHostSave, type HostState } from './hostCore'
import { validRendererSave, type PortReply, type PortSaveEvent, type PortSaveMessage } from './protocol'

interface Approval { path: string; windowId: number; at: number; encrypt?: string }

export class PortSessions {
  private approvals = new Map<string, Approval>()
  private waiters = new Map<string, () => void>()
  constructor(private state: HostState, private notify: (m: Omit<PortSaveEvent, 'type'>) => void, private now = () => Date.now(), private ttlMs = 120_000) {}

  approve(token: string, path: string, windowId: number, encrypt?: string): void {
    if (typeof token !== 'string' || token.length > 100 || typeof path !== 'string' || !isAbsolute(path) || !Number.isInteger(windowId)) return
    for (const [key, approval] of this.approvals) if (this.now() - approval.at > this.ttlMs) this.approvals.delete(key)
    if (this.approvals.size >= 4096) this.approvals.delete(this.approvals.keys().next().value!)
    this.approvals.set(token, { path, windowId, at: this.now(), encrypt })
    this.waiters.get(token)?.()
  }

  /** The approval travels main -> io-host on another channel: give it a moment to arrive. */
  private async take(token: string, windowId: number): Promise<Approval | null> {
    if (!this.approvals.has(token)) await new Promise<void>(resolve => {
      const t = setTimeout(() => { this.waiters.delete(token); resolve() }, 3000)
      this.waiters.set(token, () => { clearTimeout(t); this.waiters.delete(token); resolve() })
    })
    const a = this.approvals.get(token)
    this.approvals.delete(token)
    if (!a || a.windowId !== windowId || this.now() - a.at > this.ttlMs) return null
    return a
  }

  async handle(windowId: number, raw: unknown): Promise<PortReply | null> {
    const msg = raw as Partial<PortSaveMessage>
    if (!msg || msg.type !== 'save' || typeof msg.id !== 'number' || typeof msg.token !== 'string') return null
    const approval = await this.take(msg.token, windowId)
    if (!approval) {
      this.notify({ phase: 'denied', token: msg.token.slice(0, 100) })
      return { type: 'failed', id: msg.id, code: 'denied', message: 'This save was not approved.' }
    }
    let request: ReturnType<typeof validRendererSave>
    try { request = validRendererSave(msg.request) } catch (e) {
      const message = e instanceof Error ? e.message : String(e)
      // The approval is spent: tell main, so a waiting AutoRecover snapshot fails now.
      this.notify({ phase: 'denied', token: msg.token, message })
      return { type: 'failed', id: msg.id, code: 'failed', message }
    }
    this.notify({ phase: 'start', token: msg.token })
    let ok = false
    let sha256: string | undefined
    let notice: string | undefined
    let message: string | undefined
    try {
      const result = await runHostSave({ ...request, path: approval.path, namespace: `window:${windowId}`, ...(approval.encrypt === undefined ? {} : { encrypt: approval.encrypt }) }, this.state)
      sha256 = result.sha256
      notice = result.notice
      ok = true
      return { type: 'saved', id: msg.id, path: approval.path, result }
    } catch (e) {
      message = e instanceof Error ? e.message : String(e)
      return { type: 'failed', id: msg.id, code: e instanceof MissingBlocksError ? 'missing' : 'failed', message }
    } finally {
      this.notify({ phase: 'end', token: msg.token, path: approval.path, ok, sha256, notice, ...(message ? { message: message.slice(0, 2000) } : {}) })
    }
  }
}

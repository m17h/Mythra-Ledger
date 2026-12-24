/**
 * AutoRecover snapshots written by the io-host over a renderer's direct port (plain Node,
 * unit-testable). With the DocumentHost flag on, the worker builds the snapshot request and sends
 * it straight to the io-host, so the ~20 MB request never crosses the UI thread or main.
 *
 *   approve(windowId, info)  main reserves a staging file in the AutoRecover folder for that
 *                            window's entry and approves ONE port write to it (window-bound,
 *                            expiring token, exactly like files:approve-host-save).
 *   (port)                   the producer sends { type: 'save', token, request } to the io-host.
 *   io-host 'end'            main commits the staging file as the entry's base and drops the
 *                            journal (RecoveryStore.commitSnapshot), as recovery:save-host does.
 *   done(windowId, token)    resolves once that commit has finished (or failed). Producers must
 *                            await it before sending further journal batches: batches sent
 *                            earlier belong to the previous base and the commit deletes them.
 */
import type { RecoveryInfo, RecoveryStore } from './store'

type SnapshotInfo = Omit<RecoveryInfo, 'size' | 'base' | 'baseHash'>
export type SnapshotOutcome = { savedAt: number } | { error: { code: string; message: string } }

export interface PortSnapshotDeps {
  store: RecoveryStore
  /** Approve one port write of `windowId` to `path`; `done` settles when the io-host reports it. */
  approve(windowId: number, path: string, encrypt?: string): Promise<{ token: string; done: Promise<string> } | null>
  now?: () => number
}

export class PortSnapshots {
  private pending = new Map<string, { windowId: number; outcome: Promise<SnapshotOutcome> }>()
  constructor(private deps: PortSnapshotDeps) {}

  /** null: no io-host available (use recovery:save-host). */
  async approve(windowId: number, info: SnapshotInfo, encrypt?: string): Promise<{ token: string } | null> {
    const { store } = this.deps
    const staging = await store.reserveSnapshot(info.id)
    let approval: Awaited<ReturnType<PortSnapshotDeps['approve']>>
    try { approval = await this.deps.approve(windowId, staging, encrypt) } catch (e) { await store.discardSnapshot(staging); throw e }
    if (!approval) { await store.discardSnapshot(staging); return null }
    const now = this.deps.now ?? Date.now
    const outcome: Promise<SnapshotOutcome> = approval.done.then(
      () => store.commitSnapshot({ ...info, savedAt: now() }, staging).then(full => ({ savedAt: full.savedAt })),
      async (e: { code?: string; message?: string }) => { await store.discardSnapshot(staging); throw e }
    ).catch((e: { code?: string; message?: string }) => ({ error: { code: typeof e?.code === 'string' ? e.code : 'failed', message: String(e?.message ?? e) } }))
    const token = approval.token
    this.pending.set(token, { windowId, outcome })
    // Kept a while after settling so a late done() still gets the answer.
    void outcome.then(() => setTimeout(() => this.pending.delete(token), 60_000).unref?.())
    return { token }
  }

  /** The outcome of a snapshot this window was approved for. */
  async done(windowId: number, token: unknown): Promise<SnapshotOutcome> {
    const p = typeof token === 'string' ? this.pending.get(token) : undefined
    if (!p || p.windowId !== windowId) return { error: { code: 'unknown', message: 'Unknown AutoRecover snapshot.' } }
    return p.outcome
  }
}

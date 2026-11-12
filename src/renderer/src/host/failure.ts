/**
 * What happens when the DocumentHost worker fails (crash, exit, unreadable message) or stops
 * answering (watchdog). The authoritative document lived in the worker; the replica here is
 * partial, so it is never saved or edited. Instead:
 *  1. the AutoRecover journal text this thread still holds is flushed to main right away;
 *  2. main is told (recovery:host-failed): it keeps this window's AutoRecover entry (like a renderer
 *     crash) and offers to recover — reloading the window, which then restores the document from
 *     the AutoRecover snapshot + journal — or, for a hang, to keep waiting.
 */
import { useUi } from '../state/ui'
import type { DocClient } from './client'

export interface FailureBridge {
  hostFailed?(info: { reason: string; hung: boolean }): Promise<{ action: 'wait' | 'recover' | 'closed' | 'gone' } | null>
}

const bridge = (): FailureBridge | undefined => (globalThis as { api?: { recovery?: FailureBridge } }).api?.recovery

let handling: Promise<string> | null = null

export function handleHostFailure(client: DocClient, reason: string, hung: boolean, b: FailureBridge | undefined = bridge()): Promise<string> {
  handling ??= (async () => {
    try {
      // The journal buffer is all that's left of the newest edits: hand it to main first.
      try {
        const { flushJournal } = await import('../recovery/autorecover')
        await flushJournal()
      } catch (e) {
        console.error('AutoRecover flush after a document engine failure failed:', e)
      }
      if (!hung) useUi.getState().set({ status: 'The document engine stopped. Recover the document from AutoRecover.' })
      const r = (await b?.hostFailed?.({ reason, hung }).catch(() => null)) ?? null
      if (r?.action === 'wait') client.resetHang()
      return r?.action ?? 'none'
    } finally {
      handling = null
    }
  })()
  return handling
}

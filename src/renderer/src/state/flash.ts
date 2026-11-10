/**
 * Tracks cells recently changed by Claude (ChangeSet.origin === 'claude') so the
 * grid can draw a brief highlight that fades out.
 */
import { onDocChange } from './doc'

const FLASH_MS = 2200
/** sheetId -> cellKey -> timestamp */
export const claudeFlash = new Map<string, Map<number, number>>()
const listeners = new Set<() => void>()

export function onFlash(l: () => void): () => void {
  listeners.add(l)
  return () => listeners.delete(l)
}

let installed = false
export function installFlashTracking(): void {
  if (installed) return
  installed = true
  onDocChange((cs) => {
    if (cs.origin !== 'claude') return
    const now = performance.now()
    for (const [sheetId, keys] of cs.cells) {
      let m = claudeFlash.get(sheetId)
      if (!m) claudeFlash.set(sheetId, (m = new Map()))
      let n = 0
      for (const k of keys) {
        m.set(k, now)
        if (++n > 20000) break
      }
    }
    for (const l of listeners) l()
  })
}

/** Drop expired entries; returns true when any highlight is still animating. */
export function pruneFlash(now = performance.now()): boolean {
  let any = false
  for (const [id, m] of claudeFlash) {
    for (const [k, t] of m) if (now - t > FLASH_MS) m.delete(k)
    if (!m.size) claudeFlash.delete(id)
    else any = true
  }
  return any
}

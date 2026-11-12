/** Claude highlights retain immutable change sets, never copy/visit changed cells. */
import { onDocChange, useDoc } from './doc'

export const FLASH_MS = 2200
interface FlashBatch { keys: ReadonlySet<number>; time: number }
export const claudeFlash = new Map<string, FlashBatch[]>()
const listeners = new Set<() => void>()
export function onFlash(l: () => void): () => void {
  listeners.add(l)
  return () => listeners.delete(l)
}

/** Visible-cell lookup; newest edit wins when animation windows overlap. */
export function flashTime(sheetId: string, key: number): number | undefined {
  const batches = claudeFlash.get(sheetId)
  if (batches) for (let i = batches.length - 1; i >= 0; i--) if (batches[i].keys.has(key)) return batches[i].time
  return undefined
}

let installed = false
export function installFlashTracking(): void {
  if (installed) return
  installed = true
  let timer: ReturnType<typeof setTimeout> | undefined
  const expire = () => {
    timer = undefined
    if (pruneFlash()) timer = setTimeout(expire, FLASH_MS)
  }
  useDoc.subscribe((s, prev) => {
    if (s.workbook !== prev.workbook) {
      claudeFlash.clear()
      for (const l of listeners) l()
    }
  })
  onDocChange((cs) => {
    if (cs.origin !== 'claude') return
    const now = performance.now()
    pruneFlash(now)
    for (const [sheetId, keys] of cs.cells) {
      if (!keys.size) continue
      let batches = claudeFlash.get(sheetId)
      if (!batches) claudeFlash.set(sheetId, (batches = []))
      batches.push({ keys, time: now })
    }
    if (!timer) timer = setTimeout(expire, FLASH_MS)
    for (const l of listeners) l()
  })
}

/** O(recent transactions), not O(changed cells). */
export function pruneFlash(now = performance.now()): boolean {
  for (const [id, batches] of claudeFlash) {
    let n = 0
    while (n < batches.length && now - batches[n].time >= FLASH_MS) n++
    if (n) batches.splice(0, n)
    if (!batches.length) claudeFlash.delete(id)
  }
  return claudeFlash.size > 0
}

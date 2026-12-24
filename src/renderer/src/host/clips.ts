/**
 * Clipboard snapshots kept beside the document, by number: the windows that show it pass references
 * ({__hostClip}) around, so what was copied in one is pasted in full in another.
 */
import type { ClipboardData } from '@core/commands'
import type { Workbook } from '@core/model/workbook'

interface Clips { map: Map<number, unknown>; next: number }
const stores = new WeakMap<Workbook, Clips>()
export function clipsOf(wb: Workbook): Clips {
  let c = stores.get(wb)
  if (!c) stores.set(wb, (c = { map: new Map(), next: 1 }))
  return c
}

/** Keep a snapshot and give the reference that stands for it. */
export function keepClip(wb: Workbook, data: ClipboardData): ClipboardData {
  const c = clipsOf(wb), id = c.next++
  c.map.set(id, data)
  // The UI keeps one internal clipboard; keep a few in case a paste races a new copy.
  for (const k of c.map.keys()) if (c.map.size > 4 && k !== id) c.map.delete(k)
  return { __hostClip: id, h: data.cells.length, w: data.cells[0]?.length ?? 0, sourceSheetId: data.sourceSheetId, source: data.source } as unknown as ClipboardData
}

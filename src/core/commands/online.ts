/** Answers from the web for the cells that asked (see core/online). */
import type { Workbook } from '../model/workbook'
import { isError, pictureOf, type CellValue } from '../model/types'
import { readKey, type OnlineAnswer, type OnlineKey } from '../online'

interface OnlineEngine {
  onlineCells(): { keys: OnlineKey[]; value: CellValue }[]
  recalculateAsking(keys: ReadonlySet<OnlineKey>): void
}
const engineOf = (wb: Workbook): OnlineEngine | null => (wb.engine && 'onlineCells' in wb.engine ? (wb.engine as unknown as OnlineEngine) : null)

/** Everything the cells of the workbook read from the web, also where a value of the file still stands. */
export const onlineKeys = (wb: Workbook): OnlineKey[] => [...new Set(engineOf(wb)?.onlineCells().flatMap((c) => c.keys))]

/** The same for a workbook just opened, and of these the ones cells have no result for (`open`). */
export function onlineOpen(wb: Workbook): { keys: OnlineKey[]; open: OnlineKey[] } {
  const keys = new Set<OnlineKey>(), open = new Set<OnlineKey>()
  for (const c of engineOf(wb)?.onlineCells() ?? []) {
    const pic = pictureOf(c.value), none = c.value === null || (pic ? !wb.online.pictures.has(pic.src) : isError(c.value))
    for (const k of c.keys) { keys.add(k); if (none) open.add(k) }
  }
  return { keys: [...keys], open: [...open] }
}

/** Bytes (data URLs) of the pictures in cells, of these or of all, without those the caller has. */
export function cellPictures(wb: Workbook, sources: string[] | null, have: string[] = []): [string, string][] {
  const known = new Set(have)
  return [...(sources ?? wb.online.pictures.keys())].flatMap((s): [string, string][] => { const data = known.has(s) ? undefined : wb.online.pictures.get(s); return data ? [[s, data]] : [] })
}

/** Take over answers and calculate the cells that asked for them. Not an undo step, as with every result. */
export function onlineAnswers(wb: Workbook, answers: [OnlineKey, OnlineAnswer][]): void {
  for (const [key, a] of answers) {
    wb.online.answers.set(key, a)
    if ('image' in a) wb.online.pictures.set(readKey(key).url, a.image)
  }
  engineOf(wb)?.recalculateAsking(new Set(answers.map(([k]) => k)))
}

/**
 * Forget answers (these, all, or those that failed) so that they are asked for again; the cells keep
 * their values until the new ones are there.
 */
export function askAgain(wb: Workbook, which: OnlineKey[] | 'all' | 'failed'): void {
  const all = which === 'all' ? onlineKeys(wb) : which === 'failed' ? [...wb.online.answers].flatMap(([k, a]) => ('error' in a ? [k] : [])) : which
  if (!all.length) return
  for (const k of all) wb.online.answers.delete(k)
  engineOf(wb)?.recalculateAsking(new Set(all))
}

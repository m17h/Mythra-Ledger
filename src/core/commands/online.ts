/** Answers from the web for the cells that asked (see core/online). */
import type { Workbook } from '../model/workbook'
import { readKey, type OnlineAnswer, type OnlineKey } from '../online'

interface OnlineEngine {
  onlineKeys(): OnlineKey[]
  recalculateAsking(keys: ReadonlySet<OnlineKey>): void
}
const engineOf = (wb: Workbook): OnlineEngine | null => (wb.engine && 'onlineKeys' in wb.engine ? (wb.engine as unknown as OnlineEngine) : null)

/** Everything the cells of the workbook read from the web, also where a value of the file still stands. */
export const onlineKeys = (wb: Workbook): OnlineKey[] => engineOf(wb)?.onlineKeys() ?? []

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

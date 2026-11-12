import type { Sheet } from '../../model/sheet'
import type { RangeAddress } from '../../model/address'
import { MAX_COLS } from '../../model/address'
import { Cooperative } from '../sheetWriter'

/** Row sweep over stored keys, never over the area of a sparse merge. */
export async function removeMergeFollowers(sheet: Sheet, ranges: RangeAddress[], options: { budgetMs?: number; checkCancelled?: () => void } = {}): Promise<{ visited: number; yields: number }> {
  const co = new Cooperative(options.budgetMs ?? 12)
  if (!ranges.length) return { visited: 0, yields: 0 }
  await co.yieldNow()
  options.checkCancelled?.()
  const ordered = [...ranges].sort((a, b) => a.start.row - b.start.row)
  let next = 0, row = -1, minEnd = Infinity, visited = 0
  let active: RangeAddress[] = []
  const remove: number[] = []
  for (const key of sheet.cells.keys()) {
    const r = Math.floor(key / MAX_COLS), col = key - r * MAX_COLS
    if (r !== row && (minEnd < r || (ordered[next]?.start.row ?? Infinity) <= r)) {
      active = active.filter(m => m.end.row >= r)
      while (next < ordered.length && ordered[next].start.row <= r) {
        const m = ordered[next++]
        if (m.end.row >= r) active.push(m)
      }
      active.sort((a, b) => a.start.col - b.start.col)
      minEnd = Infinity
      for (let i = 0; i < active.length; i++) {
        minEnd = Math.min(minEnd, active[i].end.row)
        if (i && active[i - 1].end.col >= active[i].start.col) throw new Error('Overlapping merged ranges in workbook')
      }
    }
    row = r
    let lo = 0, hi = active.length
    while (lo < hi) { const mid = (lo + hi) >>> 1; if (active[mid].start.col <= col) lo = mid + 1; else hi = mid }
    const merge = active[lo - 1]
    if (merge && col <= merge.end.col && (r !== merge.start.row || col !== merge.start.col)) remove.push(key)
    if ((++visited & 1023) === 0 && co.due()) { await co.yieldNow(); options.checkCancelled?.() }
    // Bound temporary deletion keys; delete only after advancing the iterator past this batch.
    if (remove.length >= 1024) { for (const k of remove) sheet.cells.delete(k); remove.length = 0 }
  }
  for (const key of remove) sheet.cells.delete(key)
  options.checkCancelled?.()
  return { visited, yields: co.yields }
}

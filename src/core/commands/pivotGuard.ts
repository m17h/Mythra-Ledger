/**
 * A PivotTable report is changed through the PivotTable, not cell by cell: these checks refuse
 * edits that would leave a report half overwritten, as Excel does. Reports made by older versions
 * of the app (plain formatted cells, no style) stay freely editable.
 */
import { rangeContains, rangesIntersect, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import { isModern, pivotAreas } from '../pivot/getPivotData'
import type { PivotDef } from '../pivot/types'

export const PART_OF_PIVOT = 'We can’t make this change for the selected cells because it will affect a PivotTable. Use the field list to change the report.'

const inside = (a: RangeAddress, b: RangeAddress) => rangeContains(b, a.start) && rangeContains(b, a.end)
const guarded = (sheet: Sheet): PivotDef[] => sheet.props.pivots?.filter((p) => p.output && isModern(p)) ?? []

/** Contents of `range` are about to change: reports it touches must lie in it (or in `moving`) whole. */
export function assertPivotsWhole(sheet: Sheet, range: RangeAddress, moving?: RangeAddress): void {
  for (const p of guarded(sheet)) {
    if (!rangesIntersect(p.output!, range) || !pivotAreas(p).some((a) => rangesIntersect(a, range))) continue
    if (!inside(p.output!, range) && !(moving && inside(p.output!, moving))) throw new Error(PART_OF_PIVOT)
  }
}

/** The cells of `range` are about to trade places (sort): never through a report, not even a whole one. */
export function assertNoPivots(sheet: Sheet, range: RangeAddress): void {
  for (const p of guarded(sheet)) if (rangesIntersect(p.output!, range) && pivotAreas(p).some((a) => rangesIntersect(a, range))) throw new Error(PART_OF_PIVOT)
}

/** Rows or columns are about to be inserted or deleted: not through the middle of a report. */
export function assertBandKeepsPivots(sheet: Sheet, axis: 'row' | 'col', at: number, count: number, insert: boolean): void {
  for (const p of guarded(sheet)) {
    const s = p.output!.start[axis]
    const e = p.output!.end[axis]
    if (insert ? at > s && at <= e : at <= e && at + count - 1 >= s && !(at <= s && at + count - 1 >= e)) throw new Error(PART_OF_PIVOT)
  }
}

/**
 * "Merge and center cells with labels" of a PivotTable, as Excel does it: column labels span their
 * items, row labels in tabular form too; labels of totals and closed groups reach to the values.
 */
import type { RangeAddress } from '../model/address'
import type { PivotDef, PivotReportMap } from './types'

const digit = (s: string) => parseInt(s, 36)
type Line = { kind: string; first: number; last: number }
const lines = (codes: string): Line[] => (codes.match(/.../g) ?? []).map((x) => ({ kind: x[0], first: digit(x[1]), last: digit(x[2]) }))

/** Merges along one axis: `at` puts (line, level) runs into the sheet. `deepest` = the last level. */
function spans(all: Line[], deepest: number, at: (from: number, to: number, level: number, toLevel: number) => void): void {
  /** A line that ends what a label of level k covers: another label there or above, its total or the blank line after it. */
  const ends = (l: Line, k: number) => l.kind === 't' || l.first <= k
  all.forEach((l, i) => {
    if (l.kind === 't') return at(i, i, 0, deepest)
    if (l.kind === 's' || l.kind === 'b') return at(i, i, l.first, deepest)
    for (let k = l.first; k <= l.last; k++) {
      if (l.kind === 'c' && k === l.last) { at(i, i, k, deepest); continue }
      if (k >= deepest) continue
      let end = i
      while (end + 1 < all.length && !ends(all[end + 1], k)) end++
      at(i, end, k, k)
    }
  })
}

/** Are the row labels of the report merged? Only when every field stands in a column of its own. */
export const mergesRows = (def: Pick<PivotDef, 'rows' | 'layout' | 'valuesLayout' | 'report'>): boolean => {
  const levels = def.report!.rowLevels
  return levels.slice(0, -1).every((f) => ((f >= 0 ? def.rows[f]?.layout : def.valuesLayout) ?? def.layout ?? 'compact') === 'tabular') && (levels.length > 1 || def.report!.labelCols > 1)
}

/** The merged cells of a report on its sheet. */
export function labelMerges(def: Pick<PivotDef, 'rows' | 'layout' | 'valuesLayout' | 'location'> & { report: PivotReportMap }): RangeAddress[] {
  const { report: m, location: o } = def, out: RangeAddress[] = [], top = o.row + m.filterRows, body = top + m.headerRows
  const add = (r1: number, c1: number, r2: number, c2: number) => { if (r1 !== r2 || c1 !== c2) out.push({ start: { row: r1, col: o.col + c1 }, end: { row: r2, col: o.col + c2 } }) }
  const levels = m.colLevels.length, head = body - levels
  if (levels) spans(lines(m.cols), levels - 1, (from, to, level, toLevel) => add(head + level, m.labelCols + from, head + toLevel, m.labelCols + to))
  if (mergesRows(def)) spans(lines(m.rows), m.rowLevels.length - 1, (from, to, level, toLevel) => add(body + from, m.levelCols[level], body + to, toLevel === level ? m.levelCols[level] : m.labelCols - 1))
  return out
}

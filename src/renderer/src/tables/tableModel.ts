/**
 * Pure helpers behind the table UI: where Tab goes inside a table, which rows and columns a
 * selection covers, and the text shown for structured references. Unit tested without a DOM.
 */
import { rangeContains, rangesIntersect, type CellAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { TableDef } from '@core/model/types'
import { firstDataRow, lastDataRow, tableAt } from '@core/model/tables'
import { localStructured } from '@core/engine/structured'

/**
 * Tab / Shift+Tab at the edge of a table: on to the next / previous row, as in Excel. `append` = the
 * last data cell, where Tab adds a row. Null when the ordinary move applies.
 */
export function tableTabTarget(t: TableDef, at: CellAddress, dir: 'right' | 'left', hidden: { row(r: number): boolean; col(c: number): boolean }): (CellAddress & { append?: boolean }) | null {
  const { start, end } = t.range
  let first = start.col
  let last = end.col
  while (first < last && hidden.col(first)) first++
  while (last > first && hidden.col(last)) last--
  if (dir === 'right') {
    if (at.col !== last) return null
    // The last data cell adds a row, above the total row when there is one.
    if (at.row === lastDataRow(t)) return { row: at.row + 1, col: first, append: true }
    if (at.row >= end.row) return null
    let row = at.row + 1
    while (row < end.row && hidden.row(row)) row++
    return { row, col: first }
  }
  if (at.col !== first || at.row <= start.row) return null
  let row = at.row - 1
  while (row > start.row && hidden.row(row)) row--
  return { row, col: last }
}

/** Data rows (sheet rows) of the table the selection covers, or null when it only touches header / totals. */
export function selectedRows(t: TableDef, ranges: RangeAddress[]): { from: number; to: number } | null {
  const r = ranges[ranges.length - 1]
  if (!r || !rangesIntersect(r, t.range)) return null
  const from = Math.max(r.start.row, firstDataRow(t))
  const to = Math.min(r.end.row, lastDataRow(t))
  return from <= to ? { from, to } : null
}

export function selectedCols(t: TableDef, ranges: RangeAddress[]): { from: number; to: number } | null {
  const r = ranges[ranges.length - 1]
  if (!r || !rangesIntersect(r, t.range)) return null
  return { from: Math.max(r.start.col, t.range.start.col), to: Math.min(r.end.col, t.range.end.col) }
}

export const isSelectionInside = (t: TableDef, r: RangeAddress) => rangeContains(t.range, r.start) && rangeContains(t.range, r.end)

/** Formula text as people see it: inside a table, that table's own name is left out ([@Qty], not Table1[@Qty]). */
export function shownText(sheet: Pick<Sheet, 'props'> | undefined, row: number, col: number, text: string): string {
  if (!text.startsWith('=') || !text.includes('[')) return text
  const t = tableAt(sheet, row, col)
  return t ? '=' + localStructured(text.slice(1), t.name) : text
}

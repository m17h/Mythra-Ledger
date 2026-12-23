/** Small per-sheet records that follow row and column edits: the last sort and the ignored errors. */
import type { RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { IgnoredError } from '../model/types'
import type { Workbook } from '../model/workbook'

/** Store the ignored errors without empty entries (absent when none are left). */
export function setIgnoredErrors(wb: Workbook, sheetId: string, list: IgnoredError[] | undefined): void {
  const kept = list?.filter((e) => e.ranges.length && e.checks.length)
  wb.setSheetProp(sheetId, 'ignoredErrors', kept?.length ? kept : undefined)
}

/** After rows / columns were inserted or deleted. `range` / `line` give new positions, null when gone. */
export function adjustSheetState(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', range: (r: RangeAddress) => RangeAddress | null, line: (i: number) => number | null): void {
  const { ignoredErrors, sortState, advancedFilter } = sheet.props
  if (advancedFilter) {
    const { criteria, ...rest } = advancedFilter
    const list = range(rest.range), crit = criteria && range(criteria)
    wb.setSheetProp(sheet.id, 'advancedFilter', list ? { ...rest, range: list, ...(crit ? { criteria: crit } : {}) } : undefined)
  }
  if (ignoredErrors) setIgnoredErrors(wb, sheet.id, ignoredErrors.map((e) => ({ ...e, ranges: e.ranges.map(range).filter((r): r is RangeAddress => !!r) })))
  if (!sortState) return
  const next = range(sortState.range)
  const keyed = axis === (sortState.leftToRight ? 'row' : 'col')
  const keys = sortState.keys.flatMap((k) => {
    const col = keyed ? line(k.col) : k.col
    return col === null ? [] : [{ ...k, col }]
  })
  wb.setSheetProp(sheet.id, 'sortState', next && keys.length ? { ...sortState, range: next, keys } : undefined)
}

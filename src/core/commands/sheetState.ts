/** Small per-sheet records that follow edits: the last sort, an advanced filter, ignored errors and watched cells. */
import { rangeContains, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { IgnoredError, ProtectedRange } from '../model/types'
import type { Workbook } from '../model/workbook'
import { movedScenarios } from './scenarios'

/** Store the ignored errors without empty entries (absent when none are left). */
export function setIgnoredErrors(wb: Workbook, sheetId: string, list: IgnoredError[] | undefined): void {
  const kept = list?.filter((e) => e.ranges.length && e.checks.length)
  wb.setSheetProp(sheetId, 'ignoredErrors', kept?.length ? kept : undefined)
}

/** Store the edit ranges of a sheet after its cells moved; those without cells are gone. */
export function setProtectedRanges(wb: Workbook, sheetId: string, list: ProtectedRange[]): void {
  const left = list.filter((p) => p.ranges.length)
  wb.setSheetProp(sheetId, 'protectedRanges', left.length ? left : undefined)
}

/** After rows / columns were inserted or deleted. `range` / `line` give new positions, null when gone. */
export function adjustSheetState(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', range: (r: RangeAddress) => RangeAddress | null, line: (i: number) => number | null): void {
  const { ignoredErrors, sortState, advancedFilter, watches, scenarios, protectedRanges } = sheet.props
  if (protectedRanges) setProtectedRanges(wb, sheet.id, protectedRanges.map((p) => ({ ...p, ranges: p.ranges.map(range).filter((r): r is RangeAddress => !!r) })))
  if (scenarios) wb.setSheetProp(sheet.id, 'scenarios', movedScenarios(scenarios, (c) => { const at = line(c[axis]); return at === null ? null : { ...c, [axis]: at } }))
  if (watches) {
    const left = watches.flatMap((w) => { const at = line(w[axis]); return at === null ? [] : [{ ...w, [axis]: at }] })
    wb.setSheetProp(sheet.id, 'watches', left.length ? left : undefined)
  }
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

/** Edit ranges inside the moved cells go with them, on the same sheet. */
export function moveProtectedRanges(wb: Workbook, sheetId: string, from: RangeAddress, dRow: number, dCol: number): void {
  const list = wb.getSheet(sheetId)?.props.protectedRanges, inside = (r: RangeAddress) => rangeContains(from, r.start) && rangeContains(from, r.end)
  if (!list?.some((p) => p.ranges.some(inside))) return
  const shift = (r: RangeAddress): RangeAddress => ({ start: { row: r.start.row + dRow, col: r.start.col + dCol }, end: { row: r.end.row + dRow, col: r.end.col + dCol } })
  setProtectedRanges(wb, sheetId, list.map((p) => ({ ...p, ranges: p.ranges.map((r) => (inside(r) ? shift(r) : r)) })))
}

/** Watched cells travel with a cut and paste. */
export function moveWatches(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, dRow: number, dCol: number): void {
  const list = wb.getSheet(fromSheetId)?.props.watches ?? []
  const moved = list.filter((w) => rangeContains(from, w)).map((w) => ({ row: w.row + dRow, col: w.col + dCol }))
  if (!moved.length) return
  const stay = list.filter((w) => !rangeContains(from, w))
  const other = fromSheetId === toSheetId ? stay : (wb.getSheet(toSheetId)?.props.watches ?? [])
  if (fromSheetId !== toSheetId) wb.setSheetProp(fromSheetId, 'watches', stay.length ? stay : undefined)
  wb.setSheetProp(toSheetId, 'watches', [...other.filter((w) => !moved.some((m) => m.row === w.row && m.col === w.col)), ...moved])
}

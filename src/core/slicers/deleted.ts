/**
 * Items deleted from the source data. A slicer goes on listing what its field once had (Slicer
 * Settings > "Show items deleted from the data source"), so its cache remembers the values it met:
 * those of the opened file and of every refresh. Only for plain fields, not for groups.
 */
import { PivotFields, sameName, type PivotItem, type PivotSource } from '../pivot/fields'
import { pivotItemKey } from '../pivot/items'
import type { CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { PivotDef } from '../pivot/types'
import type { SlicerCache } from './types'

/** A field with more different values than this is not one to click through. */
const MOST = 5000

const plain = (def: Pick<PivotDef, 'groups'>, field: string) => !def.groups?.some((g) => sameName(g.name, field))
const itemsOf = (values: readonly CellValue[], format?: string): PivotItem[] => new PivotFields({}, { headers: ['x'], rows: values.map((v) => [v]), formats: [format] }).column(0).items

/** `seen` together with the values the field has now; the same array when there is nothing new. */
function withValues(seen: readonly CellValue[], values: Iterable<CellValue>): readonly CellValue[] {
  const keys = new Set(seen.map(pivotItemKey)), more: CellValue[] = []
  for (const v of values) { const k = pivotItemKey(v); if (!keys.has(k)) { keys.add(k); more.push(v) } }
  return !more.length ? seen : keys.size > MOST ? [] : [...seen, ...more]
}
export const remembered = (cache: SlicerCache, def: PivotDef, source: PivotSource): readonly CellValue[] => {
  const at = source.headers.findIndex((h) => sameName(h, cache.field ?? '')), seen = cache.seen ?? []
  if (cache.kind !== 'slicer' || at < 0 || !plain(def, cache.field!)) return seen
  return withValues(seen, new PivotFields({}, source).column(at).items.map((x) => x.value))
}

/** A PivotTable was written from `source`: its slicers remember the items (part of the undo step). */
export function rememberItems(wb: Workbook, def: PivotDef, source: PivotSource): void {
  const list = wb.props.slicers
  if (!list?.some((c) => c.kind === 'slicer' && c.pivots?.includes(def.id))) return
  const next = list.map((c) => { const seen = c.pivots?.includes(def.id) ? remembered(c, def, source) : c.seen ?? []; return seen === c.seen || (!seen.length && !c.seen) ? c : { ...c, seen: [...seen] } })
  if (next.some((c, i) => c !== list[i])) wb.setWorkbookProps({ ...wb.props, slicers: next })
}

/** What the field had once and has no more. */
export function deletedItems(cache: SlicerCache, def: PivotDef, now: readonly PivotItem[], format?: string): PivotItem[] {
  if (!cache.seen?.length || cache.field === undefined || !plain(def, cache.field)) return []
  const live = new Set(now.map((x) => x.key))
  return itemsOf(cache.seen, format).filter((x) => !live.has(x.key))
}

/** The items slicers remember of the fields of a PivotTable, for the file. */
export function rememberedItems(wb: Workbook, pivots: readonly string[]): (field: string) => PivotItem[] {
  const list = (wb.props.slicers ?? []).filter((c) => c.seen?.length && c.pivots?.some((p) => pivots.includes(p)))
  return (field) => itemsOf(list.filter((c) => sameName(c.field ?? '', field)).flatMap((c) => c.seen!))
}

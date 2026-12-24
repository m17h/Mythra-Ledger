/**
 * The filter of one PivotTable field, wherever the field is: on rows or columns, among the report
 * filters, or in no area (then `offReport` holds it). Slicers and timelines read and set it here.
 */
import { fieldIndex, PivotFields, sameName, visibleItems, type PivotFieldData, type PivotSource } from './fields'
import type { PivotAxisField, PivotDef, PivotFilterField, PivotLabelFilter } from './types'

export interface FieldFilter {
  /** Labels of the items that are not selected; absent = all are. */
  hidden?: string[]
  label?: PivotLabelFilter
}

export type FieldArea = 'rows' | 'cols' | 'filters'
export const areaOf = (def: Pick<PivotDef, 'rows' | 'cols' | 'filters'>, field: string): FieldArea | null =>
  (['rows', 'cols', 'filters'] as const).find((a) => def[a].some((f) => sameName(f.field, field))) ?? null

/** The grouping replaced the dates themselves (older Excel versions): a range of dates is then a filter of its own. */
const ownDates = (def: Pick<PivotDef, 'groups'>, field: string) => !!def.groups?.some((g) => sameName(g.name, field) && sameName(g.base, field) && g.by !== 'number' && g.by !== 'items')
/** Is a filter by dates kept in `offReport` although the field is in an area? */
export const rangeApart = (def: Pick<PivotDef, 'rows' | 'cols' | 'filters' | 'groups'>, field: string): boolean => { const a = areaOf(def, field); return (a !== 'rows' && a !== 'cols') || ownDates(def, field) }

/** `labels`: all items of the field; only asked for when a report filter lists what it selects. */
export function fieldFilter(def: PivotDef, field: string, labels: () => string[]): FieldFilter {
  const area = areaOf(def, field), off = def.offReport?.find((f) => sameName(f.field, field)), out: FieldFilter = {}
  if (area === 'filters') {
    const selected = def.filters.find((f) => sameName(f.field, field))!.selected
    if (selected) out.hidden = labels().filter((l) => !selected.some((s) => sameName(s, l)))
  } else {
    const hidden = (area ? def[area].find((f) => sameName(f.field, field)) : off)?.hidden
    if (hidden?.length) out.hidden = hidden
  }
  const label = off?.labelFilter ?? (area === 'rows' || area === 'cols' ? def[area].find((f) => sameName(f.field, field))!.labelFilter : undefined)
  if (label) out.label = label
  if (!out.hidden?.length) delete out.hidden
  return out
}

const without = <T extends object>(o: T, ...keys: (keyof T)[]): T => { const c = { ...o }; for (const k of keys) delete c[k]; return c }

/** The definition with that filter on the field; everything else as it was. */
export function withFieldFilter(def: PivotDef, field: string, filter: FieldFilter, labels: () => string[]): PivotDef {
  const area = areaOf(def, field), apart = rangeApart(def, field), next: PivotDef = { ...def }
  const off: PivotAxisField = { field }
  if (area === 'filters') {
    const hidden = filter.hidden?.length ? new Set(filter.hidden.map((x) => x.toLowerCase())) : null
    next.filters = def.filters.map((f): PivotFilterField => (!sameName(f.field, field) ? f : hidden ? { ...f, selected: labels().filter((l) => !hidden.has(l.toLowerCase())) } : without(f, 'selected')))
  } else if (area) {
    next[area] = def[area].map((f) => {
      if (!sameName(f.field, field)) return f
      const c = without(f, 'hidden', 'labelFilter')
      if (filter.hidden?.length) c.hidden = filter.hidden
      if (filter.label && !(apart && filter.label.date)) c.labelFilter = filter.label
      return c
    })
  } else if (filter.hidden?.length) off.hidden = filter.hidden
  if (filter.label && (!area || (apart && filter.label.date))) off.labelFilter = filter.label
  const rest = (def.offReport ?? []).filter((f) => !sameName(f.field, field))
  if (off.hidden || off.labelFilter) rest.push(off)
  if (rest.length) next.offReport = rest
  else delete next.offReport
  return next
}

/** The masks of a filter kept in `offReport`: a range of dates looks at the dates, not at what they are grouped to. */
export function offReportMasks(def: Pick<PivotDef, 'groups'>, fields: PivotFields, f: PivotAxisField): { data: PivotFieldData; pass: Uint8Array }[] {
  const data = fields.get(f.field), out: { data: PivotFieldData; pass: Uint8Array }[] = []
  if (f.labelFilter?.date && ownDates(def, f.field)) {
    const dates = fields.column(fieldIndex(fields.source, f.field))
    out.push({ data: dates, pass: visibleItems(dates, { labelFilter: f.labelFilter }) })
    if (f.hidden) out.push({ data, pass: visibleItems(data, { hidden: f.hidden }) })
  } else out.push({ data, pass: visibleItems(data, f) })
  return out
}

/** Labels of a field's items in the data (calculated ones left out). */
export const fieldLabels = (def: PivotDef, source: PivotSource, field: string): string[] => new PivotFields({ groups: def.groups }, source).get(field).items.map((x) => x.label)

export const sameFilter = (a: FieldFilter, b: FieldFilter): boolean => {
  const key = (f: FieldFilter) => JSON.stringify([f.hidden?.length ? [...f.hidden].map((x) => x.toLowerCase()).sort() : null, f.label ?? null])
  return key(a) === key(b)
}

/**
 * Fields change places, and their filters go with them: always out of `offReport` into the area a
 * field was put in, and for the fields in `keep` (those a slicer filters) wherever they go.
 */
export function carryFilters(was: PivotDef, now: PivotDef, keep: readonly string[], labels: (field: string) => string[]): PivotDef {
  let next = now
  const fields = new Map<string, string>()
  for (const f of [...(was.offReport ?? []).map((x) => x.field), ...keep]) fields.set(f.toLowerCase(), f)
  for (const field of fields.values()) {
    const a = areaOf(was, field), b = areaOf(next, field)
    if (a === b) continue
    const mine = keep.some((k) => sameName(k, field))
    if (!b && !mine) continue
    const list = () => labels(field), own = fieldFilter({ ...next, offReport: undefined }, field, list), old = fieldFilter(was, field, list)
    // A text filter has no place among the report filters.
    if (b === 'filters' && old.label && !old.label.date) delete old.label
    next = withFieldFilter(next, field, own.hidden || own.label ? { ...old, ...own } : old, list)
  }
  return next
}

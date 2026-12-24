/** Reads a pivotCacheDefinition part. */
import type { PivotCalcItem, PivotDateUnit, PivotGroupField } from '../../pivot/types'
import { pivotItemKey, pivotItemLabel } from '../../pivot/items'
import type { PivotItem, PivotSource } from '../../pivot/fields'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, type El } from '../preserve/xml'
import { cacheValue, EXT, flag, isoToSerial, num, str } from './xml'

export interface CacheField {
  name: string
  /** Shared items; empty when the values stand in the records. */
  shared: PivotItem[]
  /** Items as the pivot fields refer to them: the shared items, or the groups. */
  items: PivotItem[]
  numFmtId: number
  formula?: string
  /** In the source data (not a group or calculated field). */
  database: boolean
  group?: PivotGroupField
}

export interface CacheInfo {
  el: El
  fields: CacheField[]
  /** Missing for sources we cannot read; `unsupported` says why. */
  source?: { name?: string; sheet?: string; ref?: string }
  unsupported?: string
  calcItems: PivotCalcItem[]
  /** Id slicers and timelines know the cache by. */
  slicerId?: string
}

/** The source data as the cache holds it (Excel's own copy, from the last refresh). */
export function cachedSource(cache: CacheInfo, records: string): PivotSource {
  const cols = cache.fields.map((f, i) => ({ f, i })).filter(({ f }) => f.database)
  const rows = kidsNamed(parseEl(records), 'r').map((r) => {
    const cells = elementsOf(r)
    return cols.map(({ f, i }) => { const c = cells[i]; return !c ? null : local(c.name) === 'x' ? (f.shared[num(c, 'v') ?? -1]?.value ?? null) : cacheValue(c) })
  })
  return { headers: cols.map(({ f }) => f.name), rows }
}

/** Thrown for parts that do not fit together: such pivots stay preserved and are not shown. */
export class DamagedPivot extends Error {}

const item = (el: El): PivotItem => {
  const value = cacheValue(el)
  return { value: value === '' ? null : value, key: pivotItemKey(value), label: pivotItemLabel(value) }
}

export function readCache(xml: string): CacheInfo {
  const el = parseEl(xml)
  const src = kid(el, 'cacheSource')
  const info: CacheInfo = { el, fields: [], calcItems: [] }
  const ws = kid(src, 'worksheetSource')
  if (attr(src, 'type') !== 'worksheet' || !ws) {
    info.unsupported = attr(src, 'type') === 'consolidation' ? 'it combines several ranges (multiple consolidation ranges)' : 'its data comes from the Data Model or an external connection'
  } else if (Object.keys(ws.attrs).some((k) => /:id$/.test(k))) info.unsupported = 'its source data is in another workbook'
  else info.source = { name: str(ws, 'name'), sheet: str(ws, 'sheet'), ref: str(ws, 'ref') }
  if (kid(el, 'cacheHierarchies')) info.unsupported ??= 'it is based on a cube or the Data Model'
  const ext = elementsOf(kid(el, 'extLst')).find((e) => attr(e, 'uri') === EXT.cache)
  info.slicerId = attr(elementsOf(ext)[0], 'pivotCacheId')

  const list = kidsNamed(kid(el, 'cacheFields'), 'cacheField')
  for (const f of list) {
    const shared = elementsOf(kid(f, 'sharedItems')).map(item)
    info.fields.push({ name: str(f, 'name') ?? '', shared, items: shared, numFmtId: num(f, 'numFmtId') ?? 0, formula: str(f, 'formula'), database: flag(f, 'databaseField', true) })
  }
  list.forEach((f, i) => {
    const g = kid(f, 'fieldGroup')
    const field = info.fields[i]
    if (!g) return
    const range = kid(g, 'rangePr')
    const discrete = kid(g, 'discretePr')
    if (!range && !discrete) return
    const at = num(g, 'base') ?? i
    const base = info.fields[at]
    if (!base) throw new DamagedPivot('A grouped field has no base field.')
    field.items = elementsOf(kid(g, 'groupItems')).map((e, rank) => ({ ...item(e), rank }))
    const names = { name: field.name, base: base.name }
    if (range) {
      const by = attr(range, 'groupBy') ?? 'range'
      const auto = { start: flag(range, 'autoStart', true), end: flag(range, 'autoEnd', true) }
      const step = num(range, 'groupInterval')
      if (by === 'range') field.group = { ...names, by: 'number', step: step ?? 1, ...(auto.start ? {} : { start: num(range, 'startNum') }), ...(auto.end ? {} : { end: num(range, 'endNum') }) }
      else {
        field.group = {
          ...names, by: by as PivotDateUnit,
          ...(auto.start ? {} : { start: isoToSerial(attr(range, 'startDate') ?? '') }), ...(auto.end ? {} : { end: isoToSerial(attr(range, 'endDate') ?? '') }),
          ...(by === 'days' && step && step > 1 ? { step } : {})
        }
      }
    } else {
      // Items of the base field in the order of discretePr. One of its own name is not in a group.
      const from = at === i ? base.shared : base.items
      const groups = field.items.map((x) => ({ name: x.label, items: [] as string[] }))
      elementsOf(discrete).forEach((x, k) => {
        const to = groups[num(x, 'v') ?? 0]
        if (!to || !from[k]) throw new DamagedPivot('A manual group refers to a missing item.')
        to.items.push(from[k].label)
      })
      field.group = { ...names, by: 'items', groups: groups.filter((x) => x.items.length > 1 || (x.items.length === 1 && x.items[0].toLowerCase() !== x.name.toLowerCase())) }
    }
  })
  for (const c of kidsNamed(kid(el, 'calculatedItems'), 'calculatedItem')) {
    const refs = kidsNamed(kid(kid(c, 'pivotArea'), 'references'), 'reference')
    const field = info.fields[num(refs[0], 'field') ?? -1]
    const it = field?.items[num(elementsOf(refs[0]).find((x) => x.name.endsWith('x')), 'v') ?? -1]
    if (refs.length !== 1 || !it) {
      info.unsupported ??= 'it has a calculated item that applies to part of the report only'
      continue
    }
    info.calcItems.push({ field: field.name, name: it.label, formula: str(c, 'formula') ?? '' })
  }
  info.calcItems.forEach((c, i) => {
    const x = info.fields.find((f) => f.name === c.field)?.items.find((x) => x.label === c.name)
    if (x) x.calc = i
  })
  return info
}

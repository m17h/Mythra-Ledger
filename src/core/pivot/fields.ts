/** Fields of a pivot: source columns, grouped fields and calculated items, dictionary encoded. */
import type { CellValue } from '../model/types'
import { labelFilterTest } from './filters'
import { groupText, groupValues } from './groups'
import { US, userRegion, type Region } from '../locale/region'
import { compareItems, customListOf, PivotError, pivotItemKey, pivotItemLabel, pivotItemText } from './items'
import type { PivotAxisField, PivotDateUnit, PivotDef, PivotGroupField } from './types'

export interface PivotSource {
  /** Field names (unique, from the header row). */
  headers: string[]
  /** Data rows (without the header). */
  rows: CellValue[][]
  /** Number format per field (of its first data row), for items and new value fields. */
  formats?: (string | undefined)[]
}

export interface PivotItem {
  /** Shown value; null = (blank). */
  value: CellValue
  key: string
  label: string
  /** Order of a group; missing = sorts by value. */
  rank?: number
  /** A group of numbers or dates: its text goes by the region (groupText). */
  by?: 'number' | PivotDateUnit
  /** Index in `PivotDef.calcItems`. */
  calc?: number
}

/** What an item is shown as in the user's region. */
export const itemText = (item: PivotItem, format: string | undefined, r: Region = userRegion()): string => (item.by ? groupText(item.label, item.by, r) : pivotItemText(item.value, format, r))

export interface PivotFieldData {
  name: string
  items: PivotItem[]
  /** Item of each source row. */
  codes: Int32Array
  /** Position per item label (lower case). */
  byLabel: Map<string, number>
  format?: string
  group?: PivotGroupField
  /** Source column the field comes from. */
  column: number
}

export function fieldIndex(source: PivotSource, field: string): number {
  const up = field.toLowerCase()
  const i = source.headers.findIndex((h) => h.toLowerCase() === up)
  if (i < 0) throw new PivotError(`The field "${field}" is not in the PivotTable source data.`)
  return i
}

export const sameName = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

/** All field names of a pivot: the source's, then groups and calculated fields. */
export function pivotFieldNames(def: Pick<PivotDef, 'groups' | 'calcFields'>, source: PivotSource): string[] {
  return [...source.headers, ...(def.groups ?? []).filter((g) => !sameName(g.name, g.base)).map((g) => g.name), ...(def.calcFields ?? []).map((c) => c.name)]
}

export class PivotFields {
  private readonly cache = new Map<string, PivotFieldData>()

  constructor(
    private readonly def: Pick<PivotDef, 'groups' | 'calcItems'>,
    readonly source: PivotSource
  ) {}

  /** The field as the report uses it (grouped, with its calculated items). */
  get(name: string): PivotFieldData {
    const key = name.toLowerCase()
    let f = this.cache.get(key)
    if (f) return f
    const g = this.def.groups?.find((x) => sameName(x.name, name))
    f = g ? this.grouped(g) : this.column(fieldIndex(this.source, name))
    this.def.calcItems?.forEach((c, i) => {
      if (!sameName(c.field, name)) return
      if (!this.cache.has(key)) f = { ...f!, items: [...f!.items], byLabel: new Map(f!.byLabel) }
      this.cache.set(key, f!)
      addItem(f!, { value: c.name, key: pivotItemKey(c.name), label: c.name, calc: i })
    })
    this.cache.set(key, f!)
    return f!
  }

  /** The column itself, without a grouping that replaces it. */
  column(index: number): PivotFieldData {
    const key = `\u0001${index}`
    const hit = this.cache.get(key)
    if (hit) return hit
    const rows = this.source.rows
    const codes = new Int32Array(rows.length)
    const f: PivotFieldData = { name: this.source.headers[index], items: [], codes, byLabel: new Map(), format: this.source.formats?.[index], column: index }
    const seen = new Map<CellValue, number>()
    const keys = new Map<string, number>()
    for (let r = 0; r < rows.length; r++) {
      const v = rows[r][index] ?? null
      // The value itself first (cheap); its key only for values not met before.
      let code = seen.get(v)
      if (code === undefined) {
        const k = pivotItemKey(v)
        code = keys.get(k)
        if (code === undefined) {
          code = f.items.length
          keys.set(k, code)
          addItem(f, { value: v === '' ? null : v, key: k, label: pivotItemLabel(v) })
        }
        if (v === null || typeof v !== 'object') seen.set(v, code)
      }
      codes[r] = code
    }
    this.cache.set(key, f)
    return f
  }

  private grouped(g: PivotGroupField): PivotFieldData {
    const self = sameName(g.name, g.base)
    const base = self || !this.def.groups?.some((x) => sameName(x.name, g.base) && x !== g) ? this.column(fieldIndex(this.source, g.base)) : this.get(g.base)
    const f: PivotFieldData = { name: self ? base.name : g.name, items: [], codes: new Int32Array(base.codes.length), byLabel: new Map(), group: g, column: base.column }
    const map = new Int32Array(base.items.length)
    if (g.by === 'items') {
      const order = base.items.map((_, i) => i).sort((a, b) => compareBase(base.items[a], base.items[b]))
      const of = new Map<string, number>()
      g.groups.forEach((x, i) => x.items.forEach((label) => of.set(label.toLowerCase(), i)))
      const made = new Map<number, number>()
      for (const i of order) {
        const item = base.items[i]
        const gi = of.get(item.label.toLowerCase())
        if (gi === undefined) map[i] = addItem(f, { ...item, rank: f.items.length, calc: undefined })
        else {
          let at = made.get(gi)
          if (at === undefined) made.set(gi, (at = addItem(f, { value: g.groups[gi].name, key: pivotItemKey(g.groups[gi].name), label: g.groups[gi].name, rank: f.items.length })))
          map[i] = at
        }
      }
    } else {
      const grouping = groupValues(g, base.items.filter((x) => x.calc === undefined).map((x) => x.value))
      grouping.labels.forEach((label, rank) => addItem(f, { value: label, key: pivotItemKey(label), label, rank, by: g.by }))
      base.items.forEach((item, i) => (map[i] = grouping.of(item.value)))
    }
    for (let r = 0; r < f.codes.length; r++) f.codes[r] = map[base.codes[r]]
    return f
  }
}

function addItem(f: PivotFieldData, item: PivotItem): number {
  const i = f.items.push(item) - 1
  const low = item.label.toLowerCase()
  if (!f.byLabel.has(low)) f.byLabel.set(low, i)
  return i
}

function compareBase(a: PivotItem, b: PivotItem): number {
  if (a.rank !== undefined && b.rank !== undefined) return a.rank - b.rank
  return compareItems(a.value, b.value)
}

/** Items of a field in the order its settings ask for (sorting by a value field comes later). */
export function orderedItems(f: PivotFieldData, axis: Pick<PivotAxisField, 'sort' | 'order'>, lists: boolean): number[] {
  const months = lists ? customListOf(f.items.filter((i) => i.calc === undefined && i.rank === undefined).map((i) => i.value)) : null
  const natural = (a: PivotItem, b: PivotItem): number => {
    if (!axis.sort) {
      if ((a.calc === undefined) !== (b.calc === undefined)) return a.calc === undefined ? -1 : 1
      if (a.calc !== undefined) return a.calc - b.calc!
    } else if (f.group?.by === 'items') return compareItems(a.value, b.value)
    if (a.rank !== undefined || b.rank !== undefined) return compareBase(a, b)
    if (months && typeof a.value === 'string' && typeof b.value === 'string') return (months.get(a.value.toLowerCase()) ?? 99) - (months.get(b.value.toLowerCase()) ?? 99)
    return compareItems(a.value, b.value)
  }
  const list = f.items.map((_, i) => i)
  const sign = axis.sort === 'desc' ? -1 : 1
  if (axis.order) {
    const at = new Map(axis.order.map((x, i) => [x.toLowerCase(), i]))
    const place = f.items.map((x) => at.get(x.label.toLowerCase()) ?? Infinity)
    return list.sort((a, b) => (place[a] === place[b] ? natural(f.items[a], f.items[b]) : place[a] - place[b]))
  }
  return list.sort((a, b) => sign * natural(f.items[a], f.items[b]))
}

/** Which items a field's own filters let through (1 = visible). */
export function visibleItems(f: PivotFieldData, axis: Pick<PivotAxisField, 'hidden' | 'labelFilter'>): Uint8Array {
  const hidden = axis.hidden?.length ? new Set(axis.hidden.map((x) => x.toLowerCase())) : null
  const test = axis.labelFilter ? labelFilterTest(axis.labelFilter) : null
  const out = new Uint8Array(f.items.length)
  f.items.forEach((item, i) => {
    const text = itemText(item, f.format)
    out[i] = (!hidden || !(hidden.has(item.label.toLowerCase()) || hidden.has(text.toLowerCase()))) && (!test || test(item.by ? text : item.value, text)) ? 1 : 0
  })
  return out
}

/** Which items a report filter selects; null = all. */
export function selectedItems(f: PivotFieldData, selected: string[] | undefined): Uint8Array | null {
  if (!selected) return null
  const want = new Set(selected.map((x) => x.toLowerCase()))
  return Uint8Array.from(f.items, (item) => (want.has(item.label.toLowerCase()) || want.has(itemText(item, f.format).toLowerCase()) || want.has(itemText(item, f.format, US).toLowerCase()) ? 1 : 0))
}

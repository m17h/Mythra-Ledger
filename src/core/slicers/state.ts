/** What slicers and timelines show: the items of their field and which of them the filter lets through. Pure TS. */
import { displayText, computeFilteredRows, inDateGroup, isDateCell } from '../commands/filter'
import { hasCriterion } from '../commands/filterCriteria'
import { fieldFilter, offReportMasks } from '../pivot/fieldFilter'
import { fieldIndex, orderedItems, pivotFieldNames, PivotFields, sameName, selectedItems, visibleItems, type PivotSource } from '../pivot/fields'
import { isDateFormat } from '../format'
import { region, US } from '../locale/region'
import { dateToSerial, serialToParts } from '../model/dates'
import { firstDataRow, lastDataRow, tableAutoFilter } from '../model/tables'
import type { CellValue, DateGroup, TableDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { pivotItemText } from '../pivot/items'
import { readPivotSource, resolvePivotSource } from '../pivot/source'
import type { PivotDef, PivotLabelFilter } from '../pivot/types'
import { deletedItems } from './deleted'
import type { SlicerCache } from './types'

export interface SlicerItem {
  /** What the filter calls it. */
  label: string
  text: string
  /** The filter lets it through. */
  on: boolean
  /** The other filters leave rows with it. */
  data: boolean
}
export interface SlicerData {
  /** Name of the field. */
  title: string
  filtered: boolean
  items: SlicerItem[]
  /** Timelines: the first and last day of the years the data covers, and the days let through. */
  line?: { min: number; max: number; from?: number; to?: number }
  /** The field has a filter the slicer cannot show as its own selection. */
  other?: true
  /** Why nothing can be chosen. */
  off?: string
}

export const slicerCaches = (wb: Pick<Workbook, 'props'>): readonly SlicerCache[] => wb.props.slicers ?? []
export const slicerCache = (wb: Pick<Workbook, 'props'>, id: string): SlicerCache | undefined => slicerCaches(wb).find((c) => c.id === id)

/** The PivotTables a cache filters that exist, with their sheets. */
export function connectedPivots(wb: Workbook, c: Pick<SlicerCache, 'pivots'>): { sheet: Sheet; pivot: PivotDef }[] {
  const ids = c.pivots ? new Set(c.pivots) : null
  return ids ? wb.sheets.flatMap((sheet) => (sheet.props.pivots ?? []).filter((p) => ids.has(p.id)).map((pivot) => ({ sheet, pivot }))) : []
}
/** The table and column (its position in the table) a cache filters. */
export function slicedColumn(wb: Workbook, c: Pick<SlicerCache, 'table' | 'column'>): { sheet: Sheet; table: TableDef; index: number } | null {
  if (c.table === undefined) return null
  for (const sheet of wb.sheets) for (const table of sheet.props.tables) if (table.id === c.table) {
    const index = table.columns.findIndex((x) => x.id !== undefined && x.id === c.column)
    return index < 0 ? null : { sheet, table, index }
  }
  return null
}
/** Fields slicers and timelines filter in a PivotTable. */
export const slicedFields = (wb: Workbook, pivotId: string): string[] => slicerCaches(wb).flatMap((c) => (c.field !== undefined && c.pivots?.includes(pivotId) ? [c.field] : []))
/** Name of the field a cache filters, as it is now. */
export function slicerTitle(wb: Workbook, c: SlicerCache): string {
  const t = slicedColumn(wb, c)
  return t ? t.table.columns[t.index].name : c.field ?? ''
}

/** A slicer or timeline with one range of dates as filter: that range (whole days, both included). */
export function dateRange(f: PivotLabelFilter | undefined): { from?: number; to?: number } | null {
  if (!f?.date) return null
  const a = Math.floor(Number(f.value)), b = Math.floor(Number(f.value2))
  switch (f.op) {
    case 'between': return { from: Math.min(a, b), to: Math.max(a, b) }
    case 'equals': return { from: a, to: a }
    case 'greaterThanOrEqual': return { from: a }
    case 'greaterThan': return { from: a + 1 }
    case 'lessThanOrEqual': return { to: a }
    case 'lessThan': return { to: a - 1 }
    default: return null
  }
}

/** Can a timeline filter this field: dates only (blanks do not matter), and a column of the data itself. */
export function isDateField(source: PivotSource, field: string): boolean {
  const i = source.headers.findIndex((h) => sameName(h, field))
  if (i < 0 || !isDateFormat(source.formats?.[i])) return false
  let any = false
  for (const r of source.rows) { const v = r[i] ?? null; if (v === null || v === '') continue; if (typeof v !== 'number') return false; any = true }
  return any
}
/** Fields of a PivotTable a slicer (or timeline) can filter. */
export function sliceableFields(wb: Workbook, def: PivotDef): { name: string; date: boolean }[] {
  const source = readPivotSource(wb, def.source), calc = new Set((def.calcFields ?? []).map((c) => c.name.toLowerCase()))
  return pivotFieldNames(def, source).filter((n) => !calc.has(n.toLowerCase())).map((name) => ({ name, date: isDateField(source, name) }))
}

/** Sources read once for several slicers and PivotTables on the same data. */
class Sources {
  private readonly read = new Map<string, PivotSource>()
  constructor(private readonly wb: Workbook) {}
  of(def: PivotDef): PivotSource {
    const s = resolvePivotSource(this.wb, def.source), key = JSON.stringify([s.sheetId, s.range, s.broken])
    let hit = this.read.get(key)
    if (!hit) this.read.set(key, (hit = readPivotSource(this.wb, s)))
    return hit
  }
}

/** Items of `field` that rows are left for once every other filter of the report did its work. */
function itemsWithData(def: PivotDef, fields: PivotFields, field: string): Uint8Array {
  const masks: { codes: Int32Array; pass: Uint8Array }[] = [], add = (codes: Int32Array, pass: Uint8Array | null) => { if (pass?.includes(0)) masks.push({ codes, pass }) }
  for (const f of def.filters) if (!sameName(f.field, field)) { const d = fields.get(f.field); add(d.codes, selectedItems(d, f.selected)) }
  for (const f of [...def.rows, ...def.cols]) { const d = fields.get(f.field); add(d.codes, visibleItems(d, sameName(f.field, field) ? { labelFilter: f.labelFilter } : f)) }
  for (const f of def.offReport ?? []) for (const m of offReportMasks(def, fields, sameName(f.field, field) ? { ...f, hidden: undefined } : f)) add(m.data.codes, m.pass)
  const data = fields.get(field), out = new Uint8Array(data.items.length)
  rows: for (let r = 0; r < data.codes.length; r++) {
    for (const m of masks) if (!m.pass[m.codes[r]]) continue rows
    out[data.codes[r]] = 1
  }
  return out
}

const GONE = { filtered: false, items: [], off: 'This slicer is not connected to a PivotTable or table.' }

function pivotData(wb: Workbook, c: SlicerCache, sources: Sources): SlicerData {
  const list = connectedPivots(wb, c), field = c.field!, title = field
  if (!list.length) return { title, ...GONE, off: c.kind === 'timeline' ? 'This timeline is not connected to a PivotTable.' : 'This slicer is not connected to a PivotTable.' }
  let first: { def: PivotDef; fields: PivotFields } | undefined
  const withData = new Set<string>()
  let why = '', known = false
  for (const { pivot } of list) {
    try {
      const source = sources.of(pivot), fields = new PivotFields(pivot, source)
      const data = fields.get(field)
      first ??= { def: pivot, fields }
      if (c.kind !== 'slicer') continue
      itemsWithData(pivot, fields, field).forEach((v, i) => { if (v) withData.add(data.items[i].label.toLowerCase()) })
      known = true
    } catch (e) { why ||= e instanceof Error ? e.message : String(e) }
  }
  if (!first) return { title, ...GONE, off: why }
  const { def, fields } = first, data = fields.get(field), filter = fieldFilter(def, field, () => data.items.map((x) => x.label))
  if (c.kind === 'timeline') {
    const at = fieldIndex(fields.source, field)
    let lo = Infinity, hi = -Infinity
    for (const r of fields.source.rows) { const v = r[at]; if (typeof v === 'number') { if (v < lo) lo = v; if (v > hi) hi = v } }
    if (lo > hi) return { title, filtered: false, items: [], off: 'The field has no dates.' }
    const range = dateRange(filter.label)
    const line = { min: dateToSerial(serialToParts(lo).year, 1, 1), max: dateToSerial(serialToParts(hi).year, 12, 31) }
    return { title, items: [], filtered: !!filter.label || !!filter.hidden, line: range ? { ...line, from: range.from ?? line.min, to: range.to ?? line.max } : line, ...((filter.label && !range) || filter.hidden ? { other: true as const } : {}) }
  }
  const hidden = new Set((filter.hidden ?? []).map((x) => x.toLowerCase()))
  const old = c.showDeleted === false ? [] : deletedItems(c, def, data.items, data.format), all = old.length ? { ...data, items: [...data.items, ...old] } : data, live = data.items.length
  const items = orderedItems(all, { sort: c.descending ? 'desc' : 'asc' }, c.customLists !== false).filter((i) => all.items[i].calc === undefined)
    .map((i): SlicerItem => { const x = all.items[i], low = x.label.toLowerCase(), text = pivotItemText(x.value, data.format); return { label: x.label, text, on: i < live ? !hidden.has(low) && !hidden.has(text.toLowerCase()) : !filter.hidden, data: i < live && (!known || withData.has(low)) } })
  return { title, filtered: !!filter.hidden || !!filter.label, items: arrange(items, c), ...(filter.label ? { other: true as const } : {}) }
}

const arrange = (items: SlicerItem[], c: SlicerCache): SlicerItem[] =>
  c.noData === 'hide' ? items.filter((x) => x.data) : c.noData ? (c.noData === 'plain' ? items.map((x) => ({ ...x, data: true })) : items) : [...items.filter((x) => x.data), ...items.filter((x) => !x.data)]

/** Distinct texts of a table column with a value for each, in ascending order. */
export function columnItems(wb: Workbook, sheet: Sheet, table: TableDef, index: number): { text: string; shown: string; value: CellValue; date: boolean }[] {
  const col = table.range.start.col + index, seen = new Map<string, { text: string; shown: string; value: CellValue; date: boolean }>()
  for (let r = firstDataRow(table); r <= lastDataRow(table); r++) {
    const text = displayText(wb, sheet, r, col)
    if (!seen.has(text)) { const value = sheet.getValue(r, col); seen.set(text, { text, shown: region() === US ? text : displayText(wb, sheet, r, col, region()), value: text === '' ? null : value, date: isDateCell(wb, sheet, r, col, value) }) }
  }
  return [...seen.values()]
}
export const dayOf = (v: number): DateGroup => { const p = serialToParts(v); return { year: p.year, month: p.month, day: p.day, ...(p.hour || p.minute || p.second ? { hour: p.hour, minute: p.minute, second: p.second } : {}) } }

function tableData(wb: Workbook, c: SlicerCache): SlicerData {
  const at = slicedColumn(wb, c)
  if (!at) return { title: c.field ?? '', ...GONE, off: 'This slicer is not connected to a table.' }
  const { sheet, table, index } = at, col = table.range.start.col + index, af = tableAutoFilter(table), mine = af.columns[col]
  const { [col]: _own, ...others } = af.columns
  const gone = table.headerRow ? computeFilteredRows(wb, sheet, { ...af, columns: others }) : new Set<number>()
  const shown = new Set<string>()
  for (let r = firstDataRow(table); r <= lastDataRow(table); r++) if (!gone.has(r)) shown.add(displayText(wb, sheet, r, col))
  const own = table.headerRow && hasCriterion(mine), list = own && (mine.values || mine.dateGroups?.length) ? new Set((mine.values ?? []).map((v) => String(v ?? ''))) : null
  const items = columnItems(wb, sheet, table, index)
  const order = orderedItems({ name: '', items: items.map((x) => ({ value: x.value, key: '', label: x.text })), codes: new Int32Array(0), byLabel: new Map(), column: 0 }, { sort: c.descending ? 'desc' : 'asc' }, c.customLists !== false)
  const all = order.map((i): SlicerItem => {
    const x = items[i]
    return { label: x.text, text: x.text === '' ? '(blank)' : x.shown, on: !own || (!!list && (list.has(x.text) || (x.date && !!mine.dateGroups?.length && inDateGroup(x.value as number, mine.dateGroups)))), data: shown.has(x.text) }
  })
  return { title: table.columns[index].name, filtered: own, items: arrange(all, c), ...(own && !list ? { other: true as const } : {}), ...(table.headerRow ? {} : { off: 'The table has no header row. Switch it on to filter the table.' }) }
}

/** What the views of these caches show now, by cache. */
export function slicerData(wb: Workbook, ids: Iterable<string>): Record<string, SlicerData> {
  const out: Record<string, SlicerData> = {}, sources = new Sources(wb)
  for (const id of ids) {
    if (id in out) continue
    const c = slicerCache(wb, id)
    if (!c) { out[id] = { title: '', ...GONE }; continue }
    try { out[id] = c.table !== undefined ? tableData(wb, c) : pivotData(wb, c, sources) } catch (e) { out[id] = { title: slicerTitle(wb, c), filtered: false, items: [], off: e instanceof Error ? e.message : String(e) } }
  }
  return out
}

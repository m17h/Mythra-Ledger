/**
 * Validation of PivotTable definitions read from files (the Cellar xlsx metadata sidecar), which
 * may be hand-edited, truncated or written by another version. Invalid definitions are dropped
 * one by one instead of aborting the whole import.
 */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import { DATE_PERIODS } from './filters'
import { DATE_UNITS } from './groups'
import type { PivotAggregation, PivotAxisField, PivotCalcItem, PivotDateUnit, PivotDef, PivotFilterField, PivotGroupField, PivotLabelFilter, PivotLayout, PivotOptions, PivotReportMap, PivotShowAs, PivotStyleOptions, PivotValueField, PivotValueFilter } from './types'

const AGGS: PivotAggregation[] = ['sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdev', 'stdevp', 'var', 'varp']
const SHOW_AS: PivotShowAs[] = ['normal', 'percentOfGrandTotal', 'percentOfColumnTotal', 'percentOfRowTotal', 'percentOfParentRowTotal', 'percentOfParentColumnTotal',
  'percentOf', 'difference', 'percentDifference', 'percentOfParentTotal', 'runningTotal', 'percentRunningTotal', 'rankAscending', 'rankDescending', 'index']
const LAYOUTS: PivotLayout[] = ['compact', 'outline', 'tabular']
const COMPARE = ['equals', 'notEquals', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between', 'notBetween']
const TEXT_OPS = ['beginsWith', 'notBeginsWith', 'endsWith', 'notEndsWith', 'contains', 'notContains']

type Obj = Record<string, unknown>
const isObj = (v: unknown): v is Obj => !!v && typeof v === 'object' && !Array.isArray(v)
const isStr = (v: unknown): v is string => typeof v === 'string'
const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)
const isBool = (v: unknown): v is boolean => typeof v === 'boolean'
const strList = (v: unknown): string[] | undefined => (Array.isArray(v) && v.every(isStr) ? (v as string[]) : undefined)

function address(v: unknown): CellAddress | null {
  if (!isObj(v)) return null
  const { row, col } = v
  if (!Number.isInteger(row) || !Number.isInteger(col)) return null
  if ((row as number) < 0 || (row as number) >= MAX_ROWS || (col as number) < 0 || (col as number) >= MAX_COLS) return null
  return { row: row as number, col: col as number }
}

function range(v: unknown): RangeAddress | null {
  if (!isObj(v)) return null
  const start = address(v.start)
  const end = address(v.end)
  if (!start || !end || end.row < start.row || end.col < start.col) return null
  return { start, end }
}

/** Copy the properties of `v` that pass their check. */
function pick<T extends object>(v: unknown, checks: { [K in keyof T]?: (x: unknown) => boolean }): T {
  const out = {} as T
  if (isObj(v)) for (const k of Object.keys(checks) as (keyof T & string)[]) if (v[k] !== undefined && checks[k]!(v[k])) out[k] = v[k] as T[typeof k]
  return out
}

function labelFilter(v: unknown): PivotLabelFilter | undefined {
  if (!isObj(v) || !isStr(v.op)) return undefined
  if (v.op === 'period') return isStr(v.value) && v.value in DATE_PERIODS ? { op: 'period', value: v.value, date: true } : undefined
  const ok = (x: unknown) => isStr(x) || isNum(x)
  if (![...COMPARE, ...TEXT_OPS].includes(v.op) || !ok(v.value)) return undefined
  return { op: v.op as PivotLabelFilter['op'], value: v.value as string, ...(ok(v.value2) ? { value2: v.value2 as string } : {}), ...(v.date === true ? { date: true } : {}) }
}

function valueFilter(v: unknown): PivotValueFilter | undefined {
  if (!isObj(v) || !Number.isInteger(v.by) || !isNum(v.value)) return undefined
  if (v.op === 'top' || v.op === 'bottom') return v.unit === 'items' || v.unit === 'percent' || v.unit === 'sum' ? { op: v.op, by: v.by as number, value: v.value, unit: v.unit } : undefined
  return COMPARE.includes(v.op as string) ? ({ op: v.op, by: v.by, value: v.value, ...(isNum(v.value2) ? { value2: v.value2 } : {}) } as PivotValueFilter) : undefined
}

function group(v: unknown): PivotGroupField | null {
  if (!isObj(v) || !isStr(v.name) || !isStr(v.base) || !v.name || !v.base) return null
  const { name, base } = v
  if (v.by === 'items') {
    const groups = list(v.groups, (g) => (isObj(g) && isStr(g.name) && strList(g.items) ? { name: g.name, items: strList(g.items)! } : null))
    return groups ? { name, base, by: 'items', groups } : null
  }
  const limits = pick<{ start?: number; end?: number; step?: number }>(v, { start: isNum, end: isNum, step: (x) => isNum(x) && x > 0 })
  if (v.by === 'number') return limits.step ? { name, base, by: 'number', ...limits, step: limits.step } : null
  return DATE_UNITS.includes(v.by as PivotDateUnit) ? { name, base, by: v.by as PivotDateUnit, ...limits } : null
}

const OPTIONS: { [K in keyof Required<PivotOptions>]: (x: unknown) => boolean } = {
  emptyText: isStr, errorText: isStr, grandTotalCaption: isStr, rowCaption: isStr, colCaption: isStr, showHeaders: isBool, showButtons: isBool, autofit: isBool, keepFormat: isBool,
  indent: isNum, filterWrap: isNum, filtersOver: isBool, multipleFilters: isBool, refreshOnOpen: isBool, saveData: isBool, showDetails: isBool, mergeLabels: isBool, valuesRow: isBool, altTitle: isStr, altText: isStr
}
const STYLE: { [K in keyof Required<PivotStyleOptions>]: (x: unknown) => boolean } = { rowHeaders: isBool, colHeaders: isBool, rowStripes: isBool, colStripes: isBool }

/** The map of the written report; without a sound one the report shows no buttons until it is refreshed. */
function report(v: unknown): PivotReportMap | undefined {
  if (!isObj(v)) return undefined
  const ints = (x: unknown) => Array.isArray(x) && x.every((n) => Number.isInteger(n))
  const lines = (x: unknown) => isStr(x) && x.length % 3 === 0
  const ok = ['filterRows', 'filterCols', 'headerRows', 'labelCols'].every((k) => Number.isInteger(v[k])) && ['levelCols', 'rowLevels', 'colLevels'].every((k) => ints(v[k])) && lines(v.rows) && lines(v.cols) &&
    Array.isArray(v.filterCells) && v.filterCells.every((c) => ints(c) && (c as number[]).length === 3)
  return ok ? pick<PivotReportMap>(v, Object.fromEntries(['filterRows', 'filterCells', 'filterCols', 'headerRows', 'labelCols', 'levelCols', 'rows', 'cols', 'rowLevels', 'colLevels'].map((k) => [k, () => true]))) : undefined
}

function axis(v: unknown): PivotAxisField | null {
  if (!isObj(v) || !isStr(v.field) || !v.field) return null
  const out: PivotAxisField = { field: v.field }
  if (v.sort === 'asc' || v.sort === 'desc') out.sort = v.sort
  if (isObj(v.sortByValue) && Number.isInteger(v.sortByValue.value) && (v.sortByValue.order === 'asc' || v.sortByValue.order === 'desc')) out.sortByValue = { value: v.sortByValue.value as number, order: v.sortByValue.order, ...(strList(v.sortByValue.at) ? { at: strList(v.sortByValue.at) } : {}) }
  const hidden = strList(v.hidden)
  if (hidden) out.hidden = hidden
  if (typeof v.subtotals === 'boolean') out.subtotals = v.subtotals
  Object.assign(out, pick<PivotAxisField>(v, {
    name: isStr, order: (x) => !!strList(x), collapsed: (x) => !!strList(x), captions: (x) => isObj(x) && Object.values(x).every(isStr), subtotalFns: (x) => Array.isArray(x) && x.length > 0 && x.every((a) => AGGS.includes(a)),
    layout: (x) => LAYOUTS.includes(x as PivotLayout), subtotalAt: (x) => x === 'top' || x === 'bottom', showEmpty: isBool, blankRow: isBool, repeatLabels: isBool
  }))
  const lf = labelFilter(v.labelFilter), vf = valueFilter(v.valueFilter)
  if (lf) out.labelFilter = lf
  if (vf) out.valueFilter = vf
  return out
}

function value(v: unknown): PivotValueField | null {
  if (!isObj(v) || !isStr(v.field) || !v.field || !AGGS.includes(v.agg as PivotAggregation)) return null
  const out: PivotValueField = { field: v.field, agg: v.agg as PivotAggregation }
  if (isStr(v.name)) out.name = v.name
  if (SHOW_AS.includes(v.showAs as PivotShowAs)) out.showAs = v.showAs as PivotShowAs
  if (isStr(v.numberFormat)) out.numberFormat = v.numberFormat
  if (isStr(v.baseField)) out.baseField = v.baseField
  const base = v.baseItem
  if (isObj(base) && (base.rel === 'previous' || base.rel === 'next')) out.baseItem = { rel: base.rel }
  else if (isObj(base) && isStr(base.item)) out.baseItem = { item: base.item }
  return out
}

function filter(v: unknown): PivotFilterField | null {
  if (!isObj(v) || !isStr(v.field) || !v.field) return null
  const sel = strList(v.selected)
  return { field: v.field, ...(isStr(v.name) ? { name: v.name } : {}), ...(sel ? { selected: sel } : {}) }
}

function list<T>(v: unknown, f: (x: unknown) => T | null): T[] | null {
  if (v === undefined) return []
  if (!Array.isArray(v)) return null
  const out: T[] = []
  for (const x of v) {
    const y = f(x)
    if (!y) return null
    out.push(y)
  }
  return out
}

/**
 * A clean PivotDef, or null when `raw` is not a usable definition. `sheetIdFor` maps the saved
 * source sheet name to a sheet id (undefined = no such sheet: the source is marked broken).
 */
export function sanitizePivotDef(raw: unknown, sheetIdFor: (name: string) => string | undefined): PivotDef | null {
  if (!isObj(raw) || !isStr(raw.id) || !raw.id || !isStr(raw.name) || !raw.name) return null
  const src = raw.source
  if (!isObj(src) || !isStr(src.sheetId)) return null
  const srcRange = range(src.range)
  const location = address(raw.location)
  if (!srcRange || !location) return null
  const rows = list(raw.rows, axis)
  const cols = list(raw.cols, axis)
  const values = list(raw.values, value)
  const filters = list(raw.filters, filter)
  if (!rows || !cols || !values || !filters) return null
  const sheetId = sheetIdFor(src.sheetId)
  const def: PivotDef = {
    id: raw.id,
    name: raw.name,
    source: { sheetId: sheetId ?? '', range: srcRange, ...(isStr(src.table) ? { table: src.table } : {}), ...(isStr(src.name) ? { name: src.name } : {}), ...(strList(src.fields) ? { fields: strList(src.fields) } : {}), ...(sheetId && !src.broken ? {} : { broken: true }) },
    location,
    rows,
    cols,
    values,
    filters
  }
  if (LAYOUTS.includes(raw.layout as PivotLayout)) def.layout = raw.layout as PivotLayout
  if (raw.subtotals === 'top' || raw.subtotals === 'bottom' || raw.subtotals === 'none') def.subtotals = raw.subtotals
  for (const k of ['rowGrandTotals', 'colGrandTotals', 'autoRefresh'] as const) if (typeof raw[k] === 'boolean') def[k] = raw[k] as boolean
  Object.assign(def, pick<PivotDef>(raw, { style: isStr, valuesOn: (x) => x === 'rows' || x === 'cols', valuesAt: (x) => Number.isInteger(x), valuesLayout: (x) => LAYOUTS.includes(x as PivotLayout), readOnly: isStr }))
  if (isObj(raw.styleOptions)) def.styleOptions = pick<PivotStyleOptions>(raw.styleOptions, STYLE)
  if (isObj(raw.options)) def.options = pick<PivotOptions>(raw.options, OPTIONS)
  const named = (v: unknown) => (isObj(v) && isStr(v.name) && !!v.name && isStr(v.formula) ? { name: v.name, formula: v.formula } : null)
  const offReport = list(raw.offReport, axis), groups = list(raw.groups, group), calcFields = list(raw.calcFields, named)
  const calcItems = list(raw.calcItems, (v): PivotCalcItem | null => { const n = named(v); return n && isStr((v as Obj).field) ? { field: (v as Obj).field as string, ...n } : null })
  if (!offReport || !groups || !calcFields || !calcItems) return null
  if (offReport.length) def.offReport = offReport
  if (groups.length) def.groups = groups
  if (calcFields.length) def.calcFields = calcFields
  if (calcItems.length) def.calcItems = calcItems
  const map = report(raw.report)
  if (map) def.report = map
  const output = range(raw.output)
  if (output) def.output = output
  if (isObj(raw.cellIndex)) {
    const index: Record<string, [number, number]> = {}
    let ok = true
    for (const [k, v] of Object.entries(raw.cellIndex)) {
      if (!Array.isArray(v) || v.length !== 2 || !Number.isInteger(v[0]) || !Number.isInteger(v[1])) {
        ok = false
        break
      }
      index[k] = [v[0], v[1]]
    }
    if (ok) def.cellIndex = index
  }
  return def
}

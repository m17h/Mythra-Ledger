/**
 * Validation of PivotTable definitions read from files (the Cellar xlsx metadata sidecar), which
 * may be hand-edited, truncated or written by another version. Invalid definitions are dropped
 * one by one instead of aborting the whole import.
 */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import type { PivotAggregation, PivotAxisField, PivotDef, PivotFilterField, PivotShowAs, PivotValueField } from './types'

const AGGS: PivotAggregation[] = ['sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdev', 'stdevp', 'var', 'varp']
const SHOW_AS: PivotShowAs[] = ['normal', 'percentOfGrandTotal', 'percentOfColumnTotal', 'percentOfRowTotal', 'percentOfParentRowTotal', 'percentOfParentColumnTotal']

type Obj = Record<string, unknown>
const isObj = (v: unknown): v is Obj => !!v && typeof v === 'object' && !Array.isArray(v)
const isStr = (v: unknown): v is string => typeof v === 'string'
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

function axis(v: unknown): PivotAxisField | null {
  if (!isObj(v) || !isStr(v.field) || !v.field) return null
  const out: PivotAxisField = { field: v.field }
  if (v.sort === 'asc' || v.sort === 'desc') out.sort = v.sort
  if (isObj(v.sortByValue) && Number.isInteger(v.sortByValue.value) && (v.sortByValue.order === 'asc' || v.sortByValue.order === 'desc')) out.sortByValue = { value: v.sortByValue.value as number, order: v.sortByValue.order }
  const hidden = strList(v.hidden)
  if (hidden) out.hidden = hidden
  if (typeof v.subtotals === 'boolean') out.subtotals = v.subtotals
  return out
}

function value(v: unknown): PivotValueField | null {
  if (!isObj(v) || !isStr(v.field) || !v.field || !AGGS.includes(v.agg as PivotAggregation)) return null
  const out: PivotValueField = { field: v.field, agg: v.agg as PivotAggregation }
  if (isStr(v.name)) out.name = v.name
  if (SHOW_AS.includes(v.showAs as PivotShowAs)) out.showAs = v.showAs as PivotShowAs
  if (isStr(v.numberFormat)) out.numberFormat = v.numberFormat
  return out
}

function filter(v: unknown): PivotFilterField | null {
  if (!isObj(v) || !isStr(v.field) || !v.field) return null
  const sel = strList(v.selected)
  return sel ? { field: v.field, selected: sel } : { field: v.field }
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
    source: { sheetId: sheetId ?? '', range: srcRange, ...(sheetId && !src.broken ? {} : { broken: true }) },
    location,
    rows,
    cols,
    values,
    filters
  }
  if (raw.layout === 'compact' || raw.layout === 'tabular') def.layout = raw.layout
  if (raw.subtotals === 'top' || raw.subtotals === 'bottom' || raw.subtotals === 'none') def.subtotals = raw.subtotals
  for (const k of ['rowGrandTotals', 'colGrandTotals', 'autoRefresh'] as const) if (typeof raw[k] === 'boolean') def[k] = raw[k] as boolean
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

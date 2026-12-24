/** Finding things in a written report: the pivot at a cell, and GETPIVOTDATA's value cell. */
import { rangeContains, type RangeAddress } from '../model/address'
import type { CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { numberToText } from '../engine/values'
import { userRegion } from '../locale/region'
import { groupLabel } from './groups'
import { pivotCellKey, pivotItemKey, pivotItemLabel, pivotPathKey, valueFieldName } from './items'
import type { PivotAxisField, PivotDef } from './types'

/** Has the report the current look and rules, not those of files made by older versions? */
export const isModern = (def: Pick<PivotDef, 'style' | 'native'>) => def.style !== undefined || def.native !== undefined

/**
 * The cells a report covers: its body and, above it, the report filters. The two can differ in
 * width, and cells beside the narrower one belong to the sheet.
 */
export function pivotAreas(def: Pick<PivotDef, 'location' | 'output' | 'report'>): RangeAddress[] {
  const { location: at, output, report } = def
  if (!output) return []
  if (!report?.filterRows) return [output]
  const body = { start: { row: at.row + report.filterRows, col: at.col }, end: { row: output.end.row, col: at.col + report.labelCols + report.cols.length / 3 - 1 } }
  const filters = { start: at, end: { row: at.row + report.filterRows - 2, col: at.col + report.filterCols - 1 } }
  if (body.end.col < body.start.col) body.end.col = body.start.col
  return [body, filters]
}

/** The pivot whose report covers a cell (null when none). */
export function pivotAt(wb: Pick<Workbook, 'getSheet'>, sheetId: string, row: number, col: number): PivotDef | null {
  const s = wb.getSheet(sheetId)
  for (const p of s?.props.pivots ?? []) if (p.output && rangeContains(p.output, { row, col }) && pivotAreas(p).some((r) => rangeContains(r, { row, col }))) return p
  return null
}

const MONTH_KEYS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/** Typed keys an item argument of GETPIVOTDATA may stand for ("2024" also matches the number 2024). */
function candidateKeys(item: CellValue, unit?: string): string[] {
  const out = [pivotItemKey(item)]
  if (typeof item === 'string') {
    const t = item.trim()
    if (unit) out.push(pivotItemKey(groupLabel(t, unit, userRegion())))
    if (t !== '' && !isNaN(Number(t))) out.push('n:' + String(Number(t)))
    if (t.toLowerCase() === '(blank)') out.push('z')
    if (t.toUpperCase() === 'TRUE' || t.toUpperCase() === 'FALSE') out.push('b:' + (t.toUpperCase() === 'TRUE'))
  } else if (typeof item === 'number') {
    // Grouped items are texts: 2024, 3 (March), 2 (Qtr2).
    if (unit === 'months' && MONTH_KEYS[item - 1]) out.push('s:' + MONTH_KEYS[item - 1])
    else if (unit === 'quarters') out.push(`s:qtr${item}`)
    else if (unit) out.push('s:' + numberToText(item))
  }
  return out
}

/**
 * GETPIVOTDATA against the last refreshed report: returns the [row, col] offset (from the pivot's
 * location) of the requested value cell, or null (#REF!) when the field/item combination isn't
 * shown — hidden items, collapsed subtotals, unknown fields or filter items not selected.
 * Show Values As, filters and totals therefore match the report exactly.
 */
export function pivotLookup(def: PivotDef, dataField: string, pairs: [string, CellValue][]): [number, number] | null {
  const index = def.cellIndex
  if (!index) return null
  const want = dataField.trim().toLowerCase()
  let v = def.values.findIndex((x) => valueFieldName(x).trim().toLowerCase() === want)
  if (v < 0) v = def.values.findIndex((x) => x.field.toLowerCase() === want)
  if (v < 0) return null
  const rowItems: (CellValue | undefined)[] = def.rows.map(() => undefined)
  const colItems: (CellValue | undefined)[] = def.cols.map(() => undefined)
  const is = (x: PivotAxisField, f: string) => x.field.toLowerCase() === f || x.name?.toLowerCase() === f
  for (const [field, item] of pairs) {
    const f = field.trim().toLowerCase()
    const ri = def.rows.findIndex((x) => is(x, f))
    const ci = def.cols.findIndex((x) => is(x, f))
    if (ri >= 0) rowItems[ri] = item
    else if (ci >= 0) colItems[ci] = item
    else {
      // A report filter can be named only with its (single) selected item.
      const flt = def.filters.find((x) => x.field.toLowerCase() === f || x.name?.toLowerCase() === f)
      if (!flt || !flt.selected || flt.selected.length !== 1 || flt.selected[0].toLowerCase() !== pivotItemLabel(item).toLowerCase()) return null
    }
  }
  const unit = (field: string) => def.groups?.find((g) => g.name.toLowerCase() === field.toLowerCase())?.by
  // Items must name an outer-to-inner prefix of each axis (a subtotal or an item line).
  const prefix = (axis: PivotAxisField[], items: (CellValue | undefined)[]): string[][] | null => {
    const out: string[][] = []
    let ended = false
    for (let i = 0; i < items.length; i++) {
      const it = items[i]
      if (it === undefined) {
        ended = true
        continue
      }
      if (ended) return null
      const keys = candidateKeys(it, unit(axis[i].field))
      // A renamed item answers to its new name too.
      const text = pivotItemLabel(it).toLowerCase()
      for (const [own, caption] of Object.entries(axis[i].captions ?? {})) if (caption.toLowerCase() === text) keys.push(...candidateKeys(own))
      out.push(keys)
    }
    return out
  }
  const rp = prefix(def.rows, rowItems)
  const cp = prefix(def.cols, colItems)
  if (!rp || !cp) return null
  const combos = (parts: string[][]): string[] => parts.reduce<string[][]>((acc, opts) => acc.flatMap((a) => opts.map((o) => [...a, o])), [[]]).map(pivotPathKey)
  for (const rk of combos(rp)) {
    for (const ck of combos(cp)) {
      const hit = index[pivotCellKey(v, rk, ck)]
      if (hit) return hit
    }
  }
  return null
}

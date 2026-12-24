/** Where a pivot's data is: a range, a table or a defined name. */
import type { CellValue } from '../model/types'
import { parseSheetRange } from '../model/address'
import { findTable } from '../model/tables'
import type { Workbook } from '../model/workbook'
import type { PivotSource } from './fields'
import { PivotError } from './items'
import type { PivotDef } from './types'

type Source = PivotDef['source']

/** The source with the range its table or name covers now. */
export function resolvePivotSource(wb: Workbook, src: Source): Source {
  if (src.table !== undefined) {
    const hit = findTable(wb, src.table)
    if (!hit) return { ...src, broken: true }
    const { start, end } = hit.table.range
    return { sheetId: hit.sheet.id, range: { start, end: hit.table.totalsRow ? { row: end.row - 1, col: end.col } : end }, table: hit.table.id }
  }
  if (src.name !== undefined) {
    const up = src.name.toUpperCase()
    const name = wb.names.find((n) => n.name.toUpperCase() === up && !n.scopeSheetId) ?? wb.names.find((n) => n.name.toUpperCase() === up)
    const ref = name ? parseSheetRange(name.formula.replace(/^=/, '').trim()) : null
    const sheet = ref?.sheet ? wb.getSheetByName(ref.sheet) : undefined
    return ref && sheet ? { sheetId: sheet.id, range: ref.range, name: src.name } : { ...src, broken: true }
  }
  return src
}

/** Read a pivot source range: first row = field names (unique, non-blank), trailing blank rows dropped. `known`: names for blank ones. */
export function readPivotSource(wb: Workbook, source: Source, only?: 'headers', known?: string[]): PivotSource {
  const src = resolvePivotSource(wb, source)
  if (src.broken) {
    if (src.name !== undefined) throw new PivotError(`Reference isn’t valid: the name “${src.name}” does not stand for a range of cells. Use Change Data Source.`)
    throw new PivotError('Reference isn’t valid: the PivotTable’s source data was deleted. Use Change Data Source.')
  }
  const sheet = wb.getSheet(src.sheetId)
  if (!sheet) throw new PivotError('Reference isn’t valid: the source sheet no longer exists.')
  const used = sheet.usedRange()
  const r1 = src.range.start.row
  const c1 = src.range.start.col
  const c2 = Math.min(src.range.end.col, used ? used.end.col : c1)
  let r2 = Math.min(src.range.end.row, used ? used.end.row : r1)
  if (c2 < c1) throw new PivotError('Reference isn’t valid.')
  // A stock or place is an item by its name.
  const value = (r: number, c: number): CellValue => { const v = sheet.getValue(r, c); return v !== null && typeof v === 'object' && v.data ? v.data.text : v }
  // Whole-column sources stop at the last non-empty row.
  if (only) r2 = r1
  while (r2 > r1 && [...Array(c2 - c1 + 1).keys()].every((i) => { const v = value(r2, c1 + i); return v === null || v === '' })) r2--
  const headers: string[] = []
  const seen = new Map<string, number>()
  for (let c = c1; c <= c2; c++) {
    let h = value(r1, c)
    if (h === null || h === '') h = known?.[c - c1] || null
    if (h === null || h === '') throw new PivotError('The PivotTable field name is not valid. To create a PivotTable report, you must use data that is organized as a list with labeled columns.')
    let name = typeof h === 'object' ? h.code : String(h)
    const k = name.toLowerCase()
    const n = (seen.get(k) ?? 0) + 1
    seen.set(k, n)
    if (n > 1) name = `${name}${n}`
    headers.push(name)
  }
  const rows: CellValue[][] = []
  for (let r = r1 + 1; r <= r2; r++) {
    const row: CellValue[] = []
    for (let c = c1; c <= c2; c++) row.push(value(r, c))
    rows.push(row)
  }
  // The format of a field is that of its first filled cell.
  const formats = headers.map((_, i) => {
    const at = rows.findIndex((r) => r[i] !== null && r[i] !== '')
    const id = at < 0 ? 0 : sheet.styleIdAt(r1 + 1 + at, c1 + i)
    return id ? wb.styles.get(id).numberFormat : undefined
  })
  return { headers, rows, formats }
}

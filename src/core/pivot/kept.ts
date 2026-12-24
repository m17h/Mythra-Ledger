/**
 * What a PivotTable knew of its source at the last refresh. Excel saves that with every PivotTable
 * (its cache), so renaming or deleting a source column, the table or the whole sheet leaves a
 * PivotTable that only notices when it is refreshed. The app reads the source live instead; to
 * write the same cache it needs the old name of each column (`PivotDef.source.fields`) and the data
 * that is about to be deleted (`Workbook.pivotData`).
 */
import type { RangeAddress } from '../model/address'
import { formatRange } from '../model/address'
import type { Workbook } from '../model/workbook'
import { pivotFieldNames, sameName, type PivotSource } from './fields'
import { readPivotSource, resolvePivotSource } from './source'
import type { PivotDef } from './types'

export interface KeptPivotData {
  data: PivotSource
  /** What the file calls the source: attributes of <worksheetSource>. */
  source: Record<string, string>
}

/** Fields of a report that its source data does not have (any more). */
export function missingFields(def: PivotDef, source: PivotSource): string[] {
  const names = pivotFieldNames(def, source)
  return [...def.rows, ...def.cols, ...def.filters, ...def.values, ...(def.groups ?? []).map((g) => ({ field: g.base }))].map((f) => f.field).filter((f) => !names.some((n) => sameName(n, f)))
}

/** The source as it stands now, its renamed columns under the names the PivotTable knows them by. Null when it cannot be read. */
export function knownSource(wb: Workbook, def: PivotDef, only?: 'headers'): PivotSource | null {
  const { fields } = def.source
  let src = resolvePivotSource(wb, def.source)
  // A deleted name: the cells it stood for are still there.
  if (src.broken && def.source.name !== undefined && fields && wb.getSheet(def.source.sheetId)) src = { sheetId: def.source.sheetId, range: def.source.range }
  let now: PivotSource
  try { now = readPivotSource(wb, src, only, fields) } catch { return null }
  if (!fields) return now
  const has = (list: string[], name: string) => list.some((n) => sameName(n, name))
  return { ...now, headers: now.headers.map((h, i) => (fields[i] && !has(now.headers, fields[i]) && !has(fields, h) ? fields[i] : h)) }
}

/** What <worksheetSource> says about a source; null when it is gone. */
export function sourceNames(wb: Workbook, source: PivotDef['source']): Record<string, string> | null {
  const src = resolvePivotSource(wb, source)
  if (src.broken) return source.name !== undefined ? { name: source.name } : null
  if (src.table !== undefined) return { name: wb.sheets.flatMap((s) => s.props.tables).find((t) => t.id === src.table)!.name }
  if (src.name !== undefined) return { name: src.name }
  return { ref: formatRange(src.range), sheet: wb.getSheet(src.sheetId)!.name }
}

/** Keep the data of a source that is about to lose something its PivotTable uses. */
function keepData(wb: Workbook, def: PivotDef): void {
  const data = knownSource(wb, def), source = sourceNames(wb, def.source)
  if (data && source && !missingFields(def, data).length) wb.pivotData.set(def.id, { data, source })
}

const pivotsOf = (wb: Workbook) => wb.sheets.flatMap((s) => s.props.pivots ?? [])

/** Before a table or sheet with source data goes. */
export function keepPivotData(wb: Workbook, of: { sheetId?: string; table?: string }): void {
  for (const p of pivotsOf(wb)) {
    const src = resolvePivotSource(wb, p.source)
    if (!src.broken && (of.table !== undefined ? src.table === of.table : src.sheetId === of.sheetId)) keepData(wb, p)
  }
}

/** Before rows or columns are inserted or deleted (on the lines from..to only, when given). */
export function trackPivotColumns(wb: Workbook, sheetId: string, axis: 'row' | 'col', at: number, count: number, insert: boolean, on?: RangeAddress): void {
  for (const sheet of wb.sheets) {
    let changed = false
    const next = sheet.props.pivots?.map((p) => {
      const src = resolvePivotSource(wb, p.source)
      if (src.broken || src.sheetId !== sheetId) return p
      const { start, end } = src.range, x = axis === 'row' ? 'col' : 'row'
      if (on && (start[x] < on.start[x] || end[x] > on.end[x])) return p
      const i = at - start[axis]
      if (axis === 'row') {
        if (insert || at > start.row || at + count <= start.row) return p
        keepData(wb, p)
        // The first record is no header.
        const { fields: _gone, ...source } = p.source
        changed = true
        return { ...p, source }
      }
      const { fields } = p.source
      if (at > end.col || (insert ? i <= 0 : i + count <= 0)) return p
      if (!insert) {
        const now = knownSource(wb, p, 'headers')
        const left = now && { ...now, headers: now.headers.filter((_, k) => k < i || k >= i + count) }
        // Formulas of calculated fields name fields too.
        if (left && (p.calcFields?.length || missingFields(p, left).length)) keepData(wb, p)
      }
      if (!fields) return p
      changed = true
      const list = [...fields]
      if (insert) list.splice(i, 0, ...Array<string>(count).fill(''))
      else list.splice(Math.max(0, i), count + Math.min(0, i))
      return { ...p, source: { ...p.source, fields: list } }
    })
    if (changed) wb.setSheetProp(sheet.id, 'pivots', next)
  }
}

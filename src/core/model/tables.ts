/** Read-only helpers for tables (pure functions of the model; the commands are in commands/tables.ts). */
import { rangeContains, type RangeAddress } from './address'
import type { AutoFilter, SheetProps, TableDef } from './types'
import type { Sheet } from './sheet'
import type { Workbook } from './workbook'

export interface TableHit {
  sheet: Sheet
  table: TableDef
}

export const firstDataRow = (t: Pick<TableDef, 'range' | 'headerRow'>) => t.range.start.row + (t.headerRow ? 1 : 0)
/** Last data row; one before `firstDataRow` when the table holds no data row at all. */
export const lastDataRow = (t: Pick<TableDef, 'range' | 'totalsRow'>) => t.range.end.row - (t.totalsRow ? 1 : 0)

/** The data body (without header and totals rows); null when there is none. */
export function tableDataRange(t: TableDef): RangeAddress | null {
  const r1 = firstDataRow(t)
  const r2 = lastDataRow(t)
  return r2 < r1 ? null : { start: { row: r1, col: t.range.start.col }, end: { row: r2, col: t.range.end.col } }
}

export function tableAt(sheet: { props: Pick<SheetProps, 'tables'> } | undefined, row: number, col: number): TableDef | undefined {
  return sheet?.props.tables.find((t) => rangeContains(t.range, { row, col }))
}

export function findTable(wb: Workbook, nameOrId: string): TableHit | undefined {
  const up = nameOrId.toUpperCase()
  for (const sheet of wb.sheets) for (const table of sheet.props.tables) if (table.id === nameOrId || table.name.toUpperCase() === up) return { sheet, table }
  return undefined
}

export function columnIndex(t: TableDef, name: string): number {
  const low = name.toLowerCase()
  return t.columns.findIndex((c) => c.name.toLowerCase() === low)
}

/** Are filter buttons drawn in the table's header? */
export const showsFilterButtons = (t: TableDef) => t.headerRow && t.filterButton !== false

/** The table's filter as a sheet-level AutoFilter (absolute columns, totals row left out). */
export function tableAutoFilter(t: TableDef): AutoFilter {
  const c0 = t.range.start.col
  const range = { start: { ...t.range.start }, end: { row: Math.max(t.range.start.row, lastDataRow(t)), col: t.range.end.col } }
  const columns: AutoFilter['columns'] = {}
  for (const [k, v] of Object.entries(t.filter?.columns ?? {})) columns[Number(k) + c0] = v
  return { range, columns, ...(t.filter?.sort?.length ? { sort: t.filter.sort.map((s) => ({ ...s, col: s.col + c0 })) } : {}), ...(t.filter?.sortCaseSensitive ? { sortCaseSensitive: true } : {}) }
}

/** The reverse of `tableAutoFilter`: criteria to store in the table (undefined when there are none). */
export function toTableFilter(t: TableDef, af: Pick<AutoFilter, 'columns' | 'sort' | 'sortCaseSensitive'> | undefined): TableDef['filter'] {
  if (!af) return undefined
  const c0 = t.range.start.col
  const columns: AutoFilter['columns'] = {}
  for (const [k, v] of Object.entries(af.columns)) columns[Number(k) - c0] = v
  const sort = af.sort?.map((s) => ({ ...s, col: s.col - c0 }))
  if (!Object.keys(columns).length && !sort?.length) return undefined
  return { columns, ...(sort?.length ? { sort } : {}), ...(sort?.length && af.sortCaseSensitive ? { sortCaseSensitive: true } : {}) }
}

/** Every filter on a sheet, the sheet's own first. `table` is set for a table's filter. */
export function sheetFilters(props: Pick<SheetProps, 'autoFilter' | 'tables'>): { filter: AutoFilter; table?: TableDef }[] {
  const out: { filter: AutoFilter; table?: TableDef }[] = []
  if (props.autoFilter) out.push({ filter: props.autoFilter })
  for (const t of props.tables) if (t.headerRow && (t.filter || t.filterButton !== false)) out.push({ filter: tableAutoFilter(t), table: t })
  return out
}

/**
 * Is a HIDDEN row hidden by a filter (left out by SUBTOTAL 1-11) rather than by hand or by a collapsed
 * outline group? The sheet's filter claims every hidden row of its data; a table's filter only while
 * it has criteria.
 */
export function rowIsFiltered(props: Pick<SheetProps, 'autoFilter' | 'tables' | 'rowGroups' | 'advancedFilter'>, row: number): boolean {
  const adv = props.advancedFilter?.range
  if (adv && row > adv.start.row && row <= adv.end.row) return true
  const af = props.autoFilter
  if (af && row > af.range.start.row && row <= af.range.end.row && (Object.keys(af.columns).length || !props.rowGroups.some((g) => g.collapsed && row >= g.start && row <= g.end))) return true
  for (const t of props.tables) if (t.filter && t.headerRow && row > t.range.start.row && row <= lastDataRow(t) && Object.keys(t.filter.columns).length) return true
  return false
}

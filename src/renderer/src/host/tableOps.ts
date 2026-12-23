/**
 * Table, filter and list operations that need the whole sheet. Spread into DOC_OPS / DOC_QUERIES
 * (docOps.ts), so they run locally with the DocumentHost off and on the host with it on.
 */
import type { RangeAddress } from '@core/model/address'
import type { TableDef } from '@core/model/types'
import type { CellValue } from '@core/model/types'
import * as cmd from '@core/commands'
import { rangeContains } from '@core/model/address'
import { findTable, showsFilterButtons, tableAt, tableAutoFilter } from '@core/model/tables'
import { applyAutoFilter } from '@core/commands/filter'
import { dataRegionOf, guessHeader, type DocSelection, type OpContext, type OpResult } from './docOps'

const lastRange = (s: DocSelection) => s.ranges[s.ranges.length - 1]

/** The table commands act on: the one under the active cell. */
export const activeTableOf = (c: Pick<OpContext, 'sheet' | 'selection'>): TableDef | undefined => tableAt(c.sheet, c.selection.active.row, c.selection.active.col)

/** The table the whole selection lies in, if any: sorting and filtering then act on the table. */
function selectedTable(c: OpContext): TableDef | undefined {
  const t = activeTableOf(c)
  if (!t) return undefined
  const r = lastRange(c.selection)
  return rangeContains(t.range, r.start) && rangeContains(t.range, r.end) ? t : undefined
}

const hasCriteria = (t: TableDef | undefined) => Object.keys(t?.filter?.columns ?? {}).length > 0

/** Sort A to Z / Z to A on the table under the selection; null when there is none. */
export function sortTableOp(c: OpContext, descending: boolean): OpResult | null {
  const t = selectedTable(c)
  if (!t) return null
  sortTable(c, t, [{ col: c.selection.active.col, descending }], descending ? 'Sort Z to A' : 'Sort A to Z')
  return {}
}

export function sortTable({ wb, sheetId }: Pick<OpContext, 'wb' | 'sheetId'>, t: TableDef, keys: { col: number; descending?: boolean }[], label: string): void {
  const af = tableAutoFilter(t)
  wb.transact(label, () => {
    cmd.sortRange(wb, sheetId, af.range, keys, t.headerRow)
    if (t.headerRow) applyAutoFilter(wb, sheetId, { ...af, sort: keys }, label, t.id)
  })
}

/** Data > Filter with the active cell in a table: its filter buttons on or off. */
export function toggleTableFilterOp(c: OpContext): OpResult | null {
  const t = activeTableOf(c)
  if (!t) return null
  if (!t.headerRow) return { message: 'Turn on the header row of this table to filter it (Table Design > Header Row).' }
  cmd.setTableOptions(c.wb, t.id, { filterButton: !showsFilterButtons(t) }, { label: 'Filter' })
  return {}
}

/** Clear / Reapply: the active table's filter, else null so that the sheet's own filter is used. */
export function reapplyTableFilterOp(c: OpContext, clear: boolean): OpResult | null {
  const t = activeTableOf(c)
  if (!t || (!hasCriteria(t) && !t.filter?.sort?.length)) return t ? {} : null
  const af = tableAutoFilter(t)
  if (clear) applyAutoFilter(c.wb, c.sheetId, { ...af, columns: {} }, 'Clear filter', t.id)
  else applyAutoFilter(c.wb, c.sheetId, af, 'Reapply filter', t.id)
  return {}
}

export interface RemoveDuplicatesArg {
  /** Sheet columns to compare (default: all of the range). */
  columns?: number[]
  header?: boolean
}

export interface DuplicatesSetup {
  region: RangeAddress | null
  header: boolean
  /** Inside a table the header row is known. */
  table?: string
  headers: CellValue[]
}

export function duplicatesSetup(c: OpContext): DuplicatesSetup {
  const t = selectedTable(c)
  const region = t ? tableAutoFilter(t).range : dataRegionOf(c.sheet, c.selection)
  if (!region) return { region: null, header: false, headers: [] }
  return { region, header: t ? t.headerRow : guessHeader(c.wb, c.sheet, region), table: t?.name, headers: headerValues(c, region) }
}

function headerValues({ sheet }: Pick<OpContext, 'sheet'>, r: RangeAddress): CellValue[] {
  const out: CellValue[] = []
  for (let col = r.start.col; col <= Math.min(r.end.col, r.start.col + 999); col++) out.push(sheet.getValue(r.start.row, col))
  return out
}

/** The selected list as Data > Subtotal sees it. */
export interface SubtotalSetup {
  region: RangeAddress | null
  table?: string
  headers: string[]
  numeric: boolean[]
  hasSubtotals: boolean
}
export function subtotalSetup(c: OpContext): SubtotalSetup {
  const t = activeTableOf(c)
  const region = dataRegionOf(c.sheet, c.selection)
  if (t || !region || region.end.row <= region.start.row) return { region: null, table: t?.name, headers: [], numeric: [], hasSubtotals: false }
  return { region, ...cmd.subtotalSetup(c.wb, c.sheet, region) }
}

export interface CreateTableArg {
  range: RangeAddress
  headers: boolean
  styleName?: string
}

export const TABLE_OPS: Record<string, { run: (ctx: OpContext, arg: unknown) => OpResult | void }> = {
  createTable: { run: ({ wb, sheetId }, arg) => {
    const a = arg as CreateTableArg
    const id = cmd.createTable(wb, sheetId, a.range, { headers: a.headers, styleName: a.styleName })
    const { range } = findTable(wb, id)!.table
    return { selection: { active: range.start, ranges: [range] }, value: id }
  } },
  addSubtotals: { run: ({ wb, sheetId, selection }, arg) => {
    const a = arg as { range: RangeAddress; options: cmd.SubtotalOptions }
    const range = cmd.addSubtotals(wb, sheetId, a.range, a.options)
    return { selection: { active: selection.active, ranges: [range] } }
  } },
  removeSubtotals: { run: ({ wb, sheetId }, arg) => {
    const range = cmd.removeSubtotals(wb, sheetId, arg as RangeAddress)
    if (!range) return { message: 'There are no subtotals in this list.' }
    return { selection: { active: range.start, ranges: [range] } }
  } }
}

export const TABLE_QUERIES: Record<string, (ctx: OpContext, arg: unknown) => unknown> = {
  /** Create Table dialog defaults: the selection or the region around the active cell, and whether it has headers. */
  tableSetup: (c) => {
    const region = dataRegionOf(c.sheet, c.selection) ?? lastRange(c.selection)
    return { region, header: tableHasHeaders(c, region) }
  },
  duplicatesSetup,
  subtotalSetup
}

/** Excel ticks "My table has headers" when the first row is all text; one-row ranges are headers too. */
function tableHasHeaders({ wb, sheet }: OpContext, r: RangeAddress): boolean {
  if (guessHeader(wb, sheet, r)) return true
  if (r.end.row === r.start.row) return typeof sheet.getValue(r.start.row, r.start.col) === 'string'
  // All text: headers when the first row holds texts that do not come back below in their column.
  for (let c = r.start.col; c <= Math.min(r.end.col, r.start.col + 50); c++) {
    const v = sheet.getValue(r.start.row, c)
    if (typeof v !== 'string' || !v.trim()) return false
    for (let k = r.start.row + 1; k <= Math.min(r.end.row, r.start.row + 200); k++) if (sheet.getValue(k, c) === v) return false
  }
  return true
}

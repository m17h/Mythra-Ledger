/**
 * Formula auditing, Go To Special, sorting, filtering and names: operations that need the whole
 * document or its engine. Spread into DOC_OPS / DOC_QUERIES (docOps.ts), so they run locally with the
 * DocumentHost off and on the host with it on.
 */
import { rangesIntersect, type CellAddress, type RangeAddress } from '@core/model/address'
import { countText } from '@core/format'
import * as cmd from '@core/commands'
import { applyAutoFilter, filterByCell, filterChoices, filterMenuChoices, LookReader, sortKeyFromCell, type FilterChoices } from '@core/commands/filter'
import { findTable, tableAt, tableAutoFilter } from '@core/model/tables'
import type { AutoFilter, CellValue, ErrorCheck, IconRef } from '@core/model/types'
import { isFormulaHidden } from '@core/model/protection'
import type { Workbook } from '@core/model/workbook'
import { currentRegion } from '../grid/selection'
import { dataRegionOf, guessHeader, type OpContext, type OpResult } from './docOps'

export interface TraceItem {
  sheetId: string
  row: number
  col: number
  kind: 'precedents' | 'dependents' | 'error'
  levels: number
}

export interface ErrorDetails {
  row: number
  col: number
  check: ErrorCheck
  title: string
  message: string
  /** What the cell holds, as typed. */
  content: string
  fixes: { fix: cmd.ErrorFix; label: string }[]
}

export function errorDetails(wb: Workbook, sheetId: string, m: cmd.CellCheck): ErrorDetails {
  const sheet = wb.getSheet(sheetId)!
  const cell = sheet.getCell(m.row, m.col)
  return {
    ...m, title: cmd.checkTitle(sheet, m.row, m.col, m.check), message: cmd.checkInfo(m.check).message,
    content: isFormulaHidden(wb, sheet, m.row, m.col) ? '' : cmd.editText(cell, wb.styles.get(sheet.styleIdAt(m.row, m.col)).numberFormat, wb.links),
    fixes: cmd.errorFixes(wb, sheet, m.row, m.col, m.check)
  }
}

/** What the Sort dialog and the menus need to know about a list. */
export interface ListSetup {
  region: RangeAddress | null
  header: boolean
  headers: CellValue[]
  /** First cell of each row, for sorting left to right. */
  rowLabels: CellValue[]
  tableId?: string
  caseSensitive: boolean
  leftToRight: boolean
  /** The keys of the last sort of the same list. */
  keys: cmd.SortListArg['keys']
}

const sameRange = (a: RangeAddress, b: RangeAddress) => a.start.row === b.start.row && a.start.col === b.start.col && a.end.row === b.end.row && a.end.col === b.end.col

export function listSetup({ wb, sheet, selection }: OpContext): ListSetup {
  const table = tableAt(sheet, selection.active.row, selection.active.col)
  const af = table ? tableAutoFilter(table) : sheet.props.autoFilter
  const last = selection.ranges[selection.ranges.length - 1]
  const single = last.start.row === last.end.row && last.start.col === last.end.col
  const inFilter = !!af && single && rangesIntersect(af.range, last)
  const region = table || inFilter ? af!.range : dataRegionOf(sheet, selection)
  const none = { caseSensitive: false, leftToRight: false, keys: [] }
  if (!region) return { region: null, header: false, headers: [], rowLabels: [], ...none }
  const headers: CellValue[] = [], rowLabels: CellValue[] = []
  for (let c = region.start.col; c <= region.end.col; c++) headers.push(sheet.getValue(region.start.row, c))
  for (let r = region.start.row; r <= Math.min(region.end.row, region.start.row + 199); r++) rowLabels.push(sheet.getValue(r, region.start.col))
  const st = sheet.props.sortState
  const past = af?.sort?.length && sameRange(af.range, region) ? { keys: af.sort, caseSensitive: !!af.sortCaseSensitive, leftToRight: false }
    : st && sameRange(st.range, region) ? { keys: st.keys, caseSensitive: !!st.caseSensitive, leftToRight: !!st.leftToRight } : none
  return { region, header: table ? table.headerRow : inFilter || guessHeader(wb, sheet, region), headers, rowLabels, ...(table ? { tableId: table.id } : {}), ...past }
}

/** Colours and icons to sort a column (or, left to right, a row) by, over the data of a list. */
export function sortLooks({ wb, sheet }: Pick<OpContext, 'wb' | 'sheet'>, a: { range: RangeAddress; col: number; header: boolean; leftToRight?: boolean }): Pick<FilterChoices, 'fills' | 'fonts' | 'icons'> {
  if (!a.leftToRight) {
    // filterChoices leaves the first row out as the heading.
    const range = a.header ? a.range : { ...a.range, start: { ...a.range.start, row: a.range.start.row - 1 } }
    const { fills, fonts, icons } = filterChoices(wb, sheet, range, a.col)
    return { fills, fonts, icons }
  }
  const look = new LookReader(wb, sheet)
  const fills = new Set<string | null>(), fonts = new Set<string | null>()
  const icons = new Map<string, IconRef | null>()
  for (let c = a.range.start.col; c <= a.range.end.col; c++) {
    fills.add(look.fill(a.col, c) ?? null)
    fonts.add(look.font(a.col, c) ?? null)
    const icon = look.icon(a.col, c)
    icons.set(icon ? `${icon.set}:${icon.id}` : '', icon ?? null)
  }
  return { fills: [...fills], fonts: [...fonts], icons: [...icons.values()] }
}

export interface AdvancedSetup {
  list: RangeAddress | null
  /** What was used the last time on this sheet. */
  criteria?: RangeAddress
  unique: boolean
}

const filterOf = (c: OpContext, tableId?: string): AutoFilter | undefined => {
  const t = tableId ? findTable(c.wb, tableId)?.table : undefined
  return tableId ? t && tableAutoFilter(t) : c.sheet.props.autoFilter
}

/** Data > Clear / Reapply for an advanced filter; null when the sheet has none. */
export function advancedAgain({ wb, sheet, sheetId }: OpContext, clear: boolean): OpResult | null {
  const adv = sheet.props.advancedFilter
  if (!adv) return null
  if (clear) cmd.clearAdvancedFilter(wb, sheetId)
  else cmd.advancedFilter(wb, sheetId, { range: adv.range, unique: adv.unique, ...(adv.criteria ? { criteria: { range: adv.criteria } } : {}) }, { label: 'Reapply filter' })
  return {}
}

const count = (n: number, what: string) => `${countText(n)} ${what}${n === 1 ? '' : 's'}`

export const AUDIT_OPS: Record<string, { run: (ctx: OpContext, arg: unknown) => OpResult | void }> = {
  ignoreError: { run: ({ wb, sheetId }, arg) => {
    const a = arg as { ranges: RangeAddress[]; check: ErrorCheck }
    cmd.ignoreErrors(wb, sheetId, a.ranges, a.check)
  } },
  fixError: { run: ({ wb, sheetId }, arg) => {
    const a = arg as { ranges: RangeAddress[]; fix: cmd.ErrorFix }
    cmd.fixErrors(wb, sheetId, a.ranges, a.fix)
  } },
  resetIgnoredErrors: { run: ({ wb }) => cmd.resetIgnoredErrors(wb) },
  sortList: { run: ({ wb, sheetId }, arg) => cmd.sortList(wb, sheetId, arg as cmd.SortListArg) },
  /** Filter the active cell's column by its own value, colour or icon. */
  filterBySelected: { run: (c, arg) => {
    const { wb, sheet, sheetId, selection } = c
    const { row, col } = selection.active
    const table = tableAt(sheet, row, col)
    let af = table?.headerRow ? tableAutoFilter(table) : sheet.props.autoFilter
    if (!af || !rangesIntersect(af.range, { start: { row, col }, end: { row, col } })) {
      const region = currentRegion(sheet, selection.active)
      if (table || !region || region.end.row === region.start.row) return { message: 'Select a cell in a list with a heading row, then try again.' }
      af = { range: region, columns: {} }
    }
    if (row === af.range.start.row) return { message: 'Select a cell below the heading row, then try again.' }
    const filter = filterByCell(wb, sheet, row, col, arg as 'value' | 'cell' | 'font' | 'icon')
    if (!filter) return { message: 'This cell has no icon to filter by.' }
    applyAutoFilter(wb, sheetId, { ...af, columns: { ...af.columns, [col]: filter } }, 'Filter', table?.id)
  } },
  /** Put the active cell's colour or icon on top. */
  sortBySelected: { run: (c, arg) => {
    const { wb, sheet, sheetId, selection } = c
    const by = arg as 'cellColor' | 'fontColor' | 'icon'
    const s = listSetup(c)
    if (!s.region) return { message: 'Select a cell in the data you want to sort.' }
    const key = sortKeyFromCell(wb, sheet, selection.active.row, selection.active.col, by)
    if (!key) return { message: 'This cell has no icon to sort by.' }
    cmd.sortList(wb, sheetId, { range: s.region, header: s.header, keys: [key], tableId: s.tableId })
  } },
  advancedFilter: { run: ({ wb, sheetId }, arg) => {
    const r = cmd.advancedFilter(wb, sheetId, arg as cmd.AdvancedFilterArg)
    if (!r.output) return { value: r }
    return { value: r, activeSheetId: r.output.sheetId, selection: { active: r.output.range.start, ranges: [r.output.range] } }
  } },
  defineName: { run: ({ wb }, arg) => {
    const a = arg as { input: cmd.NameInput; replace?: { name: string; scopeSheetId?: string } }
    cmd.defineName(wb, a.input, a.replace)
  } },
  createNames: { run: ({ wb, sheetId }, arg) => {
    const a = arg as { range: RangeAddress; from: cmd.CreateNamesFrom }
    const made = cmd.createNamesFromSelection(wb, sheetId, a.range, a.from)
    return made.length ? { value: made } : { message: 'No labels were found that can be used as names.' }
  } },
  addWatches: { run: ({ wb, sheetId }, ranges) => cmd.addWatches(wb, sheetId, ranges as RangeAddress[]) }
}

export const AUDIT_QUERIES: Record<string, (ctx: OpContext, arg: unknown) => unknown> = {
  errorMarks: ({ wb, sheet }, arg) => {
    const a = arg as { sheetId: string; ranges: RangeAddress[]; rules: cmd.ErrorRules }
    return cmd.errorMarks(wb, wb.getSheet(a.sheetId) ?? sheet, a.ranges, a.rules)
  },
  errorDetails: ({ wb, sheetId }, m) => errorDetails(wb, sheetId, m as cmd.CellCheck),
  nextError: ({ wb, sheet, sheetId }, arg) => {
    const a = arg as { from: CellAddress | null; back?: boolean; rules: cmd.ErrorRules }
    const m = cmd.nextError(wb, sheet, a.from, a.rules, a.back)
    return m && errorDetails(wb, sheetId, m)
  },
  trace: ({ wb }, items) => (items as TraceItem[]).map((t) => (!wb.getSheet(t.sheetId) ? { arrows: [], levels: 0, more: false }
    : t.kind === 'error' ? { arrows: cmd.traceError(wb, t.sheetId, t), levels: 1, more: false }
      : cmd.traceArrows(wb, t.sheetId, t, t.kind, t.levels))),
  circular: ({ wb, sheetId }) => cmd.circularCells(wb, sheetId).slice(0, 50),
  evalStart: ({ wb, sheetId }, at) => cmd.evaluateStart(wb, sheetId, (at as CellAddress).row, (at as CellAddress).col),
  evalNext: ({ wb }, s) => cmd.evaluateNext(wb, s as cmd.EvalState),
  evalStepIn: ({ wb }, s) => cmd.evaluateStepIn(wb, s as cmd.EvalState),
  evalStepOut: ({ wb }, s) => cmd.evaluateStepOut(wb, s as cmd.EvalState),
  watchRows: ({ wb }) => cmd.watchRows(wb),
  goToSpecial: ({ wb, sheet, selection }, arg) => cmd.goToSpecial(wb, sheet, selection.active, selection.ranges, arg as cmd.GoToSpecialArg),
  listSetup,
  sortLooks: (c, arg) => sortLooks(c, arg as Parameters<typeof sortLooks>[1]),
  filterMenuChoices: (c, arg) => {
    const a = arg as { tableId?: string; col: number }
    const af = filterOf(c, a.tableId)
    return af ? filterMenuChoices(c.wb, c.sheet, af, a.col) : null
  },
  advancedSetup: (c): AdvancedSetup => {
    const adv = c.sheet.props.advancedFilter
    return adv ? { list: adv.range, criteria: adv.criteria, unique: !!adv.unique } : { list: listSetup(c).region, unique: false }
  },
  nameProblem: ({ wb }, arg) => {
    const a = arg as { name: string; scopeSheetId?: string }
    return cmd.nameProblem(wb, a.name, a.scopeSheetId)
  },
  nameEdges: ({ wb, sheetId }, range) => cmd.guessNameEdges(wb, sheetId, range as RangeAddress),
  namesFromSelection: ({ wb, sheetId }, arg) => {
    const a = arg as { range: RangeAddress; from: cmd.CreateNamesFrom }
    const r = cmd.namesFromSelection(wb, sheetId, a.range, a.from)
    return { count: r.names.length, existing: r.existing, label: count(r.names.length, 'name') }
  }
}

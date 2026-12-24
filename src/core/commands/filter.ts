/**
 * AutoFilter logic: which rows pass the per-column criteria. Pure TS (no DOM).
 */
import type { RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { AutoFilter, CellValue } from '../model/types'
import type { ChangeOrigin, Workbook } from '../model/workbook'
import { collapsedLines } from '../model/outline'
import { findTable, sheetFilters, tableAutoFilter, toTableFilter } from '../model/tables'
import { formatCellValue } from '../format'
import { region, US, type Region } from '../locale/region'
import { clearAdvancedFilter } from './advancedFilter'
import { columnNumbers, filterChoices, hasCriterion, iconMatches, inDateGroup, isDateCell, LookReader, refreshDynamic, sameColor, testDynamic, themedColor, type FilterChoices } from './filterCriteria'
import { assertPermitted, assertUnprotected, protectionOf } from '../model/protection'

export * from './filterCriteria'
export type { ColumnFilter } from '../model/types'

/** The text of a cell as filters and files name it: in the invariant form, whatever the region shows. */
export function displayText(wb: Workbook, sheet: Sheet, row: number, col: number, r: Region = US): string {
  const c = sheet.getCell(row, col)
  if (!c || c.value === null) return ''
  return formatCellValue(c.value, wb.styles.get(sheet.styleIdAt(row, col)).numberFormat, r).text
}

function num(v: CellValue): number | null {
  return typeof v === 'number' ? v : null
}

export const CUSTOM_OPS = [
  ['equals', 'equals'],
  ['notEqual', 'does not equal'],
  ['greaterThan', 'is greater than'],
  ['greaterThanOrEqual', 'is greater than or equal to'],
  ['lessThan', 'is less than'],
  ['lessThanOrEqual', 'is less than or equal to'],
  ['beginsWith', 'begins with'],
  ['endsWith', 'ends with'],
  ['contains', 'contains'],
  ['notContains', 'does not contain']
] as const

export function testCustom(op: string, criterion: string, value: CellValue, text: string): boolean {
  const n = num(value)
  const cn = criterion.trim() !== '' && !isNaN(Number(criterion)) ? Number(criterion) : null
  const t = text.toLowerCase()
  const c = criterion.toLowerCase()
  // "equals b*": wildcards as in Excel (~ escapes them)
  if ((op === 'equals' || op === 'notEqual') && /[*?~]/.test(c)) {
    const re = c.replace(/~([~*?])|([*?])|[\\^$.*+?()[\]{}|]/g, (m, lit: string | undefined, w: string | undefined) => (lit ? `\\${lit}` : w === '*' ? '[^]*' : w === '?' ? '[^]' : `\\${m}`))
    return new RegExp(`^${re}$`).test(t) === (op === 'equals')
  }
  switch (op) {
    case 'equals': return n !== null && cn !== null ? n === cn : t === c
    case 'notEqual': return n !== null && cn !== null ? n !== cn : t !== c
    case 'greaterThan': return n !== null && cn !== null ? n > cn : t > c
    case 'greaterThanOrEqual': return n !== null && cn !== null ? n >= cn : t >= c
    case 'lessThan': return n !== null && cn !== null ? n < cn : t < c
    case 'lessThanOrEqual': return n !== null && cn !== null ? n <= cn : t <= c
    case 'beginsWith': return t.startsWith(c)
    case 'endsWith': return t.endsWith(c)
    case 'contains': return t.includes(c)
    case 'notContains': return !t.includes(c)
    default: return true
  }
}

/** Rows (absolute) inside the filter body that are hidden by the criteria. */
export function computeFilteredRows(wb: Workbook, sheet: Sheet, given: AutoFilter): Set<number> {
  const af = refreshDynamic(sheet, given)
  const hidden = new Set<number>()
  const body = { start: af.range.start.row + 1, end: af.range.end.row }
  const cols = Object.entries(af.columns).filter(([, f]) => hasCriterion(f))
  if (!cols.length) return hidden
  // top10 thresholds
  const thresholds = new Map<number, number>()
  for (const [k, f] of cols) {
    if (!f.top10) continue
    const col = +k
    const nums = columnNumbers(sheet, af.range, col).sort((a, b) => a - b)
    const n = f.top10.percent ? Math.max(1, Math.floor((nums.length * f.top10.value) / 100)) : f.top10.value
    thresholds.set(col, f.top10.top ? nums[Math.max(0, nums.length - n)] : nums[Math.min(nums.length, n) - 1])
  }
  const lists = new Map(cols.filter(([, f]) => f.values).map(([k, f]) => [k, new Set(f.values!.map((v) => String(v ?? '')))]))
  const look = cols.some(([, f]) => f.color || f.icon) ? new LookReader(wb, sheet) : null
  const needText = new Set(cols.filter(([, f]) => f.values || f.custom?.length).map(([k]) => k))
  for (let r = body.start; r <= body.end; r++) {
    for (const [k, f] of cols) {
      const col = +k
      const value = sheet.getValue(r, col)
      const text = needText.has(k) ? displayText(wb, sheet, r, col) : ''
      // What a text begins with or contains is meant as it is shown.
      const shown = text && f.custom && region() !== US ? displayText(wb, sheet, r, col, region()) : text
      let ok = true
      if (f.values || f.dateGroups?.length) {
        ok = (!!f.values && lists.get(k)!.has(text)) || (!!f.dateGroups?.length && isDateCell(wb, sheet, r, col, value) && inDateGroup(value, f.dateGroups))
      }
      if (ok && f.color) ok = sameColor(f.color.by === 'cell' ? look!.fill(r, col) : look!.font(r, col), wb.color(f.color.color))
      if (ok && f.icon) ok = iconMatches(look!.icon(r, col), f.icon)
      if (ok && f.dynamic) ok = testDynamic(f.dynamic, value)
      if (ok && f.custom && f.custom.length) {
        const or = f.custom.some((c) => c.operator.startsWith('or:'))
        const results = f.custom.map((c) => testCustom(c.operator.replace(/^or:/, ''), c.value, value, /with|contain/i.test(c.operator) ? shown : text))
        ok = or ? results.some(Boolean) : results.every(Boolean)
      }
      if (ok && f.top10) {
        const th = thresholds.get(col)
        ok = typeof value === 'number' && th !== undefined && (f.top10.top ? value >= th : value <= th)
      }
      if (!ok) {
        hidden.add(r)
        break
      }
    }
  }
  return hidden
}

/** Distinct display values in a filter column (for the checklist), sorted. */
export function distinctValues(wb: Workbook, sheet: Sheet, range: RangeAddress, col: number): { text: string; count: number; numeric: boolean; sortKey: number | string }[] {
  const m = new Map<string, { text: string; count: number; numeric: boolean; sortKey: number | string }>()
  for (let r = range.start.row + 1; r <= Math.min(range.end.row, range.start.row + 200000); r++) {
    const text = displayText(wb, sheet, r, col)
    const v = sheet.getValue(r, col)
    const e = m.get(text)
    if (e) e.count++
    else m.set(text, { text, count: 1, numeric: typeof v === 'number', sortKey: typeof v === 'number' ? v : text.toLowerCase() })
  }
  return [...m.values()].sort((a, b) => {
    if (a.text === '') return 1
    if (b.text === '') return -1
    if (a.numeric && b.numeric) return (a.sortKey as number) - (b.sortKey as number)
    if (a.numeric !== b.numeric) return a.numeric ? -1 : 1
    return String(a.sortKey).localeCompare(String(b.sortKey))
  })
}

/** The filter menu of column `col`: only rows the other columns' criteria leave visible, as in Excel. */
export function filterMenuChoices(wb: Workbook, sheet: Sheet, af: AutoFilter, col: number): FilterChoices {
  const others = Object.fromEntries(Object.entries(af.columns).filter(([k]) => +k !== col))
  return filterChoices(wb, sheet, af.range, col, computeFilteredRows(wb, sheet, { ...af, columns: others }))
}

/** Rows of `scope` hidden by any filter of the sheet (its own and its tables'), optionally with one filter replaced. */
export function filteredRowsIn(wb: Workbook, sheet: Sheet, from: number, to: number, replaced?: { table?: string; filter: AutoFilter | undefined }): Set<number> {
  const out = new Set<number>()
  const add = (af: AutoFilter) => {
    if (af.range.start.row > to || af.range.end.row < from) return
    for (const r of computeFilteredRows(wb, sheet, af)) if (r >= from && r <= to) out.add(r)
  }
  for (const f of sheetFilters(sheet.props)) if (!replaced || f.table?.id !== replaced.table) add(f.filter)
  if (replaced?.filter) add(replaced.filter)
  // Rows an advanced filter hid stay hidden until it is cleared.
  const adv = sheet.props.advancedFilter?.range
  if (adv && replaced?.table) for (let r = Math.max(from, adv.start.row + 1); r <= Math.min(to, adv.end.row); r++) if (sheet.hiddenRows.has(r)) out.add(r)
  return out
}

/**
 * Apply (or update) an AutoFilter: stores the criteria and hides/unhides rows, as one undo step. The
 * sheet's own filter, or the filter of table `tableId` (whose range is always the table's). A row stays
 * hidden while another filter or a collapsed outline group hides it.
 */
export function applyAutoFilter(wb: Workbook, sheetId: string, af: AutoFilter | undefined, label = 'Filter', tableId?: string, origin?: ChangeOrigin): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(label, () => {
    const table = tableId === undefined ? undefined : findTable(wb, tableId)?.table
    if (tableId !== undefined && !table) throw new Error('That table no longer exists.')
    // The sheet has one filter: its AutoFilter takes the place of an advanced one.
    if (!table && af && sheet.props.advancedFilter) clearAdvancedFilter(wb, sheetId, { label, origin })
    const prev = table ? tableAutoFilter(table) : sheet.props.autoFilter
    // On a protected sheet an existing filter can be used, not added or taken away.
    if (wb.guards && protectionOf(sheet)) {
      assertPermitted(wb, sheetId, 'allowAutoFilter')
      if (!prev || !af) assertUnprotected(wb, sheetId)
    }
    const col = (k: string) => { const r = (af ?? prev)!.range; return { start: { row: r.start.row, col: Number(k) }, end: { row: r.end.row, col: Number(k) } } }
    if (af) af = { ...af, columns: Object.fromEntries(Object.entries(af.columns).map(([k, f]) => [k, f.color ? { ...f, color: { ...f.color, ...(f.color.color ? { color: themedColor(wb, sheet, col(k), f.color.by, f.color.color) } : {}) } } : f])) }
    const wanted = table ? { ...prev!, columns: af?.columns ?? {}, sort: af?.sort, sortCaseSensitive: af?.sortCaseSensitive } : af
    const next = wanted && refreshDynamic(sheet, wanted)
    const scope = next?.range ?? prev?.range
    wb.unguarded(() => {
    if (scope) {
      const start = scope.start.row + 1
      const end = Math.max(scope.end.row, prev?.range.end.row ?? 0)
      const hide = filteredRowsIn(wb, sheet, start, end, { table: table?.id, filter: next })
      const collapsed = collapsedLines(sheet.props.rowGroups)
      for (let r = start; r <= end; r++) {
        const want = hide.has(r) || collapsed(r)
        if (sheet.hiddenRows.has(r) !== want) wb.setRowHidden(sheetId, r, want)
      }
    }
    if (!table) return wb.setSheetProp(sheetId, 'autoFilter', next)
    const filter = toTableFilter(table, next)
    wb.setSheetProp(sheetId, 'tables', sheet.props.tables.map((t) => {
      if (t.id !== table.id) return t
      const out = { ...t }
      if (filter) out.filter = filter
      else delete out.filter
      return out
    }))
    })
  }, origin)
}

/** Extend a filter range downwards to include contiguous data below (Excel re-detects on reapply). */
export function detectFilterRange(sheet: Sheet, range: RangeAddress): RangeAddress {
  let end = range.end.row
  const hasData = (r: number) => {
    for (let c = range.start.col; c <= range.end.col; c++) {
      const v = sheet.getCell(r, c)
      if (v && (v.formula !== undefined || (v.value !== null && v.value !== ''))) return true
    }
    return false
  }
  while (end < 1_048_575 && hasData(end + 1)) end++
  return { start: range.start, end: { row: end, col: range.end.col } }
}

/** Sorting rows or columns by values, displayed colours, icons and custom lists. */
import { cellKey, MAX_ROWS, rangesIntersect, rangeSize, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import { isError, type CellData, type CellValue, type SortKey } from '../model/types'
import { toCellData, type Workbook } from '../model/workbook'
import { findTable, tableAutoFilter, toTableFilter } from '../model/tables'
import { partOfArrayAt, rangeInside } from './arrays'
import { assertNoPivots } from './pivotGuard'
import { applyAutoFilter } from './filter'
import { sortCellObjects } from './cellObjects'
import { iconMatches, LookReader, sameColor, themedKeys } from './filterCriteria'
import { clearRange, collectKeyed, type CmdOpts } from './index'
import { assertPermitted, assertUnlocked } from '../model/protection'

const isBlank = (v: CellValue) => v === null || v === ''

export interface SortOptions extends CmdOpts {
  caseSensitive?: boolean
  /** Sort columns by the values of a row; the `col` of the keys is then a row index. */
  leftToRight?: boolean
  /** Hidden lines (by a filter, a group or by hand) keep their place, as in Excel. */
  keepHidden?: boolean
}

/**
 * Like Excel, a sort may not split or move a legacy (CSE) array: one only partly inside the sorted
 * block `body` is refused, and so is one inside it whose rows the sort would move (`perm[i]`: the
 * body row landing at body row i). Checked before anything changes.
 */
export function assertSortKeepsArrays(sheet: Sheet, body: RangeAddress, perm: ArrayLike<number>, axis: 'row' | 'col' = 'row'): void {
  const top = body.start[axis]
  for (const ar of sheet.arrayRanges()) {
    if (!rangesIntersect(ar, body)) continue
    let moves = !rangeInside(ar, body)
    for (let r = ar.start[axis]; !moves && r <= ar.end[axis]; r++) moves = perm[r - top] !== r - top
    if (moves) throw partOfArrayAt(sheet, ar)
  }
}

/** Same order as `a.localeCompare(b, undefined, { sensitivity: 'base', numeric: false })`, much faster. */
let sortCollator: Intl.Collator | null = null
let caseCollator: Intl.Collator | null = null

/** The custom lists of Excel's Sort dialog. */
export const CUSTOM_LISTS = [
  'Sun, Mon, Tue, Wed, Thu, Fri, Sat',
  'Sunday, Monday, Tuesday, Wednesday, Thursday, Friday, Saturday',
  'Jan, Feb, Mar, Apr, May, Jun, Jul, Aug, Sep, Oct, Nov, Dec',
  'January, February, March, April, May, June, July, August, September, October, November, December'
] as const
const listItems = (list: string) => list.split(',').map((x) => x.trim()).filter(Boolean)

interface KeyColumn {
  /** 0 number, 1 text, 2 logical, 3 error, 4 blank (always last). */
  rank: Uint8Array
  num: Float64Array
  desc: boolean
}

/** Comparable values of one key over the lines of `body`. */
function keyColumn(wb: Workbook, sheet: Sheet, body: RangeAddress, axis: 'row' | 'col', k: SortKey, n: number, caseSensitive: boolean, look: () => LookReader): KeyColumn {
  const top = body.start[axis]
  const cross = axis === 'row' ? 'col' : 'row'
  const rank = new Uint8Array(n)
  const num = new Float64Array(n)
  const out: KeyColumn = { rank, num, desc: !!k.descending }
  const inBody = k.col >= body.start[cross] && k.col <= body.end[cross]
  if (k.by && k.by !== 'value') {
    const l = look()
    for (let i = 0; inBody && i < n; i++) {
      const r = axis === 'row' ? top + i : k.col
      const c = axis === 'row' ? k.col : top + i
      const hit = k.by === 'icon' ? iconMatches(l.icon(r, c), k.icon ?? { set: '' }) : sameColor(k.by === 'cellColor' ? l.fill(r, c) : l.font(r, c), wb.color(k.color))
      num[i] = hit ? 0 : 1
    }
    return out
  }
  const str: string[] = new Array(n)
  for (let i = 0; i < n; i++) {
    const v = !inBody ? null : axis === 'row' ? sheet.getValue(top + i, k.col) : sheet.getValue(k.col, top + i)
    if (isBlank(v)) rank[i] = 4
    else if (typeof v === 'number') num[i] = v
    else if (typeof v === 'string') (rank[i] = 1), (str[i] = v)
    else if (isError(v) && v.data) (rank[i] = 1), (str[i] = v.data.text)
    else if (typeof v === 'boolean') (rank[i] = 2), (num[i] = Number(v))
    else rank[i] = 3
  }
  // Rank the distinct strings once with the collator; lines then compare integers.
  const collate = caseSensitive
    ? (caseCollator ??= new Intl.Collator(undefined, { sensitivity: 'variant', caseFirst: 'lower', numeric: false })).compare
    : (sortCollator ??= new Intl.Collator(undefined, { sensitivity: 'base', numeric: false })).compare
  const distinct = new Map<string, number>()
  for (let i = 0; i < n; i++) if (rank[i] === 1 && !distinct.has(str[i])) distinct.set(str[i], 0)
  if (distinct.size) {
    const uniq = [...distinct.keys()].sort(collate)
    let r = 0
    for (let u = 0; u < uniq.length; u++) {
      if (u > 0 && collate(uniq[u - 1], uniq[u]) !== 0) r = u
      distinct.set(uniq[u], r)
    }
    for (let i = 0; i < n; i++) if (rank[i] === 1) num[i] = distinct.get(str[i])!
  }
  if (k.customList) {
    // Listed values first, in list order; the rest follow in the usual order.
    const fold = (s: string) => (caseSensitive ? s : s.toLowerCase())
    const at = new Map(listItems(k.customList).map((x, i) => [fold(x), i] as const))
    for (let i = 0; i < n; i++) {
      if (rank[i] === 4 || rank[i] === 3) continue
      const v = axis === 'row' ? sheet.getValue(top + i, k.col) : sheet.getValue(k.col, top + i)
      const pos = at.get(fold(String(v)))
      if (pos !== undefined) (rank[i] = 0), (num[i] = pos)
      else rank[i] += 5
    }
  }
  return out
}

/** The new order of the lines of `body` (`perm[i]`: the line landing at i). Stable; blanks go last. */
export function sortOrder(wb: Workbook, sheet: Sheet, body: RangeAddress, keys: SortKey[], opts: SortOptions = {}): Int32Array {
  const axis = opts.leftToRight ? 'col' : 'row'
  const n = body.end[axis] - body.start[axis] + 1
  let reader: LookReader | null = null
  const cols = keys.map((k) => keyColumn(wb, sheet, body, axis, k, n, !!opts.caseSensitive, () => (reader ??= new LookReader(wb, sheet))))
  const hidden = axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols
  const order: number[] = []
  for (let i = 0; i < n; i++) if (!opts.keepHidden || !hidden.size || !hidden.has(body.start[axis] + i)) order.push(i)
  const slots = order.length === n ? null : order.slice()
  order.sort((x, y) => {
    for (const k of cols) {
      const ra = k.rank[x], rb = k.rank[y]
      if (ra === 4 || rb === 4) {
        if (ra === rb) continue
        return ra === 4 ? 1 : -1
      }
      let cmp = ra - rb
      if (cmp === 0 && ra !== 3 && ra !== 8) cmp = k.num[x] - k.num[y]
      if (cmp !== 0) return k.desc ? -cmp : cmp
    }
    return x - y
  })
  if (!slots) return Int32Array.from(order)
  const perm = Int32Array.from({ length: n }, (_, i) => i)
  slots.forEach((at, i) => (perm[at] = order[i]))
  return perm
}

/**
 * Sort the rows of `range` by the given keys (absolute column indices). Stable.
 * Sorts an index array over typed key columns, then permutes the block's cells in one undoable op
 * (Workbook.permuteRows): data moves, while references elsewhere keep pointing at positions.
 * `leftToRight` sorts the columns by rows instead (a header is then the first column).
 */
export function sortRange(wb: Workbook, sheetId: string, range: RangeAddress, keys: SortKey[], hasHeader = false, opts?: SortOptions): void {
  const sheet = wb.getSheet(sheetId)!
  const axis = opts?.leftToRight ? 'col' : 'row'
  const body: RangeAddress = hasHeader ? { start: { ...range.start, [axis]: range.start[axis] + 1 }, end: range.end } : range
  if (body.end[axis] <= body.start[axis]) return
  assertNoPivots(sheet, body)
  // Sorting a protected sheet takes the permission and unlocked cells, as in Excel.
  assertPermitted(wb, sheetId, 'allowSort')
  assertUnlocked(wb, sheetId, body)
  const top = body.start[axis]
  const n = body.end[axis] - top + 1
  const perm = sortOrder(wb, sheet, body, keys, opts)
  assertSortKeepsArrays(sheet, body, perm, axis)
  const engine = wb.engine
  const notes = collectKeyed(sheet, body), guarded = wb.guards
  const destOf = new Map<number, number>()
  for (let i = 0; i < n; i++) destOf.set(top + perm[i], top + i)
  wb.transact(opts?.label ?? 'Sort', () => wb.unguarded(() => {
    // Comments and hyperlinks move with their lines.
    if (notes.length) {
      clearRange(wb, sheetId, body, 'comments')
      clearRange(wb, sheetId, body, 'hyperlinks')
      for (const nt of notes) {
        const row = axis === 'row' ? destOf.get(nt.row)! : nt.row
        const col = axis === 'col' ? destOf.get(nt.col)! : nt.col
        if (nt.comment) wb.setComment(sheetId, row, col, nt.comment)
        if (nt.link) wb.setHyperlink(sheetId, row, col, nt.link)
      }
    }
    sortCellObjects(wb, sheetId, body, axis, destOf, guarded)
    if (axis === 'col') return permuteCols(wb, sheet, body, perm)
    // the engine may render moved formula-group members from their template (no re-tokenizing)
    const own = engine?.sortTranslator?.(sheetId, top, body.start.col, body.end.col, perm)
    wb.permuteRows(sheetId, top, body.start.col, body.end.col, perm,
      own ?? (engine ? (f, from, to, col) => engine.translateFormula(f, { row: from, col }, { row: to, col }) : undefined))
  }), opts?.origin ?? 'user')
}

/** Move whole columns of a block: cell by cell, as wide blocks are rare. */
function permuteCols(wb: Workbook, sheet: Sheet, body: RangeAddress, perm: Int32Array): void {
  const left = body.start.col
  const used = sheet.usedRange()
  const last = Math.min(body.end.row, used?.end.row ?? -1, MAX_ROWS - 1)
  for (let r = body.start.row; r <= last; r++) {
    const row: (CellData | undefined)[] = Array.from(perm, (from, i) => {
      const c = sheet.cells.peek(cellKey(r, left + from))
      if (!c || c.spillParent) return undefined
      const d = toCellData(c)
      if (d.formula !== undefined && wb.engine && from !== i) d.formula = wb.engine.translateFormula(d.formula, { row: r, col: left + from }, { row: r, col: left + i })
      return d
    })
    row.forEach((d, i) => { if (perm[i] !== i) wb.setCell(sheet.id, r, left + i, d) })
  }
}

export interface SortListArg {
  range: RangeAddress
  header: boolean
  keys: SortKey[]
  caseSensitive?: boolean
  leftToRight?: boolean
  /** The range belongs to this table's filter. */
  tableId?: string
}

/**
 * Data > Sort as the user runs it: hidden rows stay put, and the sort is remembered where Excel
 * keeps it (the filter's or the table's sort state, else the sheet's). One undo step.
 */
export function sortList(wb: Workbook, sheetId: string, a: SortListArg, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const label = opts?.label ?? 'Sort'
  if (!a.keys.length) throw new Error('Choose at least one column to sort by.')
  if (rangeSize(a.range).rows < 1) return
  a = { ...a, keys: themedKeys(wb, sheet, a.range, a.keys, a.leftToRight) }
  wb.transact(label, () => {
    sortRange(wb, sheetId, a.range, a.keys, a.header, { ...opts, label, caseSensitive: a.caseSensitive, leftToRight: a.leftToRight, keepHidden: true })
    const table = a.tableId === undefined ? undefined : findTable(wb, a.tableId)?.table
    const cs = a.caseSensitive ? { sortCaseSensitive: true } : {}
    // Remembering the sort is part of it.
    wb.unguarded(() => {
    if (table) {
      if (!table.headerRow) {
        const filter = toTableFilter(table, { columns: {}, sort: a.keys, ...cs })
        wb.setSheetProp(sheetId, 'tables', wb.getSheet(sheetId)!.props.tables.map((t) => (t.id === table.id ? { ...t, filter } : t)))
      } else {
        const { sortCaseSensitive: _cs, ...af } = tableAutoFilter(table)
        applyAutoFilter(wb, sheetId, { ...af, sort: a.keys, ...cs }, label, table.id, opts?.origin)
      }
      return
    }
    const af = sheet.props.autoFilter
    const same = af && af.range.start.row === a.range.start.row && af.range.start.col === a.range.start.col && af.range.end.col === a.range.end.col && af.range.end.row === a.range.end.row
    if (same && a.header && !a.leftToRight) {
      const { sortCaseSensitive: _cs, ...rest } = af
      wb.setSheetProp(sheetId, 'autoFilter', { ...rest, sort: a.keys, ...cs })
      if (sheet.props.sortState) wb.setSheetProp(sheetId, 'sortState', undefined)
    } else wb.setSheetProp(sheetId, 'sortState', { range: a.range, keys: a.keys, ...(a.caseSensitive ? { caseSensitive: true } : {}), ...(a.leftToRight ? { leftToRight: true } : {}) })
    })
  }, opts?.origin ?? 'user')
}

/**
 * Data > Advanced: filter a list by a criteria range (rows are OR, cells of a row are AND, computed
 * criteria are formulas under a heading the list does not have), in place or copied elsewhere,
 * optionally without duplicate rows. The matching rules follow Excel (checked with the installed one).
 */
import { MAX_COLS, MAX_ROWS, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import { isError, type CellValue } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { assertWholeArrays } from './arrays'
import { collapsedLines } from '../model/outline'
import { applyAutoFilter } from './filter'
import { userRegion } from '../locale/region'
import { parseInput } from './input'
import { clearRange, type CmdOpts } from './index'

export interface AdvancedFilterArg {
  /** The list, headings in its first row. */
  range: RangeAddress
  /** Headings with conditions below; without it every row matches. */
  criteria?: { sheetId?: string; range: RangeAddress }
  /** Copy the matches here instead of hiding the other rows. */
  copyTo?: { sheetId?: string; range: RangeAddress }
  unique?: boolean
}

export interface AdvancedFilterResult {
  /** Rows that match, and rows in the list. */
  found: number
  total: number
  /** What was written, headings included. */
  output?: { sheetId: string; range: RangeAddress }
}

type Test = (value: CellValue) => boolean

const wildcard = (pattern: string, open: boolean): RegExp => {
  const body = pattern.replace(/~([~*?])|([*?])|[\\^$.*+?()[\]{}|]/g, (m, lit: string | undefined, w: string | undefined) => (lit ? `\\${lit}` : w === '*' ? '[^]*' : w === '?' ? '[^]' : `\\${m}`))
  return new RegExp(`^${body}${open ? '' : '$'}`, 'i')
}

/** The condition a criteria cell states about a cell of its column; null when it states none. */
export function criterionTest(c: CellValue): Test | null {
  if (c === null || c === '') return null
  if (typeof c === 'number') return (v) => v === c || (typeof v === 'string' && v.trim() !== '' && Number(v) === c)
  if (typeof c === 'boolean') return (v) => v === c
  if (typeof c === 'object') return (v) => isError(v) && v.code === c.code
  const m = /^(<=|>=|<>|=|<|>)([^]*)$/.exec(c)
  const op = m?.[1]
  const text = m ? m[2] : c
  if (op && text === '') return op === '=' ? (v) => v === null : op === '<>' ? (v) => v !== null && v !== '' : () => false
  const parsed = parseInput(text, undefined, userRegion())
  const operand = parsed.formula === undefined ? parsed.value : text
  if (operand === null) return () => false
  if (typeof operand !== 'string') {
    if (!op || op === '=') return criterionTest(operand)
    if (op === '<>') {
      const same = criterionTest(operand)!
      return (v) => !same(v)
    }
    if (typeof operand !== 'number') return () => false
    return (v) => typeof v === 'number' && (op === '<' ? v < operand : op === '>' ? v > operand : op === '<=' ? v <= operand : v >= operand)
  }
  if (!op || op === '=' || op === '<>') {
    const re = wildcard(operand, !op)
    return op === '<>' ? (v) => !(typeof v === 'string' && re.test(v)) : (v) => typeof v === 'string' && re.test(v)
  }
  const cmp = (v: CellValue) => (typeof v === 'string' && v !== '' ? v.localeCompare(operand, undefined, { sensitivity: 'base' }) : null)
  return (v) => {
    const x = cmp(v)
    return x !== null && (op === '<' ? x < 0 : op === '>' ? x > 0 : op === '<=' ? x <= 0 : x >= 0)
  }
}

const headingKey = (v: CellValue) => (v === null ? '' : typeof v === 'object' ? v.code : String(v)).trim().toLowerCase()

/** The rows (absolute) of the list that match. */
export function advancedMatches(wb: Workbook, sheet: Sheet, arg: AdvancedFilterArg): number[] {
  const { range } = arg
  const first = range.start.row + 1
  const last = Math.min(range.end.row, sheet.usedRange()?.end.row ?? range.start.row)
  /** One entry per criteria row: the conditions that all have to hold. */
  const groups: ((row: number) => boolean)[][] = []
  if (arg.criteria) {
    const cs = arg.criteria.sheetId ? wb.getSheet(arg.criteria.sheetId) : sheet
    if (!cs) throw new Error('The sheet of the criteria range no longer exists.')
    const cr = arg.criteria.range
    const columns = new Map<string, number>()
    for (let c = range.end.col; c >= range.start.col; c--) columns.set(headingKey(sheet.getValue(range.start.row, c)), c)
    for (let r = cr.start.row + 1; r <= cr.end.row; r++) {
      const tests: ((row: number) => boolean)[] = []
      for (let c = cr.start.col; c <= cr.end.col; c++) {
        const cell = cs.cells.peek(r * MAX_COLS + c)
        if (!cell || (cell.value === null && cell.formula === undefined)) continue
        const key = headingKey(cs.getValue(cr.start.row, c))
        const col = key ? columns.get(key) : undefined
        if (col !== undefined) {
          const test = criterionTest(cell.value)
          if (test) tests.push((row) => test(sheet.getValue(row, col)))
        } else tests.push(computed(wb, cs, cell.formula, { row: r, col: c }, first))
      }
      groups.push(tests)
    }
  }
  const out: number[] = []
  const seen = new Set<string>()
  const cols = arg.unique ? outputColumns(wb, sheet, arg) : []
  for (let r = first; r <= last; r++) {
    if (groups.length && !groups.some((g) => g.every((t) => t(r)))) continue
    if (arg.unique) {
      const key = JSON.stringify(cols.map((c) => { const v = sheet.getValue(r, c); return typeof v === 'string' ? v.toLowerCase() : v }))
      if (seen.has(key)) continue
      seen.add(key)
    }
    out.push(r)
  }
  return out
}

/** A computed criterion is written for the first row of the list and follows the rows down. */
function computed(wb: Workbook, sheet: Sheet, formula: string | undefined, at: CellAddress, firstRow: number): (row: number) => boolean {
  const engine = wb.engine
  if (formula === undefined || !engine) return () => false
  return (row) => {
    const f = row === firstRow ? formula : engine.translateFormula(formula, { row: firstRow, col: at.col }, { row, col: at.col })
    let v = engine.evaluate(f, sheet.id, at)
    if (Array.isArray(v)) v = v[0]?.[0] ?? null
    return v === true || (typeof v === 'number' && v !== 0)
  }
}

const EXTRACT_ERROR = 'The extract range has a missing or invalid field name.'

/** The list's columns that are copied: all, or the ones whose headings stand in the target's first row. */
function outputColumns(wb: Workbook, sheet: Sheet, arg: AdvancedFilterArg): number[] {
  const all = Array.from({ length: arg.range.end.col - arg.range.start.col + 1 }, (_, i) => arg.range.start.col + i)
  if (!arg.copyTo) return all
  const to = arg.copyTo.sheetId ? wb.getSheet(arg.copyTo.sheetId) : sheet
  if (!to) throw new Error('The sheet to copy to no longer exists.')
  const t = arg.copyTo.range
  const given: string[] = []
  for (let c = t.start.col; c <= Math.min(t.end.col, t.start.col + 1000); c++) given.push(headingKey(to.getValue(t.start.row, c)))
  if (given.every((h) => !h)) return all
  return given.map((h) => {
    const col = h ? all.find((c) => headingKey(sheet.getValue(arg.range.start.row, c)) === h) : undefined
    if (col === undefined) throw new Error(EXTRACT_ERROR)
    return col
  })
}

/** Run an advanced filter as one undo step. */
export function advancedFilter(wb: Workbook, sheetId: string, arg: AdvancedFilterArg, opts?: CmdOpts): AdvancedFilterResult {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  if (arg.range.end.row <= arg.range.start.row) throw new Error('The list needs a row of headings and at least one row of data.')
  const total = Math.max(0, Math.min(arg.range.end.row, sheet.usedRange()?.end.row ?? 0) - arg.range.start.row)
  const label = opts?.label ?? 'Advanced filter'
  const origin = opts?.origin ?? 'user'
  const rows = advancedMatches(wb, sheet, arg)
  if (!arg.copyTo) {
    wb.transact(label, () => {
      if (sheet.props.autoFilter) applyAutoFilter(wb, sheetId, undefined, label, undefined, origin)
      clearAdvancedFilter(wb, sheetId, { label, origin })
      const keep = new Set(rows)
      const collapsed = collapsedLines(sheet.props.rowGroups)
      const last = Math.min(arg.range.end.row, sheet.usedRange()?.end.row ?? 0)
      for (let r = arg.range.start.row + 1; r <= last; r++) {
        const want = !keep.has(r) || collapsed(r)
        if (sheet.hiddenRows.has(r) !== want) wb.setRowHidden(sheetId, r, want)
      }
      const own = arg.criteria && (arg.criteria.sheetId ?? sheetId) === sheetId ? arg.criteria.range : undefined
      wb.setSheetProp(sheetId, 'advancedFilter', { range: arg.range, ...(own ? { criteria: own } : {}), ...(arg.unique ? { unique: true } : {}) })
    }, origin)
    return { found: rows.length, total }
  }
  const to = arg.copyTo.sheetId ? wb.getSheet(arg.copyTo.sheetId)! : sheet
  const cols = outputColumns(wb, sheet, arg)
  const { row: top, col: left } = arg.copyTo.range.start
  if (top + rows.length >= MAX_ROWS || left + cols.length > MAX_COLS) throw new Error('The result does not fit on the sheet there.')
  const area: RangeAddress = { start: { row: top, col: left }, end: { row: top + rows.length, col: left + cols.length - 1 } }
  const column: RangeAddress = { start: area.start, end: { row: MAX_ROWS - 1, col: area.end.col } }
  if (to === sheet && rangesIntersect(column, arg.range) && area.end.row >= arg.range.start.row) throw new Error('The place to copy to overlaps the list. Choose cells beside or below it.')
  if (to === sheet && rangesIntersect(column, arg.range)) throw new Error('The list lies below the place to copy to and would be cleared. Choose cells beside or below it.')
  // Take the rows before anything is cleared: the criteria or the target may touch them.
  const copied = [arg.range.start.row, ...rows].map((r) => cols.map((c) => ({ value: sheet.getValue(r, c), styleId: sheet.styleIdAt(r, c) })))
  const used = to.usedRange()
  const below: RangeAddress = { start: { row: top + 1, col: left }, end: { row: Math.max(used?.end.row ?? 0, area.end.row), col: area.end.col } }
  assertWholeArrays(to, below)
  wb.transact(label, () => {
    // As in Excel everything below the headings makes room for the result.
    if (below.end.row >= below.start.row) clearRange(wb, to.id, below, 'contents', { origin })
    copied.forEach((line, i) => line.forEach((c, j) => {
      const styleId = wb.ownStyleId(to, top + i, left + j, c.styleId) || undefined
      wb.setCell(to.id, top + i, left + j, c.value === null && !styleId ? undefined : { value: c.value, ...(styleId ? { styleId } : {}) })
    }))
  }, origin)
  return { found: rows.length, total, output: { sheetId: to.id, range: area } }
}

/** Data > Clear: show the rows an in-place advanced filter hid. False when there is none. */
export function clearAdvancedFilter(wb: Workbook, sheetId: string, opts?: CmdOpts): boolean {
  const sheet = wb.getSheet(sheetId)
  const adv = sheet?.props.advancedFilter
  if (!sheet || !adv) return false
  wb.transact(opts?.label ?? 'Clear filter', () => {
    const collapsed = collapsedLines(sheet.props.rowGroups)
    for (const r of [...sheet.hiddenRows]) if (r > adv.range.start.row && r <= adv.range.end.row && !collapsed(r)) wb.setRowHidden(sheetId, r, false)
    wb.setSheetProp(sheetId, 'advancedFilter', undefined)
  }, opts?.origin ?? 'user')
  return true
}

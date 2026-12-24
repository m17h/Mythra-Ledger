/**
 * Find & Replace. OWNED BY: UI agent (additive command module).
 */
import { MAX_COLS, type CellAddress, type RangeAddress } from '../model/address'
import type { Cell } from '../model/types'
import type { Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import { invariantInput } from '../locale/formulaText'
import { editText, setCellInput, type CmdOpts } from './index'
import { assertCellEditable } from './arrays'
import { isFormulaHidden } from '../model/protection'
import { cellRuns, runsAfterEdits, setCellRich } from './richText'

export interface FindOptions {
  within: 'sheet' | 'workbook'
  /** Sheet searched when within === 'sheet' (and the starting sheet for workbook). */
  sheetId: string
  matchCase?: boolean
  entireCell?: boolean
  lookIn?: 'formulas' | 'values'
  searchBy?: 'rows' | 'columns'
  /** Restrict to these ranges on `sheetId` (e.g. a multi-cell selection). */
  ranges?: RangeAddress[]
}

export interface FindMatch {
  sheetId: string
  row: number
  col: number
  /** The text that was searched (display value or formula). */
  text: string
}

function cellText(wb: Workbook, sheetId: string, cell: Cell, lookIn: 'formulas' | 'values'): string {
  // Match text constants without the "'" prefix editText adds to number-like text (Excel matches '007 as 007).
  if (lookIn === 'formulas') return cell.formula === undefined && typeof cell.value === 'string' ? cell.value : editText(cell, undefined, wb.links)
  const sheet = wb.getSheet(sheetId)
  const fmt = sheet ? wb.styles.get(cell.styleId).numberFormat : undefined
  return formatCellValue(cell.value, fmt).text
}

function escapeRe(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

/** Build a matcher; supports Excel wildcards * and ? (~ escapes). */
export function makeMatcher(query: string, matchCase = false, entireCell = false): RegExp {
  let src = ''
  for (let i = 0; i < query.length; i++) {
    const ch = query[i]
    if (ch === '~' && i + 1 < query.length) src += escapeRe(query[++i])
    else if (ch === '*') src += '.*'
    else if (ch === '?') src += '.'
    else src += escapeRe(ch)
  }
  return new RegExp(entireCell ? `^${src}$` : src, matchCase ? 'g' : 'gi')
}

function inRanges(ranges: RangeAddress[] | undefined, row: number, col: number): boolean {
  if (!ranges || !ranges.length) return true
  return ranges.some((r) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col)
}

/** All matches in search order. */
export function findAll(wb: Workbook, query: string, opts: FindOptions): FindMatch[] {
  if (!query) return []
  const re = makeMatcher(query, opts.matchCase, opts.entireCell)
  const lookIn = opts.lookIn ?? 'formulas'
  const startIdx = Math.max(0, wb.sheetIndex(opts.sheetId))
  const order = opts.within === 'sheet' ? [wb.sheets[startIdx]] : [...wb.sheets.slice(startIdx), ...wb.sheets.slice(0, startIdx)]
  const out: FindMatch[] = []
  for (const sheet of order) {
    if (!sheet) continue
    const restrict = sheet.id === opts.sheetId && opts.within === 'sheet' ? opts.ranges : undefined
    const hits: FindMatch[] = []
    for (const [key, cell] of sheet.cells) {
      const row = Math.floor(key / MAX_COLS)
      const col = key % MAX_COLS
      if (!inRanges(restrict, row, col)) continue
      if (lookIn === 'formulas' && cell.formula !== undefined && isFormulaHidden(wb, sheet, row, col)) continue
      const text = cellText(wb, sheet.id, cell, lookIn)
      if (!text) continue
      re.lastIndex = 0
      if (re.test(text)) hits.push({ sheetId: sheet.id, row, col, text })
    }
    hits.sort((a, b) => (opts.searchBy === 'columns' ? a.col - b.col || a.row - b.row : a.row - b.row || a.col - b.col))
    for (const h of hits) out.push(h)
  }
  return out
}

/** Next match after `from` (wrapping). */
export function findNext(wb: Workbook, query: string, opts: FindOptions, from: CellAddress & { sheetId: string }, backwards = false): FindMatch | null {
  const all = findAll(wb, query, opts)
  if (!all.length) return null
  const sheetOrder = (id: string) => {
    const i = wb.sheetIndex(id)
    const s = Math.max(0, wb.sheetIndex(opts.sheetId))
    return (i - s + wb.sheets.length) % wb.sheets.length
  }
  const cmp = (m: FindMatch) => {
    const so = sheetOrder(m.sheetId) - sheetOrder(from.sheetId)
    if (so) return so
    return opts.searchBy === 'columns' ? m.col - from.col || m.row - from.row : m.row - from.row || m.col - from.col
  }
  if (backwards) {
    for (let i = all.length - 1; i >= 0; i--) if (cmp(all[i]) < 0) return all[i]
    return all[all.length - 1]
  }
  return all.find((m) => cmp(m) > 0) ?? all[0]
}

/** Replace in one cell's edit text; returns null when nothing matched. */
export function replaceInText(text: string, query: string, replacement: string, matchCase = false, entireCell = false, edits?: { start: number; end: number; inserted: number }[]): string | null {
  const re = makeMatcher(query, matchCase, entireCell)
  if (!re.test(text)) return null
  re.lastIndex = 0
  // A pattern such as "*" also matches the empty string at the end; Excel replaces the cell once.
  return text.replace(re, (m: string, offset: number) => {
    if (m === '' && offset > 0) return ''
    edits?.push({ start: offset, end: offset + m.length, inserted: replacement.length })
    return replacement
  })
}

/** Replace a single matched cell. Returns true when it changed. */
export function replaceOne(wb: Workbook, m: FindMatch, query: string, replacement: string, opts: FindOptions, cmdOpts?: CmdOpts): boolean {
  const cell = wb.getSheet(m.sheetId)?.getCell(m.row, m.col)
  if (!cell) return false
  const forcedText = cell.formula === undefined && typeof cell.value === 'string' && editText(cell, undefined, wb.links).startsWith("'")
  const source = cell.formula === undefined && typeof cell.value === 'string' ? cell.value : editText(cell, undefined, wb.links)
  const runs = cellRuns(wb, m.sheetId, m.row, m.col), edits: Parameters<typeof runsAfterEdits>[2] = []
  const next = replaceInText(source, query, replacement, opts.matchCase, opts.entireCell, edits)
  if (next === null) return false
  // Text that looked like a number/date stays text after replacing (keeps its apostrophe prefix).
  // Replacing everything with nothing empties the cell ("'" alone would be an empty-text cell).
  const typed = forcedText && next !== '' ? "'" + next : invariantInput(next), o = { label: 'Replace', ...cmdOpts }
  // The new words look like the ones they replace.
  if (runs && next) {
    const after = runsAfterEdits(runs, source.length, edits)
    setCellRich(wb, m.sheetId, m.row, m.col, typed, typed === next ? after : after.map((r) => ({ ...r, at: r.at && r.at + 1 })), o)
  } else setCellInput(wb, m.sheetId, m.row, m.col, typed, o)
  return true
}

/** Replace everywhere (one undo step). Returns the number of cells changed. */
export function replaceAll(wb: Workbook, query: string, replacement: string, opts: FindOptions, cmdOpts?: CmdOpts): number {
  // Replace always operates on formulas/constants (Excel: Look in = Formulas for replace).
  const matches = findAll(wb, query, { ...opts, lookIn: 'formulas' })
  // part of a legacy array is refused (Excel), before anything changes
  for (const m of matches) {
    const sheet = wb.getSheet(m.sheetId)
    if (sheet) assertCellEditable(sheet, m.row, m.col)
  }
  let n = 0
  wb.transact(
    cmdOpts?.label ?? 'Replace All',
    () => {
      for (const m of matches) if (replaceOne(wb, m, query, replacement, opts)) n++
    },
    cmdOpts?.origin ?? 'user'
  )
  return n
}

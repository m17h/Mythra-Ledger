/**
 * Background error checking (Excel's green triangles): finding, ignoring and fixing. The rules follow
 * what the installed Excel reports for the same cells. Pure; the commands are one undo step each.
 */
import { MAX_COLS, MAX_ROWS, cellKey, rangeContains, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import { isError, type Cell, type CellData, type ErrorCheck, type IgnoredError } from '../model/types'
import { toCellData, type Workbook } from '../model/workbook'
import { firstDataRow, lastDataRow, tableAt } from '../model/tables'
import { colLetters, tokenize, type RefInfo } from '../engine/tokenizer'
import { getEngine } from '../engine'
import { userRegion } from '../locale/region'
import { parseInput } from './input'
import { isDateFormat } from './fill'
import { setIgnoredErrors } from './sheetState'
import { formatRange, setCellInput, type CmdOpts } from './index'

export type ErrorRules = Partial<Record<ErrorCheck, boolean>>

export interface CheckInfo {
  /** Title of the indicator's menu and of the Error Checking dialog. */
  title: string
  /** The explanation in the dialog. */
  message: string
  /** The switch in Options. */
  rule: string
}

/** The checks we run, in the order one cell reports them. (listDataValidation is kept in files only.) */
export const ERROR_CHECKS: readonly (readonly [Exclude<ErrorCheck, 'listDataValidation'>, CheckInfo])[] = [
  ['evalError', { title: 'Error in Value', message: 'The formula in this cell results in an error.', rule: 'Cells containing formulas that result in an error' }],
  ['calculatedColumn', { title: 'Inconsistent Calculated Column Formula', message: 'The cell inside a calculated column holds something other than the formula of the column.', rule: 'Inconsistent calculated column formula in tables' }],
  ['twoDigitTextYear', { title: 'Text Date with 2-Digit Year', message: 'The cell contains a date stored as text whose year has only 2 digits.', rule: 'Cells containing years represented as 2 digits' }],
  ['numberStoredAsText', { title: 'Number Stored as Text', message: 'The number in this cell is formatted as text or preceded by an apostrophe.', rule: 'Numbers formatted as text or preceded by an apostrophe' }],
  ['formula', { title: 'Inconsistent Formula', message: 'The formula in this cell differs from the formulas in this area of the spreadsheet.', rule: 'Formulas inconsistent with other formulas in the region' }],
  ['formulaRange', { title: 'Formula Omits Adjacent Cells', message: 'The formula in this cell refers to a range that has additional numbers adjacent to it.', rule: 'Formulas which omit cells in a region' }],
  ['unlockedFormula', { title: 'Unprotected Formula', message: 'This cell contains a formula and is not locked to protect it from being changed.', rule: 'Unlocked cells containing formulas' }],
  ['emptyCellReference', { title: 'Formula Refers to Empty Cells', message: 'The formula in this cell refers to cells that are currently empty.', rule: 'Formulas referring to empty cells' }]
]
const INFO = new Map(ERROR_CHECKS)
export const checkInfo = (c: ErrorCheck): CheckInfo => INFO.get(c as 'formula') ?? { title: 'Data Validation Error', message: 'The value in this cell does not meet its data validation rule.', rule: '' }
/** Excel's defaults: everything but references to empty cells. */
export const DEFAULT_ERROR_RULES: Readonly<Record<Exclude<ErrorCheck, 'listDataValidation'>, boolean>> = {
  evalError: true, calculatedColumn: true, twoDigitTextYear: true, numberStoredAsText: true, formula: true, formulaRange: true, unlockedFormula: true, emptyCellReference: false
}

const ERROR_TITLES: Record<string, string> = {
  '#DIV/0!': 'Divide by Zero Error', '#N/A': 'Value Not Available Error', '#NAME?': 'Invalid Name Error', '#NULL!': 'Null Error', '#NUM!': 'Number Error',
  '#REF!': 'Invalid Cell Reference Error', '#VALUE!': 'Error in Value', '#SPILL!': 'Spill Error', '#CALC!': 'Calculation Error'
}
/** Title for a cell; error values say which one. */
export function checkTitle(sheet: Sheet, row: number, col: number, check: ErrorCheck): string {
  const v = sheet.getValue(row, col)
  return (check === 'evalError' && isError(v) && ERROR_TITLES[v.code]) || checkInfo(check).title
}

const TWO_DIGIT = /^\s*(?:\d{1,2}[/-]\d{1,2}[/-]\d{2}|\d{1,2}[- ][a-z]{3,9}[- ]\d{2}|[a-z]{3,9} \d{1,2}, ?\d{2})\s*$/i
const mayBeNumber = /^[\s(+\-$.\d]/

/** The number a text stands for ("1,234", "12%", "$5"), or null. Dates and times do not count. */
export function textAsNumber(v: string): number | null {
  if (!mayBeNumber.test(v) || v.length > 60 || !/\d/.test(v)) return null
  const p = parseInput(v.trim(), undefined, userRegion())
  return typeof p.value === 'number' && !isDateFormat(p.impliedFormat) && !/h|s/.test(p.impliedFormat ?? '') ? p.value : null
}

/** The formula with its relative references as offsets: equal for formulas filled from one another. */
export function relativeForm(formula: string, row: number, col: number): string {
  let out = ''
  for (const t of tokenize(formula)) {
    const r = t.ref
    if (t.type === 'ref' && r && r.kind !== 'error') {
      const line = (n: number, abs: boolean, at: number) => (abs ? `$${n}` : `[${n - at}]`)
      out += `${r.sheet ? `${r.sheet.toLowerCase()}:${r.sheet2?.toLowerCase() ?? ''}!` : ''}${r.kind}${line(r.r1, r.ar1 && r.kind !== 'cols', r.kind === 'cols' ? 0 : row)},${line(r.c1, r.ac1 && r.kind !== 'rows', r.kind === 'rows' ? 0 : col)}:${line(r.r2, r.ar2 && r.kind !== 'cols', r.kind === 'cols' ? 0 : row)},${line(r.c2, r.ac2 && r.kind !== 'rows', r.kind === 'rows' ? 0 : col)}${r.trim ?? ''}`
    } else if (t.type === 'string') out += t.text
    else if (t.type !== 'whitespace') out += t.text.toUpperCase()
  }
  return out
}

export interface CellCheck {
  row: number
  col: number
  check: ErrorCheck
}

/** Checks cells of one sheet; keeps what it worked out for neighbours. */
export class ErrorChecker {
  private forms = new Map<number, string | null>()
  private readonly on: Set<ErrorCheck>
  private readonly ignored: IgnoredError[]
  constructor(private readonly wb: Workbook, private readonly sheet: Sheet, rules: ErrorRules = DEFAULT_ERROR_RULES, respectIgnored = true) {
    this.on = new Set(ERROR_CHECKS.filter(([c]) => rules[c] ?? DEFAULT_ERROR_RULES[c]).map(([c]) => c))
    this.ignored = respectIgnored ? (sheet.props.ignoredErrors ?? []) : []
  }

  private form(row: number, col: number): string | null {
    if (row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS) return null
    const key = cellKey(row, col)
    let f = this.forms.get(key)
    if (f === undefined) {
      const formula = this.sheet.cells.peek(key)?.formula
      f = formula === undefined ? null : relativeForm(formula, row, col)
      if (this.forms.size > 50_000) this.forms.clear()
      this.forms.set(key, f)
    }
    return f
  }

  /** The first check that applies and is not ignored for this cell. */
  check(row: number, col: number): ErrorCheck | null {
    const cell = this.sheet.cells.peek(cellKey(row, col))
    return cell ? this.checkCell(row, col, cell) : null
  }

  checkCell(row: number, col: number, cell: Cell): ErrorCheck | null {
    if (cell.formula === undefined && (cell.value === null || (typeof cell.value !== 'string' && !this.sheet.props.tables.length))) return null
    if (cell.spillParent) return null
    for (const c of this.on) if (this.applies(c, row, col, cell) && !this.ignored.some((e) => e.checks.includes(c) && e.ranges.some((r) => rangeContains(r, { row, col })))) return c
    return null
  }

  private applies(check: ErrorCheck, row: number, col: number, cell: Cell): boolean {
    const v = cell.value
    const f = cell.formula
    switch (check) {
      // A formula that asks for #N/A with NA() means it.
      case 'evalError': return f !== undefined && isError(v) && !v.picture && !v.data && !(v.code === '#N/A' && /\bNA\s*\(/i.test(f))
      case 'numberStoredAsText': return f === undefined && typeof v === 'string' && textAsNumber(v) !== null
      case 'twoDigitTextYear': return f === undefined && typeof v === 'string' && v.length < 30 && TWO_DIGIT.test(v) && typeof parseInput(v.trim(), undefined, userRegion()).value === 'number'
      case 'formula': {
        if (f === undefined || cell.arrayRange) return false
        const mine = this.form(row, col)
        const differs = (a: string | null, b: string | null) => a !== null && a === b && a !== mine
        return differs(this.form(row - 1, col), this.form(row + 1, col)) || differs(this.form(row, col - 1), this.form(row, col + 1))
      }
      case 'formulaRange': return f !== undefined && f.includes(':') && omittedCells(this.wb, this.sheet, f, { row, col }).length > 0
      case 'unlockedFormula': return f !== undefined && this.wb.styles.get(this.sheet.styleIdAt(row, col)).protection?.locked === false
      case 'emptyCellReference': return f !== undefined && this.emptyPrecedent(row, col) !== null
      case 'calculatedColumn': {
        const t = tableAt(this.sheet, row, col)
        if (!t || row < firstDataRow(t) || row > lastDataRow(t)) return false
        const want = t.columns[col - t.range.start.col]?.calculatedFormula
        if (want === undefined || (f === undefined && v === null)) return false
        return f === undefined || relativeForm(f, row, col) !== relativeForm(want, firstDataRow(t), col)
      }
      default: return false
    }
  }

  /** An empty cell the formula refers to. */
  emptyPrecedent(row: number, col: number): { sheetId: string; range: RangeAddress } | null {
    for (const p of getEngine(this.wb)?.getPrecedents(this.sheet.id, row, col) ?? []) {
      const s = this.wb.getSheet(p.sheetId)
      if (!s) continue
      const { start, end } = p.range
      if ((end.row - start.row + 1) * (end.col - start.col + 1) > 100_000) continue
      for (let r = start.row; r <= end.row; r++) for (let c = start.col; c <= end.col; c++) {
        const cell = s.cells.peek(cellKey(r, c))
        if (!cell || (cell.value === null && cell.formula === undefined)) return { sheetId: p.sheetId, range: { start: { row: r, col: c }, end: { row: r, col: c } } }
      }
    }
    return null
  }
}

/**
 * References of a formula to a one-dimensional range with plain numbers right before or after it that no
 * other reference covers; fixed ($) ranges mean what they say. `range`: the range with those numbers.
 */
export function omittedCells(wb: Workbook, sheet: Sheet, formula: string, at: CellAddress): { start: number; end: number; ref: RefInfo; range: RangeAddress }[] {
  const refs = tokenize(formula).flatMap((t) => (t.type === 'ref' && t.ref && t.ref.kind !== 'error' ? [{ start: t.start, end: t.end, ref: t.ref, s: t.ref.sheet === undefined ? sheet : wb.getSheetByName(t.ref.sheet) }] : []))
  return refs.flatMap(({ start, end, ref: r, s }) => {
    if (r.kind !== 'range' || !s || r.sheet2) return []
    const vertical = r.c1 === r.c2 && r.r2 > r.r1
    if (!vertical && !(r.r1 === r.r2 && r.c2 > r.c1)) return []
    if (vertical ? r.ar1 && r.ar2 : r.ac1 && r.ac2) return []
    const free = (row: number, col: number) => {
      if (row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS || (s === sheet && row === at.row && col === at.col)) return false
      const c = s.cells.peek(cellKey(row, col))
      if (!c || c.formula !== undefined || typeof c.value !== 'number') return false
      return !refs.some((o) => o.s === s && row >= o.ref.r1 && row <= o.ref.r2 && col >= o.ref.c1 && col <= o.ref.c2)
    }
    let { r1, r2, c1, c2 } = r
    if (vertical) {
      while (free(r1 - 1, c1)) r1--
      while (free(r2 + 1, c1)) r2++
    } else {
      while (free(r1, c1 - 1)) c1--
      while (free(r1, c2 + 1)) c2++
    }
    return r1 === r.r1 && r2 === r.r2 && c1 === r.c1 && c2 === r.c2 ? [] : [{ start, end, ref: r, range: { start: { row: r1, col: c1 }, end: { row: r2, col: c2 } } }]
  })
}

/** Cells of `range` with an error indicator (for the visible part of the grid). */
export function errorMarks(wb: Workbook, sheet: Sheet, ranges: RangeAddress[], rules?: ErrorRules): CellCheck[] {
  const checker = new ErrorChecker(wb, sheet, rules)
  const out: CellCheck[] = []
  for (const range of ranges) for (let row = range.start.row; row <= range.end.row; row++) for (let col = range.start.col; col <= range.end.col; col++) {
    const check = checker.check(row, col)
    if (check) out.push({ row, col, check })
  }
  return out
}

/** Every indicator of a sheet in reading order, at most `limit`. */
export function listErrors(wb: Workbook, sheet: Sheet, rules?: ErrorRules, limit = 1000, within?: RangeAddress): { items: CellCheck[]; more: boolean } {
  const checker = new ErrorChecker(wb, sheet, rules)
  const used = sheet.usedRange()
  const out: CellCheck[] = []
  if (!used) return { items: out, more: false }
  const rowOf = new Map<number, CellCheck[]>()
  for (let col = Math.max(used.start.col, within?.start.col ?? 0); col <= Math.min(used.end.col, within?.end.col ?? MAX_COLS); col++) {
    sheet.cells.forEachInColumn(col, (row, cell) => {
      const check = checker.checkCell(row, col, cell)
      if (!check) return
      const list = rowOf.get(row)
      if (list) list.push({ row, col, check })
      else rowOf.set(row, [{ row, col, check }])
    }, within?.start.row ?? 0, within?.end.row ?? MAX_ROWS - 1)
  }
  for (const row of [...rowOf.keys()].sort((a, b) => a - b)) out.push(...rowOf.get(row)!)
  return { items: out.slice(0, limit), more: out.length > limit }
}

/** The next (or previous) indicator after `from`, row by row, going round once. */
export function nextError(wb: Workbook, sheet: Sheet, from: CellAddress | null, rules?: ErrorRules, back = false): CellCheck | null {
  const { items } = listErrors(wb, sheet, rules, Infinity)
  if (!items.length) return null
  if (!from) return back ? items[items.length - 1] : items[0]
  const pos = (c: CellAddress) => c.row * MAX_COLS + c.col
  if (back) return [...items].reverse().find((e) => pos(e) < pos(from)) ?? items[items.length - 1]
  return items.find((e) => pos(e) > pos(from)) ?? items[0]
}

// ----- commands -------------------------------------------------------------------

/** Ignore Error: no indicator of this kind for the ranges any more. */
export function ignoreErrors(wb: Workbook, sheetId: string, ranges: RangeAddress[], check: ErrorCheck, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(opts?.label ?? 'Ignore Error', () => {
    const list = sheet.props.ignoredErrors ?? []
    const same = list.find((e) => e.checks.length === 1 && e.checks[0] === check)
    const add = ranges.filter((r) => !same?.ranges.some((x) => rangeContains(x, r.start) && rangeContains(x, r.end)))
    if (add.length) setIgnoredErrors(wb, sheetId, same ? list.map((e) => (e === same ? { ...e, ranges: [...e.ranges, ...add] } : e)) : [...list, { ranges: add, checks: [check] }])
  }, opts?.origin ?? 'user')
}

/** Reset Ignored Errors: every indicator of the workbook (or of one sheet) comes back. */
export function resetIgnoredErrors(wb: Workbook, sheetId?: string, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Reset Ignored Errors', () => {
    for (const s of wb.sheets) if ((sheetId === undefined || s.id === sheetId) && s.props.ignoredErrors) setIgnoredErrors(wb, s.id, undefined)
  }, opts?.origin ?? 'user')
}

export type ErrorFix = 'convert' | 'year1900' | 'year2000' | 'copyAbove' | 'copyLeft' | 'includeCells' | 'lock' | 'restoreColumn'

/** The repairs on offer for a cell, first the one the dialog shows as its main button. */
export function errorFixes(wb: Workbook, sheet: Sheet, row: number, col: number, check: ErrorCheck): { fix: ErrorFix; label: string }[] {
  switch (check) {
    case 'numberStoredAsText': return [{ fix: 'convert', label: 'Convert to Number' }]
    case 'twoDigitTextYear': return [{ fix: 'year2000', label: 'Convert XX to 20XX' }, { fix: 'year1900', label: 'Convert XX to 19XX' }]
    case 'formula': {
      const form = (r: number, c: number) => { const f = r < 0 || c < 0 ? undefined : sheet.cells.peek(cellKey(r, c))?.formula; return f === undefined ? null : relativeForm(f, r, c) }
      const mine = form(row, col)
      const out: { fix: ErrorFix; label: string }[] = []
      if (form(row - 1, col) !== null && form(row - 1, col) === form(row + 1, col) && form(row - 1, col) !== mine) out.push({ fix: 'copyAbove', label: 'Copy Formula from Above' })
      if (form(row, col - 1) !== null && form(row, col - 1) === form(row, col + 1) && form(row, col - 1) !== mine) out.push({ fix: 'copyLeft', label: 'Copy Formula from Left' })
      return out
    }
    case 'formulaRange': return [{ fix: 'includeCells', label: 'Update Formula to Include Cells' }]
    case 'unlockedFormula': return [{ fix: 'lock', label: 'Lock Cell' }]
    case 'calculatedColumn': return [{ fix: 'restoreColumn', label: 'Restore to Calculated Column Formula' }]
    default: return []
  }
}

/** Repair every cell of `ranges` that the fix applies to; returns how many changed. */
export function fixErrors(wb: Workbook, sheetId: string, ranges: RangeAddress[], fix: ErrorFix, opts?: CmdOpts): number {
  const sheet = wb.getSheet(sheetId)!
  const check: ErrorCheck = fix === 'convert' ? 'numberStoredAsText' : fix === 'year1900' || fix === 'year2000' ? 'twoDigitTextYear' : fix === 'includeCells' ? 'formulaRange' : fix === 'lock' ? 'unlockedFormula' : fix === 'restoreColumn' ? 'calculatedColumn' : 'formula'
  const checker = new ErrorChecker(wb, sheet, { ...Object.fromEntries(ERROR_CHECKS.map(([c]) => [c, false])), [check]: true }, false)
  const targets: [CellAddress, CellData][] = []
  for (const range of ranges) for (const [a, cell] of sheet.cellsInRange(range)) if (checker.checkCell(a.row, a.col, cell)) targets.push([{ ...a }, toCellData(cell)])
  if (!targets.length) return 0
  const label = fix === 'convert' ? 'Convert to Number' : fix === 'lock' ? 'Lock Cell' : fix === 'includeCells' ? 'Update Formula' : 'Correct Error'
  const copy = (from: CellAddress, to: CellAddress, d: CellData) => {
    const f = sheet.cells.peek(cellKey(from.row, from.col))?.formula
    if (f !== undefined && wb.engine) wb.setCell(sheetId, to.row, to.col, { ...d, value: null, formula: wb.engine.translateFormula(f, from, to) })
  }
  wb.transact(opts?.label ?? label, () => {
    for (const [a, d] of targets) {
      const one = { start: a, end: a }
      switch (fix) {
        case 'convert': {
          const text = String(d.value).trim()
          // A Text format would keep whatever is entered as text.
          if (wb.styles.get(sheet.styleIdAt(a.row, a.col)).numberFormat === '@') formatRange(wb, sheetId, one, { numberFormat: 'General' }, opts)
          setCellInput(wb, sheetId, a.row, a.col, text, opts)
          break
        }
        case 'year1900': case 'year2000': {
          const text = String(d.value).trim().replace(/(\d{2})$/, (y) => (fix === 'year1900' ? '19' : '20') + y)
          if (wb.styles.get(sheet.styleIdAt(a.row, a.col)).numberFormat === '@') formatRange(wb, sheetId, one, { numberFormat: 'General' }, opts)
          setCellInput(wb, sheetId, a.row, a.col, text, opts)
          break
        }
        case 'copyAbove': copy({ row: a.row - 1, col: a.col }, a, d); break
        case 'copyLeft': copy({ row: a.row, col: a.col - 1 }, a, d); break
        case 'lock': formatRange(wb, sheetId, one, { protection: { locked: true } }, opts); break
        case 'includeCells': {
          let f = d.formula!
          for (const o of omittedCells(wb, sheet, f, a).reverse()) {
            const { start, end } = o.range
            const cell = (row: number, col: number, ar: boolean, ac: boolean) => `${ac ? '$' : ''}${colLetters(col)}${ar ? '$' : ''}${row + 1}`
            const prefix = /^.*!/.exec(f.slice(o.start, o.end))?.[0] ?? ''
            f = f.slice(0, o.start) + prefix + cell(start.row, start.col, o.ref.ar1, o.ref.ac1) + ':' + cell(end.row, end.col, o.ref.ar2, o.ref.ac2) + f.slice(o.end)
          }
          wb.setCell(sheetId, a.row, a.col, { ...d, value: null, formula: f })
          break
        }
        case 'restoreColumn': {
          const t = tableAt(sheet, a.row, a.col)
          const formula = t?.columns[a.col - t.range.start.col]?.calculatedFormula
          if (formula !== undefined) wb.setCell(sheetId, a.row, a.col, { ...d, value: null, formula: wb.engine?.translateFormula(formula, { row: firstDataRow(t!), col: a.col }, a) ?? formula })
          break
        }
      }
    }
  }, opts?.origin ?? 'user')
  return targets.length
}

/** Do the ranges touch an indicator that is being ignored? */
export const hasIgnored = (sheet: Sheet, r: RangeAddress): boolean => !!sheet.props.ignoredErrors?.some((e) => e.ranges.some((x) => rangesIntersect(x, r)))

/**
 * Autofill (fill handle) series detection and fill commands.
 * OWNED BY: UI agent (additive command module).
 *
 * The pure part (`extendSeries`) is unit-tested; `autoFill`, `fillDown`,
 * `fillRight` and `fillSelectionInput` are undoable commands.
 */
import { cellKey, MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import { dateToSerial, serialToParts } from '../model/dates'
import type { CellData, CellValue } from '../model/types'
import { isFormulaHidden } from '../model/protection'
import type { Workbook } from '../model/workbook'
import { US, userRegion } from '../locale/region'
import { parseInput } from './input'
import { verifiedTranslator } from './translateFast'
import type { CmdOpts } from './index'
import { typedFormula } from './links'
import type { Runs } from '../model/richText'
import { typedStyle } from './richText'
import { tableBox } from '../model/dataTable'
import { assertCellEditable, assertWholeArrays, assertWholeArraysWhere } from './arrays'
import { fillCellObjects } from './cellObjects'
import { assertPivotsWhole } from './pivotGuard'
import { subtractRange } from './rangeRules'

// ---------------------------------------------------------------------------
// Custom lists
// ---------------------------------------------------------------------------

export const BUILTIN_LISTS: string[][] = [
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
]

/** User-defined custom lists (Options > Edit Custom Lists). Mutable at runtime. */
export const customLists: string[][] = []

function allLists(): string[][] {
  const r = userRegion()
  return [...customLists, ...BUILTIN_LISTS, ...(r === US ? [] : [r.daysShort, r.days, r.monthsShort, r.months])]
}

function findList(text: string): { list: string[]; index: number } | null {
  const lower = text.toLowerCase()
  for (const list of allLists()) {
    const i = list.findIndex((x) => x.toLowerCase() === lower)
    if (i >= 0) return { list, index: i }
  }
  return null
}

function matchCase(sample: string, word: string): string {
  if (sample.length > 1 && sample === sample.toUpperCase()) return word.toUpperCase()
  if (sample === sample.toLowerCase()) return word.toLowerCase()
  return word
}

// ---------------------------------------------------------------------------
// Date format detection
// ---------------------------------------------------------------------------

/** True when an Excel number format renders dates (contains d/m/y outside quotes/brackets). */
export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt || fmt === 'General') return false
  const stripped = fmt
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\./g, '')
    .replace(/h+[^dmy]*?m+/gi, 'h')
    .replace(/m+([^dmy]*?s)/gi, '$1')
  return /[dmy]/i.test(stripped) && !/[0#?]/.test(stripped.replace(/[dmyhs:/\-., ]/gi, ''))
}

// ---------------------------------------------------------------------------
// Pure series extension
// ---------------------------------------------------------------------------

export interface FillItem {
  value: CellValue
  formula?: string
  /** Number format of the source cell (used to detect dates). */
  format?: string
}

export type FillMode = 'auto' | 'copy' | 'series'

type Gen = (p: number) => FillItem

const TEXT_NUM_RE = /^(.*?)(\d+)(\D*)$/
/** Text before the number in Excel's quarter series: "Q1", "Qtr1", "Qtr 1", "Quarter 1" (any case). */
const QUARTER_PREFIX_RE = /^(q|qtr|quarter) ?$/i

function linearFit(ys: number[]): { a: number; b: number } {
  const n = ys.length
  if (n === 1) return { a: ys[0], b: 1 }
  let sx = 0, sy = 0, sxx = 0, sxy = 0
  ys.forEach((y, x) => {
    sx += x
    sy += y
    sxx += x * x
    sxy += x * y
  })
  const b = (n * sxy - sx * sy) / (n * sxx - sx * sx)
  const a = (sy - b * sx) / n
  return { a, b }
}

const clean = (n: number) => Math.round(n * 1e10) / 1e10

function monthStep(serials: number[]): { months: number } | null {
  if (serials.length < 2) return null
  const parts = serials.map(serialToParts)
  if (!parts.every((p) => p.day === parts[0].day)) return null
  const idx = parts.map((p) => p.year * 12 + (p.month - 1))
  const step = idx[1] - idx[0]
  if (step === 0) return null
  for (let i = 2; i < idx.length; i++) if (idx[i] - idx[i - 1] !== step) return null
  return { months: step }
}

function addMonths(serial: number, months: number): number {
  const p = serialToParts(serial)
  const total = p.year * 12 + (p.month - 1) + months
  const y = Math.floor(total / 12)
  const m = total - y * 12 + 1
  const dim = new Date(Date.UTC(y, m, 0)).getUTCDate()
  return dateToSerial(y, m, Math.min(p.day, dim)) + (serial - Math.floor(serial))
}

/** Build a generator for position p (0..k-1 reproduce the source). */
function buildGenerator(src: FillItem[], mode: FillMode): Gen {
  const k = src.length
  const cycle: Gen = (p) => src[((p % k) + k) % k]
  if (mode === 'copy' || k === 0) return cycle
  if (src.some((s) => s.formula !== undefined)) return cycle

  const values = src.map((s) => s.value)
  // Numbers (including dates)
  if (values.every((v) => typeof v === 'number')) {
    const nums = values as number[]
    const dateLike = src.every((s) => isDateFormat(s.format))
    if (k === 1) {
      if (dateLike) return (p) => ({ ...src[0], value: nums[0] + p })
      if (mode === 'series') return (p) => ({ ...src[0], value: clean(nums[0] + p) })
      return cycle
    }
    if (dateLike) {
      const ms = monthStep(nums)
      if (ms) return (p) => ({ ...src[((p % k) + k) % k], value: addMonths(nums[0], ms.months * p) })
    }
    const { a, b } = linearFit(nums)
    return (p) => ({ ...src[((p % k) + k) % k], value: clean(a + b * p) })
  }
  // Strings
  if (values.every((v) => typeof v === 'string' && v !== '')) {
    const strs = values as string[]
    // Custom / builtin lists
    const hits = strs.map(findList)
    if (hits.every((h) => h && h.list === hits[0]!.list)) {
      const list = hits[0]!.list
      const n = list.length
      const step = k === 1 ? 1 : (((hits[1]!.index - hits[0]!.index) % n) + n) % n || 1
      let consistent = true
      for (let i = 2; i < k; i++) if ((((hits[i]!.index - hits[i - 1]!.index) % n) + n) % n !== step) consistent = false
      if (consistent) {
        return (p) => {
          const idx = (((hits[0]!.index + step * p) % n) + n) % n
          return { ...src[((p % k) + k) % k], value: matchCase(strs[0], list[idx]) }
        }
      }
    }
    // "Item 1", "Q3", "Week 10 (draft)"
    const parts = strs.map((s) => TEXT_NUM_RE.exec(s))
    if (parts.every((m) => m && m[1] === parts[0]![1] && m[3] === parts[0]![3])) {
      const nums = parts.map((m) => parseInt(m![2], 10))
      // Quarters ("Q1", "Qtr 2", "Quarter 3") cycle through 1..4 like Excel instead of counting up.
      if (QUARTER_PREFIX_RE.test(parts[0]![1]) && parts.every((m) => /^[1-4]$/.test(m![2]))) {
        const step = k === 1 ? 1 : (((nums[1] - nums[0]) % 4) + 4) % 4
        let consistent = step !== 0 || k === 1
        for (let i = 2; i < k; i++) if ((((nums[i] - nums[i - 1]) % 4) + 4) % 4 !== step) consistent = false
        if (consistent) {
          const prefix = parts[0]![1]
          const suffix = parts[0]![3]
          return (p) => {
            const q = ((((nums[0] - 1 + step * p) % 4) + 4) % 4) + 1
            return { ...src[((p % k) + k) % k], value: prefix + q + suffix }
          }
        }
        return cycle
      }
      const pad = parts[0]![2].length
      const fit = k === 1 ? { a: nums[0], b: 1 } : linearFit(nums)
      const prefix = parts[0]![1]
      const suffix = parts[0]![3]
      return (p) => {
        const n = Math.abs(Math.round(fit.a + fit.b * p))
        const digits = parts[0]![2].startsWith('0') ? String(n).padStart(pad, '0') : String(n)
        return { ...src[((p % k) + k) % k], value: prefix + digits + suffix }
      }
    }
  }
  return cycle
}

/**
 * Extend a 1-D source sequence. Returns `count` new items following the
 * source (or preceding it when `backwards`, nearest first).
 */
export function extendSeries(src: FillItem[], count: number, opts: { mode?: FillMode; backwards?: boolean } = {}): FillItem[] {
  const gen = buildGenerator(src, opts.mode ?? 'auto')
  const out: FillItem[] = []
  for (let i = 0; i < count; i++) out.push(gen(opts.backwards ? -1 - i : src.length + i))
  return out
}

// ---------------------------------------------------------------------------
// Commands
// ---------------------------------------------------------------------------

export type FillDirection = 'down' | 'up' | 'right' | 'left'

/** Infer the fill direction from a source range and an extended target range (which contains the source). */
export function fillDirection(source: RangeAddress, target: RangeAddress): FillDirection | null {
  if (target.end.row > source.end.row) return 'down'
  if (target.start.row < source.start.row) return 'up'
  if (target.end.col > source.end.col) return 'right'
  if (target.start.col < source.start.col) return 'left'
  return null
}

export interface AutoFillOptions extends CmdOpts {
  mode?: FillMode
  /** 'all' (default), 'formats' (formats only), 'values' (without formatting) */
  what?: 'all' | 'formats' | 'values'
}

/** A cell on one of the lines a fill in `dir` writes: the source's columns (down / up) or rows. */
function inFillLines(r: number, c: number, source: RangeAddress, dir: FillDirection): boolean {
  return dir === 'down' || dir === 'up' ? c >= source.start.col && c <= source.end.col : r >= source.start.row && r <= source.end.row
}

/**
 * Fill from `source` into `target` (target includes the source, extended in one
 * direction). Shrinking (target inside source) clears the excluded cells, like Excel.
 */
export function autoFill(wb: Workbook, sheetId: string, source: RangeAddress, target: RangeAddress, opts: AutoFillOptions = {}): void {
  const sheet = wb.getSheet(sheetId)!
  const engine = wb.engine
  const what = opts.what ?? 'all'
  const dir = fillDirection(source, target)
  if (what !== 'formats') {
    // filling into (or, shrinking, clearing) part of a legacy array is refused (Excel)
    const inRect = (r: number, c: number, a: RangeAddress) => r >= a.start.row && r <= a.end.row && c >= a.start.col && c <= a.end.col
    if (dir) assertWholeArraysWhere(sheet, target, (r, c) => inRect(r, c, target) && !inRect(r, c, source) && inFillLines(r, c, source, dir))
    else assertWholeArraysWhere(sheet, source, (r, c) => inRect(r, c, source) && !inRect(r, c, target))
    if (sheet.props.pivots?.length) for (const part of subtractRange(dir ? target : source, dir ? source : target)) assertPivotsWhole(sheet, part)
  }
  wb.transact(
    opts.label ?? 'AutoFill',
    () => {
      if (!dir) {
        // shrink: clear cells of source outside target
        for (let r = source.start.row; r <= source.end.row; r++)
          for (let c = source.start.col; c <= source.end.col; c++) {
            if (r <= target.end.row && c <= target.end.col && r >= target.start.row && c >= target.start.col) continue
            const cell = sheet.cells.peek(cellKey(r, c))
            if (cell) wb.setCell(sheetId, r, c, cell.styleId ? { value: null, styleId: cell.styleId } : undefined)
          }
        return
      }
      const vertical = dir === 'down' || dir === 'up'
      const backwards = dir === 'up' || dir === 'left'
      const lines = vertical ? [source.start.col, source.end.col] : [source.start.row, source.end.row]
      const srcLen = vertical ? source.end.row - source.start.row + 1 : source.end.col - source.start.col + 1
      const count = vertical
        ? backwards ? source.start.row - target.start.row : target.end.row - source.end.row
        : backwards ? source.start.col - target.start.col : target.end.col - source.end.col
      for (let line = lines[0]; line <= lines[1]; line++) {
        const srcAddrs: CellAddress[] = []
        for (let i = 0; i < srcLen; i++)
          srcAddrs.push(vertical ? { row: source.start.row + i, col: line } : { row: line, col: source.start.col + i })
        const items: FillItem[] = srcAddrs.map((a) => {
          const c = sheet.cells.peek(cellKey(a.row, a.col))
          // (a data table's formula means nothing outside its box: its results are filled)
          // and a hidden formula stays hidden
          const formula = tableBox(c) || (c && isFormulaHidden(wb, sheet, a.row, a.col)) ? undefined : c?.formula
          return { value: formula !== undefined ? null : (c?.value ?? null), formula, format: wb.styles.get(sheet.styleIdAt(a.row, a.col)).numberFormat }
        })
        if (engine && what !== 'formats' && (opts.mode === 'copy' || items.some((it) => it.formula !== undefined))) {
          fillCycleLine(wb, sheetId, items, srcAddrs, count, backwards, vertical, line, source, what)
          continue
        }
        const out = extendSeries(items, count, { mode: opts.mode, backwards })
        out.forEach((item, i) => {
          const off = backwards ? -1 - i : srcLen + i
          const dest = vertical
            ? { row: source.start.row + off, col: line }
            : { row: line, col: source.start.col + off }
          if (dest.row < 0 || dest.col < 0 || dest.row >= MAX_ROWS || dest.col >= MAX_COLS) return
          const srcIdx = ((off % srcLen) + srcLen) % srcLen
          const from = srcAddrs[srcIdx]
          const srcCell = sheet.cells.peek(cellKey(from.row, from.col))
          const existing = sheet.cells.peek(cellKey(dest.row, dest.col))
          // A source cell's effective format, owned by the destination: Normal stays Normal in a
          // formatted line. (An empty source position keeps the old rule: it clears the destination.)
          const srcStyle = sheet.styleIdAt(from.row, from.col)
          const styleId = what === 'values' ? existing?.styleId : (srcCell ? wb.ownStyleId(sheet, dest.row, dest.col, srcStyle) : srcStyle) || undefined
          let data: CellData | undefined
          if (what === 'formats') {
            data = existing ? { value: existing.formula !== undefined ? null : existing.value, formula: existing.formula, styleId } : styleId ? { value: null, styleId } : undefined
            // formatting part of a legacy array keeps the array (Excel)
            if (data && existing?.arrayRange) data.arrayRange = structuredClone(existing.arrayRange)
          } else if (item.formula !== undefined) {
            const f = engine ? engine.translateFormula(item.formula, from, dest) : item.formula
            data = { value: null, formula: f, styleId }
          } else {
            data = { value: item.value, styleId }
            if (item.value === null && !srcCell && !styleId) data = undefined
          }
          if (data && !data.styleId) delete data.styleId
          if (data && data.formula === undefined) delete data.formula
          wb.setCell(sheetId, dest.row, dest.col, data)
        })
      }
      fillCellObjects(wb, sheetId, source, target)
    },
    opts.origin ?? 'user'
  )
}

/**
 * One line of a fill whose series is a plain cycle of the source (copy mode, or any formula in the
 * source): the same result as the general loop in autoFill, but each source formula is translated
 * with a precompiled translator (verified against the engine), and destinations that already hold
 * exactly the result are skipped without building cell data (re-filling 800k identical formulas).
 */
function fillCycleLine(
  wb: Workbook,
  sheetId: string,
  items: FillItem[],
  srcAddrs: CellAddress[],
  count: number,
  backwards: boolean,
  vertical: boolean,
  line: number,
  source: RangeAddress,
  what: 'all' | 'values'
): void {
  const sheet = wb.getSheet(sheetId)!
  const engine = wb.engine!
  const srcLen = srcAddrs.length
  const destAt = (off: number): CellAddress => (vertical ? { row: source.start.row + off, col: line } : { row: line, col: source.start.col + off })
  const inSheet = (a: CellAddress) => a.row >= 0 && a.col >= 0 && a.row < MAX_ROWS && a.col < MAX_COLS
  const samples = [destAt(backwards ? -1 : srcLen), destAt(backwards ? -count : srcLen + count - 1)].filter(inSheet)
  const srcStyles = srcAddrs.map((a) => sheet.styleIdAt(a.row, a.col) || undefined)
  const srcCells = srcAddrs.map((a) => sheet.cells.peek(cellKey(a.row, a.col)))
  const translators = items.map((it, k) => (it.formula !== undefined ? verifiedTranslator(engine, it.formula, srcAddrs[k], samples) : null))
  for (let i = 0; i < count; i++) {
    const off = backwards ? -1 - i : srcLen + i
    const dest = destAt(off)
    if (!inSheet(dest)) continue
    const k = ((off % srcLen) + srcLen) % srcLen
    const item = items[k]
    const from = srcAddrs[k]
    const existing = sheet.cells.peek(cellKey(dest.row, dest.col))
    const styleId = what === 'values' ? existing?.styleId : srcCells[k] ? wb.ownStyleId(sheet, dest.row, dest.col, srcStyles[k] ?? 0) || undefined : srcStyles[k]
    let data: CellData | undefined
    if (item.formula !== undefined) {
      const t = translators[k]
      const f = t ? t(dest.row - from.row, dest.col - from.col) : engine.translateFormula(item.formula, from, dest)
      // Already exactly this formula with this style: Workbook.setCell would find no change.
      if (existing && existing.formula === f && existing.arrayRange === undefined && (existing.styleId ?? 0) === (styleId ?? 0)) continue
      data = { value: null, formula: f, styleId }
    } else {
      data = { value: item.value, styleId }
      if (item.value === null && !srcCells[k] && !styleId) data = undefined
    }
    if (data && !data.styleId) delete data.styleId
    if (data && data.formula === undefined) delete data.formula
    wb.setCell(sheetId, dest.row, dest.col, data)
  }
}


/** Ctrl+D: copy the top row of each range down through the range. */
export function fillDown(wb: Workbook, sheetId: string, range: RangeAddress, opts?: CmdOpts): void {
  let src: RangeAddress = { start: range.start, end: { row: range.start.row, col: range.end.col } }
  let tgt = range
  if (range.start.row === range.end.row) {
    if (range.start.row === 0) return
    src = { start: { row: range.start.row - 1, col: range.start.col }, end: { row: range.start.row - 1, col: range.end.col } }
    tgt = { start: src.start, end: range.end }
  }
  autoFill(wb, sheetId, src, tgt, { ...opts, mode: 'copy', label: opts?.label ?? 'Fill Down' })
}

/** Ctrl+R: copy the left column of each range right through the range. */
export function fillRight(wb: Workbook, sheetId: string, range: RangeAddress, opts?: CmdOpts): void {
  let src: RangeAddress = { start: range.start, end: { row: range.end.row, col: range.start.col } }
  let tgt = range
  if (range.start.col === range.end.col) {
    if (range.start.col === 0) return
    src = { start: { row: range.start.row, col: range.start.col - 1 }, end: { row: range.end.row, col: range.start.col - 1 } }
    tgt = { start: src.start, end: range.end }
  }
  autoFill(wb, sheetId, src, tgt, { ...opts, mode: 'copy', label: opts?.label ?? 'Fill Right' })
}

/**
 * Ctrl+Enter: write the same typed input into every selected cell. Formulas are
 * translated relative to `active` (like Excel).
 */
export function fillSelectionInput(wb: Workbook, sheetId: string, ranges: RangeAddress[], active: CellAddress, raw: string, opts?: CmdOpts, runs?: Runs): void {
  const sheet = wb.getSheet(sheetId)!
  const parsed = parseInput(raw, {
    isName: (name) => wb.names.some((n) => n.name.toUpperCase() === name.toUpperCase() && (!n.scopeSheetId || n.scopeSheetId === sheetId)) || wb.sheets.some((s) => s.props.tables.some((t) => t.name.toUpperCase() === name.toUpperCase()))
  })
  const engine = wb.engine
  const typed = new Map<number, number>()
  // part of a legacy array is refused (Excel); a one-cell selection as typing (its anchor is editable)
  for (const r of ranges) {
    if (r.start.row === r.end.row && r.start.col === r.end.col) assertCellEditable(sheet, r.start.row, r.start.col)
    else assertWholeArrays(sheet, r)
  }
  wb.transact(
    opts?.label ?? 'Fill selection',
    () => {
      if (parsed.formula !== undefined) parsed.formula = typedFormula(wb, parsed.formula)
      for (const r of ranges) {
        const rows = r.end.row - r.start.row + 1
        const cols = r.end.col - r.start.col + 1
        if (rows * cols > 2_000_000) continue
        for (let row = r.start.row; row <= r.end.row; row++)
          for (let col = r.start.col; col <= r.end.col; col++) {
            let styleId = sheet.styleIdAt(row, col)
            if (parsed.impliedFormat) {
              const fmt = wb.styles.get(styleId).numberFormat
              if (!fmt || fmt === 'General') styleId = wb.styles.apply(styleId, { numberFormat: parsed.impliedFormat })
            }
            if (runs && parsed.formula === undefined) {
              let id = typed.get(styleId)
              if (id === undefined) typed.set(styleId, (id = wb.styles.intern(typedStyle(wb.styles.get(styleId), raw, parsed.value, runs))))
              styleId = id
            }
            const data: CellData = { value: parsed.value }
            if (parsed.formula !== undefined)
              data.formula = engine ? engine.translateFormula(parsed.formula, active, { row, col }) : parsed.formula
            if (styleId) data.styleId = styleId
            wb.setCell(sheetId, row, col, data)
          }
      }
    },
    opts?.origin ?? 'user'
  )
}

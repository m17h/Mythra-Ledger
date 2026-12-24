/**
 * Paste Special: which parts of a copy arrive, arithmetic with the cells already there, skipped
 * blanks, links and column widths. Also what a copy takes: the rows a filter left, or several
 * selected blocks that line up. The rules follow Excel (checked with the installed one).
 */
import { formatAddress, MAX_COLS, MAX_ROWS, quoteSheetName, rangeSize, type RangeAddress } from '../model/address'
import type { Cell, CellData, CellValue, ConditionalFormat } from '../model/types'
import { tableAutoFilter, tableDataRange } from '../model/tables'
import { commentCopier } from '../comments'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { assertWholeArrays, partOfArray } from './arrays'
import { clearRange, clipAddress, pasteRange, snapshotRange, type ClipboardCell, type ClipboardData, type CmdOpts, type PasteMode } from './index'
import { pasteFormats, pasteValidations, type ClipRule, type PasteTiles } from './rangeRules'
import { protectionOf } from '../model/protection'

export type PasteWhat =
  | PasteMode
  | 'formulasAndNumberFormats'
  | 'valuesAndNumberFormats'
  | 'allMergingConditionalFormats'
  | 'allAndColumnWidths'
  | 'columnWidths'
  | 'comments'
  | 'validation'

export type PasteOperation = 'none' | 'add' | 'subtract' | 'multiply' | 'divide'

export interface PasteSpecialOptions {
  what?: PasteWhat
  operation?: PasteOperation
  skipBlanks?: boolean
  transpose?: boolean
  /** Formulas that point at the copied cells instead of their contents. */
  link?: boolean
}

export const PASTE_WHAT: { id: PasteWhat; label: string }[] = [
  { id: 'all', label: 'All' },
  { id: 'formulas', label: 'Formulas' },
  { id: 'values', label: 'Values' },
  { id: 'formats', label: 'Formats' },
  { id: 'comments', label: 'Comments and notes' },
  { id: 'validation', label: 'Validation' },
  { id: 'noBorders', label: 'All except borders' },
  { id: 'columnWidths', label: 'Column widths' },
  { id: 'formulasAndNumberFormats', label: 'Formulas and number formats' },
  { id: 'valuesAndNumberFormats', label: 'Values and number formats' },
  { id: 'valuesAndFormats', label: 'Values and source formatting' },
  { id: 'allMergingConditionalFormats', label: 'All merging conditional formats' }
]

const SIGN: Record<Exclude<PasteOperation, 'none'>, string> = { add: '+', subtract: '-', multiply: '*', divide: '/' }
const numberText = (n: number) => String(n).toUpperCase()
/** Kinds that write cell contents. */
const CONTENTS = new Set<PasteWhat>(['all', 'values', 'formulas', 'valuesAndFormats', 'noBorders', 'formulasAndNumberFormats', 'valuesAndNumberFormats', 'allMergingConditionalFormats', 'allAndColumnWidths'])
/** Kinds that bring values instead of formulas. */
const VALUES = new Set<PasteWhat>(['values', 'valuesAndFormats', 'valuesAndNumberFormats'])
export const pasteWritesContents = (what: PasteWhat) => CONTENTS.has(what)

/**
 * The cell after `target op source`, as Excel composes it: formulas stay formulas, =(A1+1)*(B1);
 * an empty cell counts as 0 unless both are; text, TRUE/FALSE and errors leave the target as it is.
 */
function combine(op: Exclude<PasteOperation, 'none'>, target: Cell | undefined, source: { value: CellValue; formula?: string }): Pick<CellData, 'value' | 'formula'> | null {
  const srcEmpty = source.formula === undefined && source.value === null
  const dstEmpty = !target || (target.formula === undefined && target.value === null)
  if (srcEmpty && dstEmpty) return null
  if (source.formula === undefined && !srcEmpty && typeof source.value !== 'number') return null
  if (target?.formula === undefined && !dstEmpty && typeof target!.value !== 'number') return null
  const right = source.formula !== undefined ? `(${source.formula})` : numberText((source.value as number | null) ?? 0)
  if (target?.formula !== undefined) return { value: null, formula: `(${target.formula})${SIGN[op]}${right}` }
  const left = (target?.value as number | null | undefined) ?? 0
  if (source.formula !== undefined) return { value: null, formula: `${numberText(left)}${SIGN[op]}${right}` }
  const b = (source.value as number | null) ?? 0
  if (op === 'divide' && b === 0) return { value: { type: 'error', code: '#DIV/0!' } }
  const v = op === 'add' ? left + b : op === 'subtract' ? left - b : op === 'multiply' ? left * b : left / b
  return { value: Number.isFinite(v) ? v : { type: 'error', code: '#NUM!' } }
}

function tilesOf(dest: RangeAddress, clip: ClipboardData, transpose: boolean): PasteTiles {
  const rows = clip.cells.length, cols = clip.cells[0]?.length ?? 0
  const h = transpose ? cols : rows, w = transpose ? rows : cols
  const d = rangeSize(dest)
  const tilesR = d.rows % h === 0 ? d.rows / h : 1
  const tilesC = d.cols % w === 0 ? d.cols / w : 1
  return {
    start: dest.start, h, w, tilesR, tilesC, transpose,
    area: { start: dest.start, end: { row: Math.min(MAX_ROWS - 1, dest.start.row + h * tilesR - 1), col: Math.min(MAX_COLS - 1, dest.start.col + w * tilesC - 1) } }
  }
}

function* placedCells(clip: ClipboardData, t: PasteTiles): Generator<{ src: ClipboardCell | null; i: number; j: number; row: number; col: number }> {
  for (let row = t.area.start.row; row <= t.area.end.row; row++) {
    for (let col = t.area.start.col; col <= t.area.end.col; col++) {
      const a = (row - t.start.row) % t.h, b = (col - t.start.col) % t.w
      const i = t.transpose ? b : a, j = t.transpose ? a : b
      yield { src: clip.cells[i][j], i, j, row, col }
    }
  }
}

function pasteWidths(wb: Workbook, sheetId: string, clip: ClipboardData, t: PasteTiles): void {
  for (let col = t.area.start.col; col <= t.area.end.col; col++) wb.setColWidth(sheetId, col, clip.widths?.[(col - t.start.col) % t.w])
}

/** Paste a copy with Excel's Paste Special choices. One undo step; returns the pasted range. */
export function pasteSpecial(wb: Workbook, sheetId: string, dest: RangeAddress, clip: ClipboardData, options: PasteSpecialOptions = {}, opts?: CmdOpts): RangeAddress {
  const what = options.what ?? 'all'
  const op = options.operation ?? 'none'
  const skip = !!options.skipBlanks
  const label = opts?.label ?? 'Paste Special'
  const origin = opts?.origin ?? 'user'
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  if (options.link) return pasteLink(wb, sheetId, dest, clip, { label: opts?.label ?? 'Paste Link', origin })
  const plain = op === 'none' && !skip
  const t = tilesOf(dest, clip, !!options.transpose && what !== 'columnWidths')
  /** Cells, merges and notes, then the conditional formats and validations that belong to them. */
  const base = (mode: PasteMode): RangeAddress => wb.transact(label, () => {
    const area = pasteRange(wb, sheetId, dest, clip, mode, !!options.transpose, { label, origin })
    // A protected sheet keeps its own rules (as in pasteRange).
    if (wb.guards && protectionOf(sheet)) return area
    if (mode !== 'values' && mode !== 'formulas') pasteFormats(wb, sheetId, clip.formats, t)
    if (mode === 'all' || mode === 'noBorders') pasteValidations(wb, sheetId, clip.validations, t)
    return area
  }, origin)

  if (plain && (what === 'all' || what === 'values' || what === 'formulas' || what === 'formats' || what === 'valuesAndFormats' || what === 'noBorders')) return base(what)
  if (CONTENTS.has(what)) assertWholeArrays(sheet, t.area)

  wb.transact(label, () => {
    if (what === 'columnWidths') return pasteWidths(wb, sheetId, clip, t)
    if (what === 'validation') return pasteValidations(wb, sheetId, clip.validations, t)
    if (what === 'comments') return pasteNotes(wb, sheetId, clip, t, skip)
    if (plain && (what === 'allMergingConditionalFormats' || what === 'allAndColumnWidths')) {
      const own = sheet.props.conditionalFormats
      if (what === 'allMergingConditionalFormats') clip = { ...clip, objects: undefined }
      base('all')
      if (what === 'allAndColumnWidths') pasteWidths(wb, sheetId, clip, t)
      else {
        // Back to the rules that were there, with the copied ones added.
        wb.setSheetProp(sheetId, 'conditionalFormats', own)
        pasteFormats(wb, sheetId, clip.formats, t, true)
      }
      return
    }
    pasteCells(wb, sheet, clip, t, what, op, skip)
    if (what === 'all' || what === 'noBorders' || what === 'allMergingConditionalFormats' || what === 'allAndColumnWidths' || what === 'formats' || what === 'valuesAndFormats') {
      const formats = skip ? withoutBlanks(clip, clip.formats) : clip.formats
      if (formats || !skip) pasteFormats(wb, sheetId, formats, t, what === 'allMergingConditionalFormats' || skip)
    }
    if (what === 'all' || what === 'noBorders' || what === 'allMergingConditionalFormats' || what === 'allAndColumnWidths') {
      if (!skip) pasteValidations(wb, sheetId, clip.validations, t)
      pasteNotes(wb, sheetId, clip, t, skip, true)
    }
    if (what === 'allAndColumnWidths') pasteWidths(wb, sheetId, clip, t)
  }, origin)
  return t.area
}

const isBlank = (c: ClipboardCell | null) => !c || (c.formula === undefined && c.value === null)

/** With "skip blanks": a rule comes along when it lies on copied cells that are not blank. */
function withoutBlanks(clip: ClipboardData, rules: ClipRule<ConditionalFormat>[] | undefined): ClipRule<ConditionalFormat>[] | undefined {
  const kept = rules?.filter((r) => r.ranges.every((x) => {
    for (let i = x.start.row; i <= x.end.row; i++) for (let j = x.start.col; j <= x.end.col; j++) if (isBlank(clip.cells[i][j])) return false
    return true
  }))
  return kept?.length ? kept : undefined
}

function pasteCells(wb: Workbook, sheet: Sheet, clip: ClipboardData, t: PasteTiles, what: PasteWhat, op: PasteOperation, skip: boolean): void {
  const engine = wb.engine
  // Targets are read while others are written: a copy pasted over itself works from the snapshot.
  for (const { src, i, j, row, col } of placedCells(clip, t)) {
    if (skip && isBlank(src)) continue
    const existing = sheet.cells.peek(row * MAX_COLS + col)
    let styleId = existing?.styleId
    const srcStyle = src?.styleId ?? 0
    if (what === 'all' || what === 'allMergingConditionalFormats' || what === 'allAndColumnWidths' || what === 'formats' || what === 'valuesAndFormats') styleId = wb.ownStyleId(sheet, row, col, srcStyle) || undefined
    else if (what === 'noBorders') styleId = wb.ownStyleId(sheet, row, col, srcStyle ? wb.styles.intern({ ...wb.styles.get(srcStyle), border: undefined }) : 0) || undefined
    else if (what === 'formulasAndNumberFormats' || what === 'valuesAndNumberFormats') {
      const nf = wb.styles.get(srcStyle).numberFormat
      const own = wb.styles.get(sheet.styleIdAt(row, col))
      if ((own.numberFormat ?? 'General') !== (nf ?? 'General')) styleId = wb.ownStyleId(sheet, row, col, wb.styles.intern({ ...own, numberFormat: nf })) || undefined
    }
    let content: Pick<CellData, 'value' | 'formula'> | null = null
    if (CONTENTS.has(what)) {
      let formula = VALUES.has(what) ? undefined : src?.formula
      if (formula !== undefined && engine) formula = engine.translateFormula(formula, clipAddress(clip, i, j), { row, col })
      const source = { value: formula !== undefined ? null : (src?.value ?? null), formula }
      content = op === 'none' ? source : combine(op, existing, source)
    }
    const data: CellData = content ? { value: content.value } : { value: existing?.formula !== undefined ? null : (existing?.value ?? null) }
    const formula = content ? content.formula : existing?.formula
    if (formula !== undefined) data.formula = formula
    if (!content && existing?.arrayRange) data.arrayRange = existing.arrayRange
    if (content && op !== 'none' && existing?.arrayRange && rangeSize(existing.arrayRange).rows * rangeSize(existing.arrayRange).cols > 1) throw partOfArray(existing)
    if (styleId) data.styleId = styleId
    if (!existing && data.value === null && data.formula === undefined && !styleId) continue
    wb.setCell(sheet.id, row, col, data.value === null && data.formula === undefined && !styleId ? undefined : data)
  }
}

/** The copied notes; the pasted area's own notes go (blank cells keep theirs when blanks are skipped). */
function pasteNotes(wb: Workbook, sheetId: string, clip: ClipboardData, t: PasteTiles, skip: boolean, links = false): void {
  if (!skip) {
    clearRange(wb, sheetId, t.area, 'comments')
    if (links) clearRange(wb, sheetId, t.area, 'hyperlinks')
  }
  const copied = commentCopier(wb)
  for (const n of clip.notes ?? []) {
    for (let tr = 0; tr < t.tilesR; tr++) for (let tc = 0; tc < t.tilesC; tc++) {
      const row = t.start.row + tr * t.h + (t.transpose ? n.col : n.row)
      const col = t.start.col + tc * t.w + (t.transpose ? n.row : n.col)
      if (row >= MAX_ROWS || col >= MAX_COLS) continue
      if (n.comment) wb.setComment(sheetId, row, col, copied(n.comment, sheetId, row, col))
      if (links && n.link) wb.setHyperlink(sheetId, row, col, { ...n.link })
    }
  }
}

/** Paste Link: one copied cell gives =$A$1, more give relative references; blanks link too. */
export function pasteLink(wb: Workbook, sheetId: string, dest: RangeAddress, clip: ClipboardData, opts?: CmdOpts): RangeAddress {
  const sheet = wb.getSheet(sheetId)!
  const from = wb.getSheet(clip.sourceSheetId)
  if (!from) throw new Error('The copied sheet no longer exists.')
  const t = tilesOf(dest, clip, false)
  assertWholeArrays(sheet, t.area)
  const prefix = from.id === sheetId ? '' : quoteSheetName(from.name) + '!'
  const single = clip.cells.length === 1 && clip.cells[0].length === 1
  wb.transact(opts?.label ?? 'Paste Link', () => {
    for (const { i, j, row, col } of placedCells(clip, t)) {
      const a = clipAddress(clip, i, j)
      const styleId = sheet.cells.peek(row * MAX_COLS + col)?.styleId
      wb.setCell(sheetId, row, col, { value: null, formula: prefix + formatAddress(a, single, single), ...(styleId ? { styleId } : {}) })
    }
  }, opts?.origin ?? 'user')
  return t.area
}

// ---------------------------------------------------------------------------
// What a copy takes
// ---------------------------------------------------------------------------

/** Rows of `range` that no filter hides, or undefined when that is all of them. Rows hidden by hand are copied. */
export function unfilteredRows(sheet: Sheet, range: RangeAddress): number[] | undefined {
  if (!sheet.hiddenRows.size && sheet.props.hiddenFrom === undefined) return undefined
  const spans: [number, number][] = []
  const af = sheet.props.autoFilter
  if (af && Object.keys(af.columns).length) spans.push([af.range.start.row + 1, af.range.end.row])
  const adv = sheet.props.advancedFilter?.range
  if (adv) spans.push([adv.start.row + 1, adv.end.row])
  for (const t of sheet.props.tables) {
    const body = tableDataRange(t)
    if (body && Object.keys(t.filter?.columns ?? {}).length) spans.push([tableAutoFilter(t).range.start.row + 1, body.end.row])
  }
  if (!spans.length) return undefined
  const out: number[] = []
  for (let r = range.start.row; r <= range.end.row; r++) if (!sheet.hiddenRows.has(r) || !spans.some(([a, b]) => r >= a && r <= b)) out.push(r)
  return out.length === range.end.row - range.start.row + 1 ? undefined : out
}

/** The rows and columns several blocks have in common; null when they do not form one grid. */
export function gridOfRanges(ranges: RangeAddress[]): { range: RangeAddress; rows: number[]; cols: number[] } | null {
  const rowSet = new Set<number>(), colSet = new Set<number>()
  const seen = new Set<string>()
  let area = 0
  for (const r of ranges) {
    const key = `${r.start.row},${r.start.col},${r.end.row},${r.end.col}`
    if (seen.has(key)) continue
    seen.add(key)
    for (let i = r.start.row; i <= r.end.row; i++) rowSet.add(i)
    for (let i = r.start.col; i <= r.end.col; i++) colSet.add(i)
    area += (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1)
  }
  if (area !== rowSet.size * colSet.size) return null
  // Equal areas can still hide an overlap that makes up for a hole.
  const list = [...ranges]
  for (let i = 0; i < Math.min(list.length, 2000); i++) for (let j = i + 1; j < Math.min(list.length, 2000); j++) {
    const a = list[i], b = list[j]
    if (a.start.row <= b.end.row && b.start.row <= a.end.row && a.start.col <= b.end.col && b.start.col <= a.end.col && !(a.start.row === b.start.row && a.end.row === b.end.row && a.start.col === b.start.col && a.end.col === b.end.col)) return null
  }
  const rows = [...rowSet].sort((a, b) => a - b), cols = [...colSet].sort((a, b) => a - b)
  return { range: { start: { row: rows[0], col: cols[0] }, end: { row: rows[rows.length - 1], col: cols[cols.length - 1] } }, rows, cols }
}

export const MULTI_COPY_ERROR = "This action won't work on multiple selections."

/** Copy one or several selected blocks, without the rows a filter hides. */
export function copyRanges(wb: Workbook, sheetId: string, ranges: RangeAddress[]): ClipboardData {
  const sheet = wb.getSheet(sheetId)!
  if (ranges.length === 1) return snapshotRange(wb, sheetId, ranges[0], { rows: unfilteredRows(sheet, ranges[0]) })
  const grid = gridOfRanges(ranges)
  if (!grid) throw new Error(MULTI_COPY_ERROR)
  const shown = unfilteredRows(sheet, grid.range)
  const keep = shown && new Set(shown)
  return snapshotRange(wb, sheetId, grid.range, { rows: keep ? grid.rows.filter((r) => keep.has(r)) : grid.rows, cols: grid.cols })
}

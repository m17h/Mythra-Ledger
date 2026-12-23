/** Formatting of parts of a cell's text. Model: model/richText.ts. */
import { cellKey } from '../model/address'
import type { FrozenStyle } from '../model/styles'
import type { CellStyle, CellValue, FontStyle, RichRun } from '../model/types'
import type { Workbook } from '../model/workbook'
import { formatRuns, runsOf, spliceRuns, tidyRuns, withRuns, type Runs } from '../model/richText'
import { setCellInput, type CmdOpts } from './index'

/** The runs of a cell; undefined for plain text and everything that is not text. */
export function cellRuns(wb: Workbook, sheetId: string, row: number, col: number): Runs | undefined {
  if (!wb.styles.hasRich) return undefined
  const cell = wb.getSheet(sheetId)?.cells.peek(cellKey(row, col))
  return cell && runsOf(wb.styles.get(cell.styleId), cell.value, cell.formula)
}

/** Give the text a cell holds these runs (none: plain). No effect on anything but text. */
function putRuns(wb: Workbook, sheetId: string, row: number, col: number, runs: Runs | undefined): void {
  const sheet = wb.getSheet(sheetId)!
  const cell = sheet.cells.peek(cellKey(row, col))
  if (!cell || cell.formula !== undefined || typeof cell.value !== 'string') return
  const style = wb.styles.get(sheet.styleIdAt(row, col))
  const phonetic = style.rich?.phonetic && runsOf(style, cell.value) ? style.rich.phonetic : undefined
  wb.setCellStyleId(sheetId, row, col, wb.styles.intern(withRuns(style, cell.value, runs, phonetic)))
}

/** The style of a cell after `raw` was typed with formatting in it and became `value`. */
export function typedStyle(style: FrozenStyle, raw: string, value: CellValue, runs: Runs): FrozenStyle | CellStyle {
  if (typeof value !== 'string') {
    // A number has one look: that of what was typed, if it was one.
    const all = tidyRuns(runs, raw.length)
    return all.length === 1 && all[0].font ? { ...style, font: all[0].font } : style
  }
  // An apostrophe that marks text is typed, but not part of the value.
  const quoted = raw.length === value.length + 1 && raw[0] === "'"
  return withRuns(style, value, quoted ? spliceRuns(runs, raw.length, 0, 1, 0) : runs, runsOf(style, value) && style.rich?.phonetic)
}

/** Type `raw` into a cell, with formatting inside the text. `runs` count characters of `raw`. */
export function setCellRich(wb: Workbook, sheetId: string, row: number, col: number, raw: string, runs: Runs | undefined, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Edit cell', () => {
    setCellInput(wb, sheetId, row, col, raw, opts)
    const cell = runs && wb.getSheet(sheetId)!.cells.peek(cellKey(row, col))
    if (!cell || cell.formula !== undefined) return
    const style = wb.styles.get(wb.getSheet(sheetId)!.styleIdAt(row, col))
    const next = typedStyle(style, raw, cell.value, runs)
    if (next !== style) wb.setCellStyleId(sheetId, row, col, wb.styles.intern(next))
  }, opts?.origin ?? 'user')
}

export interface TextPart { start: number; length?: number; font: FontStyle }

/** Change the font of parts of the text a cell already holds. */
export function formatCellText(wb: Workbook, sheetId: string, row: number, col: number, parts: TextPart[], opts?: CmdOpts): void {
  const cell = wb.getSheet(sheetId)?.cells.peek(cellKey(row, col))
  if (!cell || cell.formula !== undefined || typeof cell.value !== 'string' || !cell.value) throw new Error('Only text can have formatting for single characters, not numbers or formulas')
  const text = cell.value, font = wb.styles.get(wb.getSheet(sheetId)!.styleIdAt(row, col)).font
  let runs: RichRun[] | Runs | undefined = cellRuns(wb, sheetId, row, col)
  for (const p of parts) {
    const end = Math.min(text.length, p.start + (p.length ?? text.length))
    if (p.start < 0 || p.start >= end) throw new Error(`Characters ${p.start} to ${end} are outside the text (${text.length} characters)`)
    runs = formatRuns(runs, text.length, p.start, end, p.font, font)
  }
  wb.transact(opts?.label ?? 'Format text', () => putRuns(wb, sheetId, row, col, runs), opts?.origin ?? 'user')
}

/** Keep the runs of a text while pieces of it are replaced ([start, end) -> length of the replacement, in order). */
export function runsAfterEdits(runs: Runs, length: number, edits: { start: number; end: number; inserted: number }[]): RichRun[] {
  let out: Runs = runs, shift = 0
  for (const e of edits) {
    out = spliceRuns(out, length, e.start + shift, e.end + shift, e.inserted)
    length += e.inserted - (e.end - e.start)
    shift += e.inserted - (e.end - e.start)
  }
  return out as RichRun[]
}


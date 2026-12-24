/** The Quick Analysis button of a selection: formats, totals and sparklines for it in one step. */
import { formatAddress, formatRange, MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import { currentRegion } from '../model/region'
import { guessLayout } from '../charts/fromRange'
import type { CellStyle, ConditionalFormatRule, SparklineType } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { assertWholeArrays } from './arrays'
import { formatRange as styleRange, setSheetProps, type CmdOpts } from './index'
import { absoluteRef } from './names'
import { addSparklines } from './sparklines'
import { createTable } from './tables'

export type QuickFormat = 'dataBar' | 'colorScale' | 'iconSet' | 'greaterThan' | 'top10' | 'containsText' | 'duplicate' | 'unique' | 'clear'
export type QuickTotal = 'sum' | 'average' | 'count' | 'percent' | 'running'

export interface QuickInfo {
  /** The part of the selection with data, without its headings and labels. */
  data: RangeAddress
  header: boolean
  labels: boolean
  /** Mostly numbers, or text? Decides which formats are offered. */
  numeric: boolean
  /** The middle value, offered for Greater Than. */
  middle: number
}

/** What a selection holds; null when there is nothing to analyze. */
export function quickInfo(wb: Workbook, sheetId: string, range: RangeAddress): QuickInfo | null {
  const sheet = wb.getSheet(sheetId), used = sheet?.cells.bounds()
  if (!sheet || !used) return null
  const r = { start: { row: Math.max(range.start.row, used.start.row), col: Math.max(range.start.col, used.start.col) }, end: { row: Math.min(range.end.row, used.end.row), col: Math.min(range.end.col, used.end.col) } }
  if (r.start.row > r.end.row || r.start.col > r.end.col || (r.start.row === r.end.row && r.start.col === r.end.col)) return null
  const { headerRow, labelCol } = guessLayout(sheet, r)
  let data = { start: { row: r.start.row + (headerRow ? 1 : 0), col: r.start.col + (labelCol ? 1 : 0) }, end: r.end }, header = headerRow, labels = labelCol
  const numbers: number[] = []
  let texts = 0, seen = 0
  const count = () => { for (let row = data.start.row; row <= data.end.row && seen < 100_000; row++) for (let col = data.start.col; col <= data.end.col; col++, seen++) { const v = sheet.getValue(row, col); if (typeof v === 'number') numbers.push(v); else if (v !== null) texts++ } }
  count()
  // Text only: every cell is data.
  if (!numbers.length && (header || labels)) { data = r; header = labels = false; texts = seen = 0; count() }
  if (!numbers.length && !texts) return null
  numbers.sort((a, b) => a - b)
  return { data, header, labels, numeric: numbers.length > 0 && numbers.length >= texts, middle: numbers.length ? numbers[Math.floor(numbers.length / 2)] : 0 }
}

/** The data around one cell. */
export function quickRegion(wb: Workbook, sheetId: string, at: CellAddress): RangeAddress | null {
  const sheet = wb.getSheet(sheetId)
  return sheet ? currentRegion(sheet, at) : null
}

const need = (wb: Workbook, sheetId: string, range: RangeAddress): QuickInfo => {
  const q = quickInfo(wb, sheetId, range)
  if (!q) throw new Error('Select at least two cells with data.')
  return q
}
const LIGHT_RED: CellStyle = { font: { color: '#9C0006' }, fill: { color: '#FFC7CE' } }

/** `value`: the limit of Greater Than, the text of Text Contains. */
export function quickFormat(wb: Workbook, sheetId: string, range: RangeAddress, kind: QuickFormat, value?: string, opts?: CmdOpts): void {
  const { data } = need(wb, sheetId, range), sheet = wb.getSheet(sheetId)!, list = sheet.props.conditionalFormats
  const meets = (r: RangeAddress) => r.start.row <= data.end.row && r.end.row >= data.start.row && r.start.col <= data.end.col && r.end.col >= data.start.col
  if (kind === 'clear') return setSheetProps(wb, sheetId, { conditionalFormats: list.filter((c) => !c.ranges.some(meets)) }, { label: 'Clear rules', ...opts })
  if ((kind === 'greaterThan' || kind === 'containsText') && !value?.trim()) throw new Error(kind === 'greaterThan' ? 'Type a number to compare with.' : 'Type the text to look for.')
  const rule: ConditionalFormatRule =
    kind === 'dataBar' ? { type: 'dataBar', color: '#638EC6', gradient: true }
    : kind === 'colorScale' ? { type: 'colorScale', colors: ['#F8696B', '#FFEB84', '#63BE7B'], stops: ['min', 'percentile:50', 'max'] }
    : kind === 'iconSet' ? { type: 'iconSet', iconSet: '3Arrows' }
    : kind === 'greaterThan' ? { type: 'cellIs', operator: 'greaterThan', values: [value!.trim()], style: LIGHT_RED }
    : kind === 'top10' ? { type: 'top10', rank: 10, percent: true, style: LIGHT_RED }
    : kind === 'containsText' ? { type: 'containsText', operator: 'contains', text: value!, style: LIGHT_RED }
    : { type: 'duplicateValues', ...(kind === 'unique' ? { unique: true } : {}), style: LIGHT_RED }
  setSheetProps(wb, sheetId, { conditionalFormats: [...list, { id: newId('cf'), ranges: [data], rules: [rule], priority: Math.max(0, ...list.map((c) => c.priority)) + 1 }] }, { label: 'Conditional formatting', ...opts })
}

const LABEL: Record<QuickTotal, string> = { sum: 'Sum', average: 'Average', count: 'Count', percent: '% Total', running: 'Running Total' }

/** Totals in the row below or the column to the right. Returns the range they fill. */
export function quickTotals(wb: Workbook, sheetId: string, range: RangeAddress, kind: QuickTotal, where: 'below' | 'right', opts?: CmdOpts & { overwrite?: boolean }): RangeAddress {
  const { data, header, labels } = need(wb, sheetId, range), sheet = wb.getSheet(sheetId)!, below = where === 'below'
  const at = (below ? data.end.row : data.end.col) + 1
  if (at >= (below ? MAX_ROWS : MAX_COLS)) throw new Error('There is no room for the totals.')
  const from = below ? data.start.col : data.start.row, to = below ? data.end.col : data.end.row
  const cell = (i: number) => (below ? { row: at, col: i } : { row: i, col: at })
  const out: RangeAddress = { start: cell(from - ((below ? labels : header) ? 1 : 0)), end: cell(to) }
  for (let row = out.start.row; row <= out.end.row; row++) for (let col = out.start.col; col <= out.end.col; col++) if (!opts?.overwrite && sheet.getCell(row, col) && (sheet.getValue(row, col) !== null || sheet.getCell(row, col)?.formula !== undefined)) throw new Error(`There is data in ${formatRange(out)}. Clear these cells first.`)
  assertWholeArrays(sheet, out)
  const line = (i: number): RangeAddress => (below ? { start: { row: data.start.row, col: i }, end: { row: data.end.row, col: i } } : { start: { row: i, col: data.start.col }, end: { row: i, col: data.end.col } })
  const abs = (a: string) => a.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
  const formula = (i: number) => {
    const r = formatRange(line(i))
    if (kind === 'percent') return `SUM(${r})/SUM(${abs(formatRange(data))})`
    if (kind === 'running') return `SUM(${abs(formatAddress(data.start))}:${formatAddress(line(i).end)})`
    return `${kind === 'sum' ? 'SUM' : kind === 'average' ? 'AVERAGE' : 'COUNT'}(${r})`
  }
  wb.transact(opts?.label ?? LABEL[kind], () => {
    for (let i = from; i <= to; i++) {
      const { row, col } = cell(i), src = below ? wb.styles.get(sheet.styleIdAt(data.end.row, i)).numberFormat : wb.styles.get(sheet.styleIdAt(i, data.end.col)).numberFormat
      const numberFormat = kind === 'percent' ? '0.00%' : kind === 'count' ? undefined : src
      const styleId = wb.styles.apply(sheet.cells.styleIdOf(row, col), { font: { bold: true }, ...(numberFormat ? { numberFormat } : {}) })
      wb.setCell(sheetId, row, col, { value: null, formula: formula(i), styleId })
    }
    if (below ? labels : header) {
      const { row, col } = cell(from - 1)
      wb.setCell(sheetId, row, col, { value: LABEL[kind], ...(sheet.cells.styleIdOf(row, col) ? { styleId: sheet.cells.styleIdOf(row, col) } : {}) })
      styleRange(wb, sheetId, { start: { row, col }, end: { row, col } }, { font: { bold: true } }, opts)
    }
  }, opts?.origin ?? 'user')
  return out
}

/** What Quick Analysis can show before it is chosen (charts have a picture of their own). */
export type QuickLook =
  | { show: 'format'; kind: QuickFormat; value?: string }
  | { show: 'totals'; kind: QuickTotal; where: 'below' | 'right' }
  | { show: 'sparklines'; type: SparklineType }
  | { show: 'table' }
/** More cells than this are not shown beforehand: pointing at something must stay quick. */
export const QUICK_LOOK_CELLS = 100_000

/** Show on the sheet what a choice would do, until endQuickLook or the next change (Workbook.tryOut). False: there is nothing to show. */
export function quickLook(wb: Workbook, sheetId: string, range: RangeAddress, look: QuickLook): boolean {
  wb.endTrial()
  const q = quickInfo(wb, sheetId, range)
  if (!q || (q.data.end.row - q.data.start.row + 1) * (q.data.end.col - q.data.start.col + 1) > QUICK_LOOK_CELLS) return false
  try {
    wb.tryOut(() => {
      if (look.show === 'format') quickFormat(wb, sheetId, range, look.kind, look.value)
      else if (look.show === 'totals') quickTotals(wb, sheetId, range, look.kind, look.where)
      else if (look.show === 'sparklines') quickSparklines(wb, sheetId, range, look.type)
      else createTable(wb, sheetId, range, { headers: q.header })
    })
    return true
  } catch {
    return false // what does not work here says so when it is chosen
  }
}
export function endQuickLook(wb: Workbook): void {
  wb.endTrial()
}

/** One sparkline per row, in the column to the right. */
export function quickSparklines(wb: Workbook, sheetId: string, range: RangeAddress, type: SparklineType, opts?: CmdOpts): void {
  const { data } = need(wb, sheetId, range), col = data.end.col + 1
  if (col >= MAX_COLS) throw new Error('There is no room for the sparklines.')
  addSparklines(wb, sheetId, type, absoluteRef(wb, sheetId, data), { start: { row: data.start.row, col }, end: { row: data.end.row, col } }, opts)
}

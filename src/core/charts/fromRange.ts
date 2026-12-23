/**
 * Build chart series from a selected block of cells the way Excel's Insert › Chart does:
 * header row → series names, text first column → categories, series by columns when the block
 * has at least as many rows as columns. Also suggests a chart type and finds a chart's data range.
 * Pure TS (no DOM) — unit tested.
 */
import { formatAddress, parseSheetRange, quoteSheetName, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { CellValue, ChartDef, ChartSeries, ChartType } from '../model/types'
import type { Workbook } from '../model/workbook'
import { isDateFormat } from '../commands/fill'
import { ONE_SERIES, typeDefaults } from './variants'

export interface SeriesLayout {
  /** true = each column is a series (Excel "Series in Columns"). */
  byColumns: boolean
  /** First row holds series names (when byColumns) / category labels (when by rows). */
  headerRow: boolean
  /** First column holds category labels (when byColumns) / series names (when by rows). */
  labelCol: boolean
  /** Number of label columns when there are several (levels of categories); only with byColumns. */
  labelCols?: number
}

const isText = (v: CellValue | undefined) => typeof v === 'string' && v !== ''
const isBlank = (v: CellValue | undefined) => v === null || v === undefined || v === ''

/** Excel's guess of how a block is laid out. */
export function guessLayout(sheet: Sheet, r: RangeAddress): SeriesLayout {
  const rows = r.end.row - r.start.row + 1
  const cols = r.end.col - r.start.col + 1
  const v = (row: number, col: number) => sheet.getCell(row, col)?.value
  let headerRow = false
  if (rows > 1) for (let c = r.start.col; c <= r.end.col; c++) if (isText(v(r.start.row, c))) headerRow = true
  let labelCol = false
  if (cols > 1) {
    for (let row = r.start.row + (headerRow ? 1 : 0); row <= r.end.row; row++) if (isText(v(row, r.start.col))) labelCol = true
    // Blank top-left corner over a header row: the first column is labels (years, dates, ...).
    if (!labelCol && headerRow && isBlank(v(r.start.row, r.start.col))) labelCol = true
  }
  const dataRows = rows - (headerRow ? 1 : 0)
  const dataCols = cols - (labelCol ? 1 : 0)
  // More columns of text beside the first: levels of the categories.
  const bodyRow = r.start.row + (headerRow ? 1 : 0), last = Math.min(r.end.row, bodyRow + 999)
  let labels = 1
  if (labelCol) for (let c = r.start.col + 1; c < r.end.col; c++) {
    let text = false, other = false
    for (let row = bodyRow; row <= last && !other; row++) { const x = v(row, c); if (isText(x)) text = true; else if (!isBlank(x)) other = true }
    if (!text || other) break
    labels++
  }
  if (labels > 1 && dataRows >= cols - labels) return { byColumns: true, headerRow, labelCol, labelCols: labels }
  return { byColumns: dataRows >= dataCols, headerRow, labelCol }
}

function ref(sheetName: string, r: RangeAddress): string {
  const a = formatAddress(r.start, true, true)
  const b = formatAddress(r.end, true, true)
  return `${quoteSheetName(sheetName)}!${a === b ? a : `${a}:${b}`}`
}

/** Series definitions for a block. Scatter/bubble use the first data column/row as X values. */
export function seriesFromRange(sheet: Sheet, r: RangeAddress, type: ChartType, layout: SeriesLayout = guessLayout(sheet, r)): ChartSeries[] {
  const { byColumns, headerRow, labelCol } = layout
  const labels = byColumns && labelCol ? Math.min(layout.labelCols ?? 1, r.end.col - r.start.col) : 1
  // Normalize to "lines" (series) and "points" along the other axis.
  const lineStart = byColumns ? r.start.col + (labelCol ? labels : 0) : r.start.row + (headerRow ? 1 : 0)
  const lineEnd = byColumns ? r.end.col : r.end.row
  const ptStart = byColumns ? r.start.row + (headerRow ? 1 : 0) : r.start.col + (labelCol ? 1 : 0)
  const ptEnd = byColumns ? r.end.row : r.end.col
  if (lineStart > lineEnd || ptStart > ptEnd) return []
  const span = (line: number): RangeAddress =>
    byColumns ? { start: { row: ptStart, col: line }, end: { row: ptEnd, col: line } } : { start: { row: line, col: ptStart }, end: { row: line, col: ptEnd } }
  const nameCell = (line: number) => {
    if (byColumns ? !headerRow : !labelCol) return undefined
    return ref(sheet.name, byColumns ? { start: { row: r.start.row, col: line }, end: { row: r.start.row, col: line } } : { start: { row: line, col: r.start.col }, end: { row: line, col: r.start.col } })
  }
  const hasCats = byColumns ? labelCol : headerRow
  const categories = hasCats
    ? ref(sheet.name, byColumns ? { start: { row: ptStart, col: r.start.col }, end: { row: ptEnd, col: r.start.col + labels - 1 } } : { start: { row: r.start.row, col: ptStart }, end: { row: r.start.row, col: ptEnd } })
    : undefined
  const xy = type === 'scatter' || type === 'bubble'
  const out: ChartSeries[] = []
  if (xy) {
    // Excel: with labels the label column/row is X; otherwise the first data line is X.
    let xRef = categories
    let first = lineStart
    if (!xRef && lineEnd > lineStart) {
      xRef = ref(sheet.name, span(lineStart))
      first = lineStart + 1
    }
    const step = type === 'bubble' ? 2 : 1
    for (let line = first; line <= lineEnd; line += step) {
      const s: ChartSeries = { values: ref(sheet.name, span(line)), name: nameCell(line) }
      if (xRef) s.xValues = xRef
      if (type === 'bubble') {
        if (line + 1 <= lineEnd) s.sizes = ref(sheet.name, span(line + 1))
        else s.sizes = s.values
      }
      out.push(s)
    }
    return out
  }
  for (let line = lineStart; line <= lineEnd; line++) {
    const s: ChartSeries = { values: ref(sheet.name, span(line)) }
    const name = nameCell(line)
    if (name) s.name = name
    if (categories) s.categories = categories
    out.push(s)
  }
  return out
}

/** Excel-like "Recommended Charts" first pick for a block. */
export function recommendType(wb: Workbook, sheet: Sheet, r: RangeAddress): ChartType {
  const layout = guessLayout(sheet, r)
  const dataRows = r.end.row - r.start.row + 1 - (layout.headerRow ? 1 : 0)
  const dataCols = r.end.col - r.start.col + 1 - (layout.labelCol ? 1 : 0)
  const points = layout.byColumns ? dataRows : dataCols
  if (layout.byColumns && layout.labelCol) {
    // Date categories → line
    const row = r.start.row + (layout.headerRow ? 1 : 0)
    const c = sheet.getCell(row, r.start.col)
    const fmt = wb.styles.get(sheet.styleIdAt(row, r.start.col)).numberFormat
    if (typeof c?.value === 'number' && isDateFormat(fmt)) return 'line'
  }
  if (!layout.labelCol && !layout.headerRow && dataCols === 2 && dataRows > 2) return 'scatter'
  if (!layout.labelCol && layout.headerRow && dataCols === 2 && dataRows > 2) {
    // Two numeric columns with headers but no labels: x/y data.
    const top = sheet.getCell(r.start.row + 1, r.start.col)?.value
    if (typeof top === 'number') return 'scatter'
  }
  if (points > 24) return 'line'
  return 'column'
}

export const DEFAULT_CHART_W = 480
export const DEFAULT_CHART_H = 288

/** Chart definition (minus id/anchor) for a block. */
export function chartFromRange(wb: Workbook, sheet: Sheet, r: RangeAddress, type?: ChartType, opts: Partial<SeriesLayout> = {}): Omit<ChartDef, 'id' | 'anchor'> {
  const t = type ?? recommendType(wb, sheet, r)
  const layout = { ...guessLayout(sheet, r), ...opts }
  const plotType: ChartType = t === 'combo' ? 'column' : t
  let series = seriesFromRange(sheet, r, plotType, layout)
  if (ONE_SERIES.has(t)) series = series.slice(0, 1)
  const def: Omit<ChartDef, 'id' | 'anchor'> = { type: t, series, ...typeDefaults(t, series) }
  if (t === 'combo' && series.length > 1) series.forEach((s, i) => (s.chartType = i === series.length - 1 ? 'line' : 'column'))
  return def
}

/** Bounding block of all of a chart's references when they live on one sheet. */
export function chartDataRange(chart: ChartDef): { sheet?: string; range: RangeAddress } | null {
  let sheet: string | undefined
  let box: RangeAddress | null = null
  let mixed = false
  const add = (text: string | undefined) => {
    if (!text) return
    const p = parseSheetRange(text.replace(/^=/, ''))
    if (!p) return
    if (box && (p.sheet ?? '') !== (sheet ?? '')) mixed = true
    sheet = p.sheet
    box = box
      ? {
          start: { row: Math.min(box.start.row, p.range.start.row), col: Math.min(box.start.col, p.range.start.col) },
          end: { row: Math.max(box.end.row, p.range.end.row), col: Math.max(box.end.col, p.range.end.col) }
        }
      : p.range
  }
  for (const s of chart.series) {
    add(s.values)
    add(s.categories)
    add(s.xValues)
    add(s.sizes)
    if (s.name && /!|^\$?[A-Z]{1,3}\$?\d+$/.test(s.name)) add(s.name)
  }
  if (!box || mixed) return null
  return { sheet, range: box }
}

/** Does the chart plot its series by columns? (Used by Switch Row/Column.) */
export function seriesByColumns(chart: ChartDef): boolean {
  const first = chart.series[0]
  const p = first && parseSheetRange(first.values.replace(/^=/, ''))
  if (!p) return true
  return p.range.start.col === p.range.end.col
}

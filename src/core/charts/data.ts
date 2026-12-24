/**
 * Resolve a chart's series references against the live workbook: values, category labels and
 * the source number formats (axes and data labels are "linked to source" like Excel).
 * Hidden rows/columns are skipped (Excel's default "plot visible cells only").
 * Pure TS (no DOM) — unit tested.
 */
import { parseSheetRange, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { CellValue, ChartDef, ChartType } from '../model/types'
import { isError } from '../model/types'
import type { Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import type { ThemeColors } from '../model/theme'
import { isDateFormat } from '../commands/fill'
import { chartColor, chartTheme } from './colors'
import { autoColor } from './palette'
import { fieldButtons, pivotPlot, type FieldButton } from './pivotChart'
import type { AxisId } from './types'

/** Hard cap on points read per reference (keeps huge accidental ranges responsive). */
export const MAX_POINTS = 100_000

export interface RefCells {
  values: CellValue[]
  formats: (string | undefined)[]
  /** Visible rows × columns the values came from (one area read in reading order). */
  shape?: [number, number]
}

export interface SeriesData {
  name: string
  values: (number | null)[]
  xValues?: (number | null)[]
  sizes?: (number | null)[]
  color: string
  /** Effective plot type (differs from the chart type in combo charts). */
  type: ChartType
  secondary: boolean
  /** Position in ChartDef.series (default: the position here). */
  index?: number
  /** Number format of the series' own values. */
  format?: string
  /** Custom error amounts, one entry per ErrorBars of the series. */
  errors?: ({ plus: (number | null)[]; minus: (number | null)[] } | null)[]
  /** Texts of "Value From Cells" labels. */
  labelTexts?: string[]
}

export interface ChartData {
  categories: string[]
  series: SeriesData[]
  /** Number format of the first numeric value (value axis + data labels). */
  valueFormat?: string
  /** Number format of the first numeric x value (scatter/bubble x axis). */
  xFormat?: string
  /** True when categories are numbers/dates (used only for label formatting). */
  numericCategories: boolean
  /** Outer levels of multi-level categories, outermost first ('' = same as before). */
  levels?: string[][]
  /** Date serials when every category is a date, and the format of the labels. */
  dates?: (number | null)[]
  categoryFormat?: string
  /** Theme colours of the workbook, for the colours of ChartDef. */
  theme?: ThemeColors
  /** Titles read from cells. */
  titles?: { chart?: string } & Partial<Record<AxisId, string>>
  /** PivotChart: field buttons, and the PivotTable's place. */
  pivot?: { id: string; sheetId: string; name: string; buttons: FieldButton[]; missing?: boolean }
}

function clipToUsed(sheet: Sheet, r: RangeAddress): RangeAddress {
  // Whole-column / whole-row references would otherwise read a million empty cells.
  const big = (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1) > MAX_POINTS * 4
  if (!big) return r
  const used = sheet.usedRange()
  if (!used) return { start: r.start, end: r.start }
  return {
    start: r.start,
    end: { row: Math.min(r.end.row, Math.max(r.start.row, used.end.row)), col: Math.min(r.end.col, Math.max(r.start.col, used.end.col)) }
  }
}

/** Read the cells of a reference like "Sheet1!$B$2:$B$10" (or a defined name) in reading order. */
export function readRef(wb: Workbook, hostSheetId: string, ref: string | undefined, depth = 0, hidden = false): RefCells | null {
  if (!ref || depth > 4) return null
  const text = ref.trim().replace(/^=/, '')
  // Several areas in parentheses: one after the other.
  if (text.startsWith('(') && text.endsWith(')')) {
    const areas = splitAreas(text.slice(1, -1)).map((a) => readRef(wb, hostSheetId, a, depth + 1, hidden))
    if (areas.length > 1 && areas.every((a) => a)) return { values: areas.flatMap((a) => a!.values).slice(0, MAX_POINTS), formats: areas.flatMap((a) => a!.formats).slice(0, MAX_POINTS) }
  }
  const parsed = parseSheetRange(text)
  if (parsed) {
    const sheet = parsed.sheet ? wb.getSheetByName(parsed.sheet) : wb.getSheet(hostSheetId)
    if (!sheet) return null
    const r = clipToUsed(sheet, parsed.range)
    const values: CellValue[] = []
    const formats: (string | undefined)[] = []
    const cols: number[] = []
    for (let col = r.start.col; col <= r.end.col; col++) if (hidden || !sheet.hiddenCols.has(col)) cols.push(col)
    let rows = 0
    for (let row = r.start.row; row <= r.end.row && values.length < MAX_POINTS; row++) {
      if (!hidden && sheet.hiddenRows.has(row)) continue
      rows++
      for (const col of cols) {
        if (values.length >= MAX_POINTS) break
        const cell = sheet.getCell(row, col)
        values.push(cell?.value ?? null)
        const sid = sheet.styleIdAt(row, col)
        formats.push(wb.styles.get(sid).numberFormat)
      }
    }
    return { values, formats, shape: [rows, cols.length] }
  }
  // Defined name (workbook or host-sheet scope)
  const up = text.toUpperCase()
  const name = wb.names.find((n) => n.name.toUpperCase() === up && (!n.scopeSheetId || n.scopeSheetId === hostSheetId))
  if (name) return readRef(wb, name.scopeSheetId ?? hostSheetId, name.formula, depth + 1, hidden)
  // Any other expression: let the engine evaluate it (e.g. {1,2,3} or OFFSET(...)).
  try {
    const v = wb.engine?.evaluate(text, hostSheetId, { row: 0, col: 0 })
    if (v === undefined) return null
    const flat = Array.isArray(v) ? v.flat() : [v]
    return { values: flat.slice(0, MAX_POINTS), formats: flat.map(() => undefined) }
  } catch {
    return null
  }
}

/** "A!$A$1:$A$3,'B, C'!$B$1" at its commas outside quotes. */
function splitAreas(text: string): string[] {
  const out: string[] = []
  let quoted = false, from = 0
  for (let i = 0; i <= text.length; i++) {
    if (text[i] === "'") quoted = !quoted
    if (i < text.length && (text[i] !== ',' || quoted)) continue
    out.push(text.slice(from, i).trim())
    from = i + 1
  }
  return out
}

function toNumber(v: CellValue): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null
  if (v === null || v === '' || isError(v)) return null
  if (typeof v === 'boolean') return v ? 1 : 0
  // Excel plots text in a value range as zero.
  return 0
}

/** Series name: a reference to a cell is read live, anything else is literal text. */
export function seriesName(wb: Workbook, hostSheetId: string, name: string | undefined, index: number): string {
  if (name) {
    const t = name.trim().replace(/^=/, '')
    if (/!/.test(t) || /^\$?[A-Z]{1,3}\$?\d+$/.test(t)) {
      const cells = readRef(wb, hostSheetId, t)
      if (cells && cells.values.length) {
        const text = cells.values
          .map((v, i) => formatCellValue(v, cells.formats[i]).text)
          .filter(Boolean)
          .join(' ')
        if (text) return text
      }
    }
    return name
  }
  return `Series${index + 1}`
}

const COMBO_TYPES = new Set<ChartType>(['column', 'bar', 'line', 'area', 'scatter'])
/** Types whose series can move to the secondary axes. */
export const SECONDARY_TYPES = new Set<ChartType>(['column', 'bar', 'line', 'area', 'combo', 'scatter', 'bubble', 'stock'])

export function effectiveType(chart: ChartDef, index: number): ChartType {
  const own = chart.series[index]?.chartType
  if (chart.type === 'combo') {
    if (own && COMBO_TYPES.has(own)) return own
    return index === 0 ? 'column' : 'line'
  }
  // Volume of a stock chart.
  if (chart.type === 'stock' && own === 'column') return own
  return chart.type
}

interface Categories { labels: string[]; levels?: string[][]; dates?: (number | null)[]; format?: string; numeric: boolean }

/** Categories of a chart: labels, outer levels when the reference has several columns (or rows), dates. */
function readCategories(wb: Workbook, hostSheetId: string, ref: string, points: number, hidden: boolean): Categories | null {
  const cats = readRef(wb, hostSheetId, ref, 0, hidden)
  if (!cats) return null
  const text = (i: number) => formatCellValue(cats.values[i], cats.formats[i]).text
  const [rows, cols] = cats.shape ?? [1, 1]
  // Several columns beside a column of values: the last one is the label, the others group it.
  const down = cols > 1 && rows > 1 && (points === rows || points !== cols)
  if (rows > 1 && cols > 1) {
    const n = down ? rows : cols, depth = down ? cols : rows
    const lines = Array.from({ length: depth }, (_, l) => Array.from({ length: n }, (_, i) => (down ? i * cols + l : l * cols + i)))
    return { labels: lines[depth - 1].map(text), levels: lines.slice(0, -1).map((l) => l.map(text)), numeric: false }
  }
  const numeric = cats.values.length > 0 && cats.values.every((v) => typeof v === 'number' || v === null)
  const format = cats.formats[cats.values.findIndex((v) => typeof v === 'number')]
  const out: Categories = { labels: cats.values.map((_, i) => text(i)), numeric, format }
  if (numeric && isDateFormat(format) && cats.values.some((v) => v !== null)) out.dates = cats.values.map((v) => (typeof v === 'number' && v >= 0 ? v : null))
  return out
}

const refText = (wb: Workbook, hostSheetId: string, ref: string | undefined): string | undefined => {
  if (!ref) return undefined
  const c = readRef(wb, hostSheetId, ref)
  return c ? c.values.map((v, i) => formatCellValue(v, c.formats[i]).text).filter(Boolean).join(' ') : ''
}

export function resolveChartData(wb: Workbook, hostSheetId: string, chart: ChartDef): ChartData {
  const theme = chartTheme(wb), hidden = !!chart.plotHidden
  const plot = chart.pivot ? pivotPlot(wb, chart) : null
  if (plot) chart = { ...chart, series: plot.series.map((s, i) => ({ ...(chart.series[i] ?? {}), ...s.refs })) }
  const read = (ref: string | undefined) => readRef(wb, hostSheetId, ref, 0, hidden || !!plot)
  const numbers = (ref: string | undefined) => (read(ref)?.values ?? []).map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : null))
  let valueFormat: string | undefined, formatted = false
  let xFormat: string | undefined
  let cats: Categories | null = null
  const series: SeriesData[] = chart.series.map((s, i) => {
    const vals = read(s.values)
    const values = (vals?.values ?? []).map(toNumber)
    if (chart.blanks === 'zero') values.forEach((v, k) => { if (v === null && !isError(vals!.values[k])) values[k] = 0 })
    let format: string | undefined
    if (vals) {
      const k = vals.values.findIndex((v) => typeof v === 'number')
      if (k >= 0) format = vals.formats[k]
      // The axis takes the format of the first series that has numbers.
      if (k >= 0 && !formatted) { valueFormat = format; formatted = true }
    }
    const type = effectiveType(chart, i)
    if (!cats && s.categories && !plot) cats = readCategories(wb, hostSheetId, s.categories, values.length, hidden)
    const out: SeriesData = {
      name: seriesName(wb, hostSheetId, s.name, i),
      values,
      color: chartColor(s.color ?? autoColor(i, chart.palette), theme),
      type,
      secondary: !!s.secondaryAxis && SECONDARY_TYPES.has(chart.type)
    }
    if (format !== undefined) out.format = format
    if (s.xValues) {
      const xs = read(s.xValues)
      // Like Excel, text X values (month names, ...) plot at 1, 2, 3 … instead of all at zero.
      if (xs && xs.values.some((v) => typeof v === 'number')) {
        out.xValues = xs.values.map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : null))
        if (xFormat === undefined) {
          const k = xs.values.findIndex((v) => typeof v === 'number')
          if (k >= 0) xFormat = xs.formats[k]
        }
      }
    }
    if (s.sizes) out.sizes = (read(s.sizes)?.values ?? []).map(toNumber)
    if (s.errorBars?.some((e) => e.type === 'custom')) out.errors = s.errorBars.map((e) => (e.type === 'custom' ? { plus: numbers(e.plus), minus: numbers(e.minus) } : null))
    // A map can colour places by what they are called.
    if (chart.type === 'map' && vals?.values.some((v) => typeof v === 'string' && v)) out.labelTexts = vals.values.map((v, k) => formatCellValue(v, vals.formats[k]).text)
    if (s.labels && s.labels.cells) { const t = read(s.labels.cells); out.labelTexts = t?.values.map((v, k) => formatCellValue(v, t.formats[k]).text) ?? [] }
    return out
  })
  if (plot) cats = { labels: plot.levels[plot.levels.length - 1], levels: plot.levels.length > 1 ? plot.levels.slice(0, -1) : undefined, numeric: false }
  const c = cats as Categories | null
  const n = Math.max(0, ...series.map((s) => s.values.length))
  const filled = Array.from({ length: n }, (_, i) => c?.labels[i] ?? String(i + 1))
  const out: ChartData = { categories: filled, series, valueFormat, xFormat, numericCategories: !!c?.numeric, theme }
  if (c?.levels?.length) out.levels = c.levels.map((l) => filled.map((_, i) => l[i] ?? ''))
  if (c?.dates && chart.axes?.cat?.type !== 'text') out.dates = filled.map((_, i) => c.dates![i] ?? null)
  if (c?.format) out.categoryFormat = c.format
  const titles: NonNullable<ChartData['titles']> = {}
  if (chart.titleRef) titles.chart = refText(wb, hostSheetId, chart.titleRef)
  for (const id of ['cat', 'val', 'cat2', 'val2'] as const) if (chart.axes?.[id]?.titleRef) titles[id] = refText(wb, hostSheetId, chart.axes[id]!.titleRef)
  if (Object.keys(titles).length) out.titles = titles
  if (chart.pivot) out.pivot = plot
    ? { id: plot.pivot.id, sheetId: plot.sheet.id, name: plot.pivot.name, buttons: chart.pivot.buttons === false ? [] : fieldButtons(plot.pivot) }
    : { id: chart.pivot.id, sheetId: '', name: '', buttons: [], missing: true }
  return out
}

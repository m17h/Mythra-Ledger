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
import { seriesColor } from './palette'
import type { ThemeColors } from '../model/theme'

/** Hard cap on points read per reference (keeps huge accidental ranges responsive). */
export const MAX_POINTS = 100_000

export interface RefCells {
  values: CellValue[]
  formats: (string | undefined)[]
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
  /** Colours of the workbook's theme (point colours of pie charts come from them). */
  colors?: ThemeColors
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
export function readRef(wb: Workbook, hostSheetId: string, ref: string | undefined, depth = 0): RefCells | null {
  if (!ref || depth > 4) return null
  const text = ref.trim().replace(/^=/, '')
  const parsed = parseSheetRange(text)
  if (parsed) {
    const sheet = parsed.sheet ? wb.getSheetByName(parsed.sheet) : wb.getSheet(hostSheetId)
    if (!sheet) return null
    const r = clipToUsed(sheet, parsed.range)
    const values: CellValue[] = []
    const formats: (string | undefined)[] = []
    for (let row = r.start.row; row <= r.end.row && values.length < MAX_POINTS; row++) {
      if (sheet.hiddenRows.has(row)) continue
      for (let col = r.start.col; col <= r.end.col && values.length < MAX_POINTS; col++) {
        if (sheet.hiddenCols.has(col)) continue
        const cell = sheet.getCell(row, col)
        values.push(cell?.value ?? null)
        const sid = sheet.styleIdAt(row, col)
        formats.push(sid ? wb.styles.get(sid).numberFormat : undefined)
      }
    }
    return { values, formats }
  }
  // Defined name (workbook or host-sheet scope)
  const up = text.toUpperCase()
  const name = wb.names.find((n) => n.name.toUpperCase() === up && (!n.scopeSheetId || n.scopeSheetId === hostSheetId))
  if (name) return readRef(wb, name.scopeSheetId ?? hostSheetId, name.formula, depth + 1)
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

const COMBO_TYPES = new Set<ChartType>(['column', 'bar', 'line', 'area'])

export function effectiveType(chart: ChartDef, index: number): ChartType {
  const own = chart.series[index]?.chartType
  if (chart.type === 'combo') {
    if (own && COMBO_TYPES.has(own)) return own
    return index === 0 ? 'column' : 'line'
  }
  return chart.type
}

export function resolveChartData(wb: Workbook, hostSheetId: string, chart: ChartDef): ChartData {
  let valueFormat: string | undefined
  let xFormat: string | undefined
  let categories: string[] | null = null
  let numericCategories = false
  const colors = wb.theme.colors
  const series: SeriesData[] = chart.series.map((s, i) => {
    const vals = readRef(wb, hostSheetId, s.values)
    const values = (vals?.values ?? []).map(toNumber)
    if (vals && valueFormat === undefined) {
      const k = vals.values.findIndex((v) => typeof v === 'number')
      if (k >= 0) valueFormat = vals.formats[k]
    }
    if (!categories && s.categories) {
      const cats = readRef(wb, hostSheetId, s.categories)
      if (cats) {
        numericCategories = cats.values.length > 0 && cats.values.every((v) => typeof v === 'number' || v === null)
        categories = cats.values.map((v, k) => formatCellValue(v, cats.formats[k]).text)
      }
    }
    const out: SeriesData = {
      name: seriesName(wb, hostSheetId, s.name, i),
      values,
      color: s.color ? wb.color(s.color)! : seriesColor(i, chart.palette, colors),
      type: effectiveType(chart, i),
      secondary: !!s.secondaryAxis && chart.type === 'combo'
    }
    if (s.xValues) {
      const xs = readRef(wb, hostSheetId, s.xValues)
      // Like Excel, text X values (month names, ...) plot at 1, 2, 3 … instead of all at zero.
      if (xs && xs.values.some((v) => typeof v === 'number')) {
        out.xValues = xs.values.map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : null))
        if (xFormat === undefined) {
          const k = xs.values.findIndex((v) => typeof v === 'number')
          if (k >= 0) xFormat = xs.formats[k]
        }
      }
    }
    if (s.sizes) out.sizes = (readRef(wb, hostSheetId, s.sizes)?.values ?? []).map(toNumber)
    return out
  })
  const n = Math.max(0, ...series.map((s) => s.values.length))
  const cats: string[] = categories ?? []
  const filled = Array.from({ length: n }, (_, i) => cats[i] ?? String(i + 1))
  return { categories: filled, series, valueFormat, xFormat, numericCategories, colors }
}

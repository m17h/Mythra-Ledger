/**
 * PivotCharts: what a chart linked to a PivotTable plots. The refreshed report is the source, read
 * through its map (PivotReportMap: what every line of it is), so the chart always shows what the
 * table shows: totals and subtotals are left out, closed groups are one category. Reports without a
 * map (documents of older versions) are computed again for it.
 */
import { formatAddress, quoteSheetName } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { ChartDef, ChartSeries } from '../model/types'
import type { Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import { computeReport } from '../pivot/compute'
import { valueFieldName } from '../pivot/items'
import { readPivotSource } from '../pivot/source'
import type { PivotDef, PivotReportMap } from '../pivot/types'

export interface PivotPlot {
  sheet: Sheet
  pivot: PivotDef
  /** Category labels, outermost level first; one text per category ('' = same as before). */
  levels: string[][]
  /** Sheet rows of the categories. */
  rows: number[]
  series: { name: string; col: number; refs: ChartSeries }[]
}

/** The PivotTable a chart belongs to. */
export function pivotOfChart(wb: Workbook, chart: ChartDef): { sheet: Sheet; pivot: PivotDef } | null {
  if (!chart.pivot) return null
  for (const sheet of wb.sheets) {
    const pivot = sheet.props.pivots?.find((p) => p.id === chart.pivot!.id)
    if (pivot) return { sheet, pivot }
  }
  return null
}

/** Charts of an opened file name their PivotTable: link them to its definition. */
export function linkPivotCharts(wb: Workbook, names: ReadonlyMap<string, { sheet: string; name: string }>): void {
  if (!names.size) return
  for (const sheet of wb.sheets) sheet.props.charts = sheet.props.charts.map((c) => {
    const to = names.get(c.id), home = to && wb.getSheetByName(to.sheet)
    const pivot = home?.props.pivots?.find((p) => p.name.toLowerCase() === to!.name.toLowerCase())
    return pivot ? { ...c, pivot: { ...c.pivot, id: pivot.id } } : c
  })
}

function mapOf(wb: Workbook, def: PivotDef): PivotReportMap | null {
  if (def.report) return def.report
  try {
    return computeReport(def, readPivotSource(wb, def.source)).result.report
  } catch {
    return null
  }
}

const levelOf = (ch: string) => parseInt(ch, 36) || 0

/** Sheet references of a set of rows of one column: "S!$B$4:$B$6", or a union for broken runs. */
function columnRef(name: string, col: number, rows: number[]): string {
  const runs: [number, number][] = []
  for (const r of rows) {
    const last = runs[runs.length - 1]
    if (last && last[1] === r - 1) last[1] = r
    else runs.push([r, r])
  }
  const text = runs.map(([a, b]) => `${name}!${formatAddress({ row: a, col }, true, true)}${a === b ? '' : ':' + formatAddress({ row: b, col }, true, true)}`)
  return text.length === 1 ? text[0] : `(${text.join(',')})`
}

export function pivotPlot(wb: Workbook, chart: ChartDef): PivotPlot | null {
  const hit = pivotOfChart(wb, chart)
  if (!hit?.pivot.output) return null
  const { sheet, pivot } = hit
  const map = mapOf(wb, pivot)
  if (!map) return null
  const text = (row: number, col: number) => {
    const c = sheet.getCell(row, col)
    return c ? formatCellValue(c.value, wb.styles.get(sheet.styleIdAt(row, col)).numberFormat).text : ''
  }
  const head = pivot.location.row + map.filterRows, body = head + map.headerRows, left = pivot.location.col
  const rows: number[] = []
  const depth = Math.max(1, map.rowLevels.length)
  const levels: string[][] = Array.from({ length: depth }, () => [])
  const now = new Array<string>(depth).fill('')
  const shown = new Array<string | null>(depth).fill(null)
  for (let i = 0; i * 3 < map.rows.length; i++) {
    const kind = map.rows[i * 3], from = levelOf(map.rows[i * 3 + 1]), to = levelOf(map.rows[i * 3 + 2]), row = body + i
    if (kind === 'i' || kind === 'g' || kind === 'c') for (let k = from; k <= to && k < depth; k++) { now[k] = text(row, left + (map.levelCols[k] ?? 0)); for (let j = k; j < depth; j++) shown[j] = null; for (let j = k + 1; j < depth; j++) now[j] = '' }
    // Without row fields the only row is the total.
    const whole = kind === 't' && !map.rowLevels.length
    if (kind !== 'i' && kind !== 'c' && kind !== 'o' && !whole) continue
    if (kind === 'o' || whole) now[0] = 'Total'
    rows.push(row)
    levels.forEach((l, k) => { l.push(shown[k] === now[k] ? '' : now[k]); shown[k] = now[k] })
  }
  const series: PivotPlot['series'] = []
  const cl = map.colLevels.length, names = new Array<string>(Math.max(1, cl)).fill('')
  const quoted = quoteSheetName(sheet.name)
  const catCols = [...new Set(map.levelCols)]
  const cats = !rows.length || !map.rowLevels.length ? undefined : catCols.length > 1
    ? `${quoted}!${formatAddress({ row: rows[0], col: left + Math.min(...catCols) }, true, true)}:${formatAddress({ row: rows[rows.length - 1], col: left + Math.max(...catCols) }, true, true)}`
    : columnRef(quoted, left + (catCols[0] ?? 0), rows)
  for (let i = 0; i * 3 < map.cols.length; i++) {
    const kind = map.cols[i * 3], from = levelOf(map.cols[i * 3 + 1]), to = levelOf(map.cols[i * 3 + 2]), col = left + map.labelCols + i
    if (kind === 'i' || kind === 'g' || kind === 'c') for (let k = from; k <= to && k < cl; k++) { names[k] = text(body - cl + k, col); for (let j = k + 1; j < cl; j++) names[j] = '' }
    if (kind !== 'i' && kind !== 'c' && kind !== 'o' && !(kind === 't' && !cl)) continue
    const name = kind === 'o' || !cl ? 'Total' : names.filter(Boolean).join(' - ')
    series.push({ name, col, refs: { name, values: columnRef(quoted, col, rows), ...(cats ? { categories: cats } : {}) } })
  }
  // One level of values only: no point in an empty outer level.
  const used = levels.filter((l) => l.some(Boolean))
  return { sheet, pivot, levels: used.length ? used : [rows.map(() => 'Total')], rows, series: rows.length && pivot.values.length ? series : [] }
}

/** The chart with the series its report has now; formatting stays with a series by its position. */
export function followPivot(wb: Workbook, chart: ChartDef): ChartDef {
  const plot = pivotPlot(wb, chart)
  if (!plot) return chart
  return { ...chart, series: plot.series.map((s, i) => ({ ...(chart.series[i] ?? {}), ...s.refs, xValues: undefined, sizes: undefined })) }
}

export interface FieldButton { area: 'filters' | 'rows' | 'cols' | 'values'; index: number; label: string; filtered: boolean }

/** The field buttons Excel draws on a PivotChart. */
export function fieldButtons(pivot: PivotDef): FieldButton[] {
  const axis = (area: 'rows' | 'cols') => pivot[area].map((f, index) => ({ area, index, label: f.name ?? f.field, filtered: !!(f.hidden?.length || f.labelFilter || f.valueFilter) }))
  return [
    ...pivot.filters.map((f, index) => ({ area: 'filters' as const, index, label: f.name ?? f.field, filtered: !!f.selected })),
    ...pivot.values.map((v, index) => ({ area: 'values' as const, index, label: valueFieldName(v), filtered: false })),
    ...axis('rows'),
    ...axis('cols')
  ]
}

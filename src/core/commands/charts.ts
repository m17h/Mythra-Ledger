/**
 * Undoable commands for charts beyond inserting and formatting them (commands/objects.ts): moving a
 * chart to another sheet or its own chart sheet, and charts that belong to a PivotTable.
 */
import { parseSheetRange, quoteSheetName } from '../model/address'
import { Sheet } from '../model/sheet'
import type { ChartDef } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import type { Anchor } from '../charts/anchor'
import { isNameRef, mapChartRefs } from '../charts/refs'
import { followPivot, pivotPlot } from '../charts/pivotChart'
import { variantById, variantPatch } from '../charts/variants'
import type { PivotDef } from '../pivot/types'
import { isReservedSheetName, type CmdOpts } from './index'
import { addChart } from './objects'
import { createPivot, type CreatePivotInput, type PivotLocation } from './pivot'

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'
/** Room of the chart on a chart sheet in rows and columns of a new sheet (its size does not depend on it). */
const SHEET_ANCHOR: Anchor = { from: { row: 0, col: 0, dx: 0, dy: 0 }, to: { row: 30, col: 14, dx: 0, dy: 0 } }

export function uniqueChartSheetName(wb: Workbook): string {
  const used = new Set(wb.sheets.map((s) => s.name.toLowerCase()))
  for (let i = 1; ; i++) if (!used.has(`chart${i}`)) return `Chart${i}`
}

function checkName(wb: Workbook, name: string): void {
  if (!name.trim()) throw new Error('Type a name for the sheet.')
  if (name.length > 31) throw new Error('Sheet names can have at most 31 characters.')
  if (/[\\/?*[\]:]/.test(name) || /^'|'$/.test(name)) throw new Error('A sheet name cannot contain \\ / ? * [ ] : or start or end with an apostrophe.')
  if (wb.getSheetByName(name)) throw new Error(`A sheet named "${name}" already exists.`)
  if (isReservedSheetName(name)) throw new Error('Excel reserves the name "History". Choose another one.')
}

/** A new chart sheet with this chart, before sheet `before` (Excel puts it in front of the data). */
export function addChartSheet(wb: Workbook, chart: Omit<ChartDef, 'id' | 'anchor'> & { id?: string }, at: { name?: string; before?: string; sheetId?: string } = {}, opts?: CmdOpts): { sheetId: string; id: string } {
  const name = at.name ?? uniqueChartSheetName(wb)
  checkName(wb, name)
  const sheet = new Sheet(at.sheetId ?? newId('sheet'), name), id = chart.id ?? newId('chart')
  sheet.props = { ...sheet.props, chartSheet: true, charts: [{ ...chart, id, anchor: SHEET_ANCHOR }] }
  const index = at.before === undefined ? -1 : wb.sheetIndex(at.before)
  wb.transact(opts?.label ?? 'Insert chart sheet', () => wb.insertSheet(sheet, index < 0 ? wb.sheets.length : index), o(opts))
  return { sheetId: sheet.id, id }
}

/** References without a sheet mean the sheet the chart is on: they get its name before it leaves. */
function qualified(chart: ChartDef, sheet: string): ChartDef {
  const next = mapChartRefs(chart, (f) => { const p = parseSheetRange(f.replace(/^=/, '')); return p && !p.sheet ? `${quoteSheetName(sheet)}!${f.replace(/^=/, '')}` : f })
  return { ...next, series: next.series.map((s) => (s.name && !isNameRef(s.name) && /^\$?[A-Z]{1,3}\$?\d+$/.test(s.name) ? { ...s, name: `${quoteSheetName(sheet)}!${s.name}` } : s)) }
}

export type ChartDestination = { sheetId: string; anchor: Anchor } | { newSheet: string; id?: string }

/** Design › Move Chart: to another sheet, or to a chart sheet of its own. An emptied chart sheet goes away. */
export function moveChart(wb: Workbook, sheetId: string, id: string, to: ChartDestination, opts?: CmdOpts): { sheetId: string; id: string } {
  const from = wb.getSheet(sheetId), chart = from?.props.charts.find((c) => c.id === id)
  if (!from || !chart) throw new Error('Chart not found')
  if ('sheetId' in to) {
    const target = wb.getSheet(to.sheetId)
    if (!target) throw new Error('That sheet does not exist.')
    if (target.props.chartSheet) throw new Error('A chart sheet holds one chart. Choose a worksheet.')
    if (to.sheetId === sheetId) return { sheetId, id }
  } else checkName(wb, to.newSheet)
  return wb.transact(opts?.label ?? 'Move chart', () => {
    const { z: _z, anchor: _anchor, ...rest } = qualified(chart, from.name)
    void _z; void _anchor
    let at: string
    if ('sheetId' in to) { at = to.sheetId; addChart(wb, at, { ...rest, anchor: to.anchor }) } else at = addChartSheet(wb, rest, { name: to.newSheet, before: sheetId, sheetId: to.id }).sheetId
    if (from.props.chartSheet) wb.removeSheet(sheetId)
    else wb.setSheetProp(sheetId, 'charts', from.props.charts.filter((c) => c.id !== id))
    return { sheetId: at, id }
  }, o(opts))
}

// ---------------------------------------------------------------------------
// PivotCharts
// ---------------------------------------------------------------------------

/** What a chart type cannot show from a PivotTable, as in Excel. */
export const PIVOT_CHART_TYPES_REFUSED: ReadonlySet<ChartDef['type']> = new Set(['scatter', 'bubble', 'stock', 'histogram', 'pareto', 'boxWhisker', 'waterfall', 'treemap', 'sunburst', 'funnel'])

/** A new PivotChart: its type or subtype (charts/variants.ts), and any formatting. */
export type PivotChartInput = Partial<Omit<ChartDef, 'series' | 'anchor' | 'pivot'>> & { variant?: string }

/** Insert a chart that shows a PivotTable and follows its layout and filters. */
export function addPivotChart(wb: Workbook, pivotSheetId: string, pivotId: string, chart: PivotChartInput, at: { sheetId: string; anchor: Anchor }, opts?: CmdOpts): string {
  return addChart(wb, at.sheetId, { ...pivotChartDef(wb, pivotSheetId, pivotId, chart), id: chart.id, anchor: at.anchor }, { ...opts, label: opts?.label ?? 'Insert PivotChart' })
}

/** The definition of a chart of a PivotTable, without a place. */
export function pivotChartDef(wb: Workbook, pivotSheetId: string, pivotId: string, chart: PivotChartInput): Omit<ChartDef, 'id' | 'anchor'> {
  const pivot = wb.getSheet(pivotSheetId)?.props.pivots?.find((p) => p.id === pivotId)
  if (!pivot) throw new Error('PivotTable not found.')
  const type = chart.type ?? 'column'
  if (PIVOT_CHART_TYPES_REFUSED.has(type)) throw new Error('This chart type cannot show a PivotTable. Choose a column, bar, line, area, pie, doughnut, radar or combo chart.')
  const { variant, id: _id, ...own } = chart, look = variant && variantById(variant)
  void _id
  let def = followPivot(wb, { ...own, id: '', anchor: SHEET_ANCHOR, type, series: [], pivot: { id: pivotId } })
  if (look && look.type === type) def = { ...def, ...variantPatch(look, def) }
  const { id: _none, anchor: _at, ...rest } = def
  void _none; void _at
  return rest
}

/** Insert › PivotChart: an empty PivotTable (or one with fields) and its chart, one step. */
export function createPivotChart(wb: Workbook, input: CreatePivotInput, chart: PivotChartInput & { anchor?: Anchor }, opts?: CmdOpts): PivotLocation & { chartId: string } {
  return wb.transact(opts?.label ?? 'Insert PivotChart', () => {
    const made = createPivot(wb, input)
    const at = made.pivot.location
    // Beside the table, as Excel does, with room for a few columns.
    const { anchor: wanted, ...look } = chart
    const anchor = wanted ?? { from: { row: at.row, col: at.col + 5, dx: 0, dy: 0 }, to: { row: at.row + 15, col: at.col + 13, dx: 0, dy: 0 } }
    return { ...made, chartId: addPivotChart(wb, made.sheetId, made.pivot.id, look, { sheetId: made.sheetId, anchor }) }
  }, o(opts))
}

/**
 * PivotTables are about to go: their charts become ordinary ones that keep showing what they show.
 * `keep`: the cells of the report stay, so the charts can point at them. A consequence of a change that was
 * allowed, so charts on protected sheets follow too.
 */
export function releasePivotCharts(wb: Workbook, gone: readonly PivotDef[], keep = false): void {
  if (!gone.length) return
  const ids = new Set(gone.map((p) => p.id))
  for (const sheet of wb.sheets) {
    if (!sheet.props.charts.some((c) => c.pivot && ids.has(c.pivot.id))) continue
    const charts = sheet.props.charts.map((c) => {
      if (!c.pivot || !ids.has(c.pivot.id)) return c
      const { pivot: _link, ...rest } = keep ? followPivot(wb, c) : frozen(wb, c)
      void _link
      return rest
    })
    wb.unguarded(() => wb.setSheetProp(sheet.id, 'charts', charts))
  }
}

const literal = (v: string | number): string => (typeof v === 'number' ? String(v) : `"${v.replace(/"/g, '""')}"`)
/** The chart with the values themselves in place of references to its report. */
function frozen(wb: Workbook, chart: ChartDef): ChartDef {
  const plot = pivotPlot(wb, chart)
  if (!plot) return { ...chart, series: [] }
  const names = plot.rows.map((_, i) => plot.levels.map((l) => { let k = i; while (k > 0 && !l[k]) k--; return l[k] }).filter(Boolean).join(' '))
  return { ...chart, series: plot.series.map((s, i) => ({
    ...(chart.series[i] ?? {}), name: s.name,
    values: `{${plot.rows.map((r) => { const v = plot.sheet.getValue(r, s.col); return typeof v === 'number' ? v : 0 }).join(',')}}`,
    categories: `{${names.map(literal).join(',')}}`
  })) }
}

/** Where a chart gets its data: another type, another range, and the references as the user types them. */
import { chartDataRange, chartFromRange, seriesByColumns } from '@core/charts/fromRange'
import type { ChartPatch } from '@core/charts/edit'
import { defaultVariant, variantPatch, type ChartVariant } from '@core/charts/variants'
import { parseSheetRange } from '@core/model/address'
import type { ChartDef, ChartSeries, ChartType } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { hostFor } from '../host/current'
import { after, docQuery, type Maybe } from '../host/route'

const XY = new Set<ChartType>(['scatter', 'bubble'])
type Fresh = Omit<ChartDef, 'id' | 'anchor'>

/** New series in the clothes of the old ones: formatting stays by position, what depends on the points does not. */
export function keepLooks(old: ChartSeries[], fresh: ChartSeries[]): ChartSeries[] {
  return fresh.map((s, i) => {
    const o = old[i]
    if (!o) return s
    const { name: _n, values: _v, categories: _c, xValues: _x, sizes: _z, points: _p, subtotals: _t, labels, errorBars, chartType: _y, secondaryAxis: _a, ...looks } = o
    void _n; void _v; void _c; void _x; void _z; void _p; void _t; void _y; void _a
    const bars = errorBars?.filter((e) => e.type !== 'custom')
    return { ...looks, ...(labels !== undefined && !(labels && labels.cells) ? { labels } : {}), ...(bars?.length ? { errorBars: bars } : {}), ...s }
  })
}

/** Does another type read its cells differently (X column, sizes)? Then the series are laid out again. */
function relaid(chart: ChartDef, type: ChartType): boolean {
  return !chart.pivot && chart.type !== type && (XY.has(chart.type) !== XY.has(type) || type === 'bubble' || chart.type === 'bubble')
}
/** The change that makes a chart this subtype. `now`: from the cells at hand (previews), never the host. */
export function retype(wb: Workbook, sheetId: string, chart: ChartDef, v: ChartVariant, now?: false): Maybe<ChartPatch>
export function retype(wb: Workbook, sheetId: string, chart: ChartDef, v: ChartVariant, now: true): ChartPatch
export function retype(wb: Workbook, sheetId: string, chart: ChartDef, v: ChartVariant, now = false): Maybe<ChartPatch> {
  const block = relaid(chart, v.type) ? chartDataRange(chart) : null
  const src = block && (block.sheet ? wb.getSheetByName(block.sheet) : wb.getSheet(sheetId))
  if (!block || !src) return variantPatch(v, chart)
  const opts = { byColumns: seriesByColumns(chart) }, plain: ChartType = v.type === 'combo' ? 'column' : v.type
  const dress = (def: Fresh): ChartPatch => variantPatch(v, { ...chart, series: def.series.length ? keepLooks(chart.series, def.series) : chart.series })
  if (now || !hostFor(wb)) return dress(chartFromRange(wb, src, block.range, plain, opts))
  return after(docQuery<Fresh>('chartFromRange', { sheetId: src.id, range: block.range, type: plain, opts }), dress)
}
export const plainVariant = (type: ChartType, stacked?: ChartDef['stacked']): ChartVariant => ({ ...defaultVariant(type), ...(stacked ? { stacked } : {}) })

/** References of a series as typed: cells, several areas, a name, or constants. Returns an error text. */
export function badRef(wb: Workbook, text: string, what: string): string | null {
  const t = text.trim().replace(/^=/, '')
  if (!t) return `Type the ${what}.`
  const p = parseSheetRange(t)
  if (p) return p.sheet && !wb.getSheetByName(p.sheet) ? `Sheet “${p.sheet}” does not exist.` : null
  if (/^\{.*\}$/s.test(t) || /^\(.*\)$/s.test(t)) return null
  if (wb.names.some((n) => n.name.toUpperCase() === t.split('!').pop()!.toUpperCase())) return null
  if (/^[A-Za-z_.][\w.]*\(.*\)$/s.test(t)) return null
  return `The ${what} are not valid. Type a range such as =Sheet1!$B$2:$B$9, or constants such as ={1,2,3}.`
}

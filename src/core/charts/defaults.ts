/**
 * What "automatic" means, in one place: the scene draws it, the writer spells it out in files (as
 * Excel does for new charts), and the reader takes it for automatic again.
 */
import type { ChartDef, ChartType } from '../model/types'
import type { ChartColor } from './types'

/** Colours of a new chart in Excel. */
export const AUTO = {
  title: 'tx1 lumMod:65000 lumOff:35000', text: 'tx1 lumMod:65000 lumOff:35000', label: 'tx1 lumMod:75000 lumOff:25000',
  grid: 'tx1 lumMod:15000 lumOff:85000', minorGrid: 'tx1 lumMod:5000 lumOff:95000', axis: 'tx1 lumMod:15000 lumOff:85000', xyAxis: 'tx1 lumMod:25000 lumOff:75000',
  border: 'tx1 lumMod:15000 lumOff:85000', lines: 'tx1 lumMod:75000 lumOff:25000', leader: 'tx1 lumMod:35000 lumOff:65000', error: 'tx1 lumMod:65000 lumOff:35000'
} satisfies Record<string, ChartColor>
/** Text sizes in points. */
export const TITLE_PT = 14, TEXT_PT = 9, AXIS_TITLE_PT = 10

const stacked = (def: Pick<ChartDef, 'stacked'>) => !!def.stacked && def.stacked !== 'none'
export const autoGap = (def: Pick<ChartDef, 'stacked' | 'type'>, type: ChartType = def.type): number =>
  type === 'waterfall' ? 50 : type === 'funnel' ? 6 : type === 'histogram' ? 0 : type === 'pareto' ? 0 : type === 'boxWhisker' ? 50 : type === 'pieOfPie' || type === 'barOfPie' ? 100 : stacked(def) ? 150 : type === 'bar' ? 182 : 219
export const autoOverlap = (def: Pick<ChartDef, 'stacked' | 'type'>, type: ChartType = def.type): number => (stacked(def) ? 100 : type === 'bar' ? 0 : -27)
export const AUTO_HOLE = 50
/** The value axis crosses between the categories unless an area chart fills the plot. */
export const autoBetween = (def: Pick<ChartDef, 'type'>): boolean => def.type !== 'area'

export const isXY = (t: ChartType): boolean => t === 'scatter' || t === 'bubble'
/** Types stored in the newer chart format of Excel 2016 (cx:chartSpace). */
export const CHARTEX: ReadonlySet<ChartType> = new Set(['histogram', 'pareto', 'boxWhisker', 'waterfall', 'treemap', 'sunburst', 'funnel', 'map'])
export const PIE_TYPES: ReadonlySet<ChartType> = new Set(['pie', 'doughnut', 'pieOfPie', 'barOfPie'])
/** Their labels stand on the colours of the chart, in white. */
export const WHITE_LABELS: ReadonlySet<ChartType> = new Set(['treemap', 'sunburst', 'funnel'])
/** Types with a category (or x) and a value axis. */
export const hasAxes = (t: ChartType): boolean => !PIE_TYPES.has(t) && t !== 'treemap' && t !== 'sunburst' && t !== 'map'
/** Size of a chart that is a sheet of its own (pixels), as Excel makes it for a landscape page. */
export const CHART_SHEET_W = 911
export const CHART_SHEET_H = 660

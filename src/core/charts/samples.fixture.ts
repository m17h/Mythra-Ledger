/** Test data: a workbook with varied cells and a chart of every type and kind of element over them. */
import type { ChartDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import { Workbook } from '../model/workbook'

export type SampleChart = Omit<ChartDef, 'id' | 'anchor'>
export function sampleCharts(): { wb: Workbook; s: Sheet; charts: SampleChart[] } {
  const wb = new Workbook()
  const s = wb.sheets[0]
  const S = s.name
  const put = (row: number, col: number, value: string | number | null, numberFormat?: string) => { wb.setCell(s.id, row, col, numberFormat ? { value, styleId: wb.styles.intern({ numberFormat }) } : { value }) }
  const rows = [['', 'North', 'South', 'West', 'Share'], ['January', 30, 22, 14, 0.3], ['February', 42, 30, 18, 0.5], ['March', 35, -12, 25, 0.4], ['April', 58, 41, 30, 0.7], ['May', 64, 38, 22, 0.65], ['June', 49, 52, 35, 0.8]]
  rows.forEach((r, i) => r.forEach((v, c) => put(i, c, v, c === 4 && i ? '0%' : undefined)))
  ;[45292, 45323, 45352, 45444, 45536, 45627].forEach((d, i) => put(i + 1, 6, d, 'm/d/yyyy'))
  ;['2023', '', '', '2024', '', ''].forEach((t, i) => put(i + 1, 7, t || null))
  ;['Q1', 'Q2', 'Q3', 'Q1', 'Q2', 'Q3'].forEach((t, i) => put(i + 1, 8, t))
  for (let i = 0; i < 60; i++) put(i, 10, Math.round(50 + 20 * Math.sin(i * 7.3) + (i % 11) * 3))
  ;[[100, 105, 95, 102], [102, 110, 100, 98], [98, 104, 96, 103], [103, 112, 101, 110], [110, 111, 99, 100], [100, 108, 97, 107]].forEach((r, i) => r.forEach((v, c) => put(i + 1, 12 + c, v)))
  const q = (c: string, a = 2, b = 7) => `${S}!$${c}$${a}:$${c}$${b}`
  const ser = (cols: string, over: Partial<ChartDef['series'][number]>[] = []) => [...cols].map((c, i) => ({ name: `${S}!$${c}$1`, categories: q('A'), values: q(c), ...over[i] }))
  const charts: SampleChart[] = [
    { type: 'column', title: 'Clustered', series: ser('BCD'), yAxisTitle: 'Units', xAxisTitle: 'Month' },
    { type: 'column', title: 'Labels gap 50 overlap', series: ser('BD', [{ labels: {}, points: [{ index: 3, fill: { color: 'accent4' } }] }, {}]), gapWidth: 50, overlap: 30, gridlines: false, area: { fill: { color: 'accent1 lumMod:20000 lumOff:80000' }, rounded: true } },
    { type: 'column', stacked: 'stacked', title: 'Stacked', series: ser('BD'), dataLabels: true, legend: 'right', style: { seriesLines: true } },
    { type: 'bar', title: 'Bars', series: ser('BC'), xAxisTitle: 'Value', yAxisTitle: 'Month', dataLabels: true },
    { type: 'line', title: 'Line and trend', series: ser('B', [{ trendlines: [{ type: 'linear', forward: 1, equation: true, r2: true }, { type: 'movingAverage', period: 3, line: { color: 'accent2' } }], errorBars: [{ show: 'both', type: 'fixed', value: 5 }] }]) },
    { type: 'line', title: 'Markers smooth min max', style: { markers: true }, series: ser('BC', [{ smooth: true }, { marker: { symbol: 'diamond', size: 9 }, line: { dash: 'dash', width: 1.5 } }]), axes: { val: { min: -20, max: 80, major: 20, minorGrid: true, majorTick: 'outside', line: { color: '#000000' } } }, legend: 'top' },
    { type: 'line', title: 'Drop hilo updown', series: ser('BD'), dropLines: {}, highLowLines: {}, upDownBars: {} },
    { type: 'area', stacked: 'stacked', title: 'Stacked area', series: ser('BD') },
    { type: 'area', title: 'Area', series: ser('BD') },
    { type: 'combo', title: 'Combo secondary', series: ser('BCE', [{}, {}, { chartType: 'line', secondaryAxis: true }]) },
    { type: 'scatter', title: 'Scatter', series: [{ name: 'xy', xValues: q('B'), values: q('D'), trendlines: [{ type: 'polynomial', order: 2, r2: true }], errorBars: [{ axis: 'x', show: 'both', type: 'percent', value: 10 }] }] },
    { type: 'bubble', title: 'Bubble', series: [{ name: 'b', xValues: q('B'), values: q('D'), sizes: q('C'), labels: { bubbleSize: true } }] },
    { type: 'pie', title: 'Pie', series: ser('B'), dataLabels: true, firstSlice: 40 },
    { type: 'pie', title: 'Pie outside', series: ser('B', [{ labels: { category: true, percent: true, position: 'outsideEnd' }, points: [{ index: 1, explosion: 15 }] }]), legend: 'right' },
    { type: 'doughnut', title: 'Doughnut', series: ser('BD'), hole: 40, dataLabels: true },
    { type: 'pieOfPie', title: 'Pie of pie', series: ser('B'), dataLabels: true },
    { type: 'barOfPie', title: 'Bar of pie', series: ser('B'), dataLabels: true },
    { type: 'radar', title: 'Radar', series: ser('BD'), style: { markers: true } },
    { type: 'radar', title: 'Filled radar', series: ser('BD'), style: { filled: true } },
    { type: 'stock', title: 'OHLC', series: [...'MNOP'].map((c, i) => ({ name: ['Open', 'High', 'Low', 'Close'][i], values: q(c), categories: q('A') })) },
    { type: 'column', title: 'Date axis', series: [{ name: 'd', categories: q('G'), values: q('B') }] },
    { type: 'column', title: 'Multi-level', series: [{ name: 'd', categories: `${S}!$H$2:$I$7`, values: q('B') }] },
    { type: 'column', title: 'Data table', series: ser('BC'), dataTable: { keys: true }, legend: 'none' },
    { type: 'column', title: 'Log reverse', series: ser('BD'), axes: { val: { log: 10 }, cat: { reverse: true } } },
    { type: 'histogram', title: 'Histogram', series: [{ values: `${S}!$K$1:$K$60` }], dataLabels: true },
    { type: 'pareto', title: 'Pareto', series: ser('B') },
    { type: 'boxWhisker', title: 'Box', series: ser('BCD') },
    { type: 'waterfall', title: 'Waterfall', series: ser('C', [{ subtotals: [5] }]), dataLabels: true },
    { type: 'treemap', title: 'Treemap', series: [{ name: 't', categories: `${S}!$H$2:$I$7`, values: q('B'), labels: { category: true } }], parentLabels: 'banner' },
    { type: 'sunburst', title: 'Sunburst', series: [{ name: 't', categories: `${S}!$H$2:$I$7`, values: q('B'), labels: { category: true } }] },
    { type: 'funnel', title: 'Funnel', series: ser('B'), dataLabels: true },
    { type: 'surface', title: 'Surface', series: ser('BCD') },
    { type: 'column', title: 'Gradients', series: ser('BD', [{ color: 'accent1 lumMod:40000 lumOff:60000', fill: { gradient: { stops: [{ at: 0, color: 'accent1 lumMod:40000 lumOff:60000' }, { at: 1, color: 'accent1 lumMod:75000' }], angle: 90 } } }]), legend: 'bottom', plotArea: { fill: { color: '#FFFFFF', gradient: { stops: [{ at: 0, color: '#FFFFFF' }, { at: 1, color: '#D9E2F3' }], path: 'rect', center: [0.5, 0.5] } } } },
    { type: 'map', title: 'Map', legend: 'none', series: ser('B') }
  ]
  return { wb, s, charts }
}

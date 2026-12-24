/** Schema of Claude's chart tool (spread into the registry in schemas.ts) and of the charts it writes. */
import { z } from 'zod'
import { VARIANTS } from '../charts/variants'
import type { ChartDef } from '../model/types'

const types = ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'bubble', 'radar', 'stock', 'combo', 'pieOfPie', 'barOfPie', 'surface', 'histogram', 'pareto', 'boxWhisker', 'waterfall', 'treemap', 'sunburst', 'funnel', 'map'] as const
const chartType = z.enum(types)
const anchorPoint = z.object({ row: z.number().int().min(0).max(1048575), col: z.number().int().min(0).max(16383), dx: z.number().optional(), dy: z.number().optional() })
const text = z.string().max(32767)
const share = z.number().min(0).max(1)

const THEME = /^(tx1|tx2|bg1|bg2|accent[1-6]|hlink|folHlink)( (lumMod|lumOff|shade|tint|satMod|alpha):\d+)*$/
export const chartColor = z.string().refine((c) => /^#[0-9a-f]{6}$/i.test(c) || THEME.test(c), 'Colors are "#RRGGBB" or theme colors such as "accent1" or "tx1 lumMod:65000 lumOff:35000".')
const color = chartColor
export const gradient = z.strictObject({ stops: z.array(z.strictObject({ at: share, color, transparency: share.optional() })).min(1).max(100), angle: z.number().min(-360).max(360).optional(), path: z.enum(['circle', 'rect', 'shape']).optional(), center: z.tuple([z.number(), z.number()]).optional() })
export const chartFill = z.strictObject({ none: z.boolean(), color, transparency: share, gradient }).partial()
export const chartLine = z.strictObject({ none: z.boolean(), color, width: z.number().min(0).max(1584), dash: z.enum(['solid', 'sysDot', 'sysDash', 'dash', 'dashDot', 'lgDash', 'lgDashDot', 'lgDashDotDot']), transparency: share, gradient }).partial()
const fill = chartFill, line = chartLine
const shape = { fill: fill.optional(), line: line.optional() }
const font = z.strictObject({ font: z.string().max(100), size: z.number().min(1).max(400), bold: z.boolean(), italic: z.boolean(), color }).partial()
const place = z.strictObject({ x: z.number().min(-1).max(1), y: z.number().min(-1).max(1) })
const rect = z.strictObject({ x: share, y: share, w: share, h: share })
const marker = z.strictObject({ symbol: z.enum(['none', 'auto', 'circle', 'square', 'diamond', 'triangle', 'x', 'star', 'plus', 'dash', 'dot']), size: z.number().min(2).max(72), ...{ fill, line } }).partial()
const labelFields = {
  value: z.boolean(), category: z.boolean(), series: z.boolean(), percent: z.boolean(), bubbleSize: z.boolean(), legendKey: z.boolean(), cells: z.string(),
  position: z.enum(['center', 'insideEnd', 'insideBase', 'outsideEnd', 'above', 'below', 'left', 'right', 'bestFit']), numberFormat: z.string().max(255), separator: z.string().max(20), leaderLines: z.boolean(), text: font, fill, line
}
const labels = z.strictObject(labelFields).partial()
const pointLabel = z.strictObject({ ...labelFields, hidden: z.boolean(), custom: text, offset: place }).partial()
const trendline = z.strictObject({
  type: z.enum(['linear', 'exponential', 'logarithmic', 'polynomial', 'power', 'movingAverage']), name: text.optional(), order: z.number().int().min(2).max(6).optional(), period: z.number().int().min(2).max(255).optional(),
  forward: z.number().min(0).optional(), backward: z.number().min(0).optional(), intercept: z.number().optional(), equation: z.boolean().optional(), r2: z.boolean().optional(), line: line.optional()
})
const errorBars = z.strictObject({
  axis: z.enum(['x', 'y']).optional(), show: z.enum(['both', 'plus', 'minus']).default('both'), type: z.enum(['fixed', 'percent', 'stdDev', 'stdErr', 'custom']), value: z.number().min(0).optional(),
  plus: z.string().optional(), minus: z.string().optional(), noCap: z.boolean().optional(), line: line.optional()
})
const point = z.strictObject({ index: z.number().int().min(0), ...shape, marker: marker.optional(), explosion: z.number().min(0).max(400).optional(), label: pointLabel.optional() })
const seriesSchema = z.strictObject({
  name: text.optional(), values: z.string().min(1), categories: z.string().optional(), xValues: z.string().optional(), sizes: z.string().optional(), color: color.optional(), chartType: chartType.optional(), secondaryAxis: z.boolean().optional(),
  fill: chartFill.omit({ color: true }).optional(), line: line.optional(), marker: marker.optional(), smooth: z.boolean().optional(), points: z.array(point).max(1000).optional(),
  trendlines: z.array(trendline).max(20).optional(), errorBars: z.array(errorBars).max(2).optional(), labels: z.union([labels, z.literal(false)]).optional(), explosion: z.number().min(0).max(400).optional(), invertIfNegative: z.boolean().optional(),
  subtotals: z.array(z.number().int().min(0)).optional()
})
const tick = z.enum(['none', 'inside', 'outside', 'cross']), dateUnit = z.enum(['days', 'months', 'years'])
const axis = z.strictObject({
  hidden: z.boolean(), min: z.number(), max: z.number(), major: z.number().positive(), minor: z.number().positive(), log: z.number().min(2).max(1000), reverse: z.boolean(), crosses: z.union([z.number(), z.enum(['min', 'max'])]),
  numberFormat: z.string().max(255), displayUnits: z.union([z.number().positive(), z.enum(['hundreds', 'thousands', 'tenThousands', 'hundredThousands', 'millions', 'tenMillions', 'hundredMillions', 'billions', 'trillions'])]), unitsLabel: z.boolean(),
  majorTick: tick, minorTick: tick, labels: z.enum(['nextTo', 'low', 'high', 'none']), rotation: z.number().min(-90).max(90), type: z.enum(['auto', 'text', 'date']), baseUnit: dateUnit, majorUnit: dateUnit, minorUnit: dateUnit,
  labelInterval: z.number().int().min(1), tickInterval: z.number().int().min(1), between: z.boolean(), multiLevel: z.boolean(), majorGrid: z.boolean(), minorGrid: z.boolean(), majorGridLine: line, minorGridLine: line, line, text: font,
  title: text, titleRef: z.string(), titleText: font, titleLayout: place
}).partial()

/** A whole chart. Unknown fields are refused, so a misspelt one is not lost silently. */
export const chartSchema = z.strictObject({
  type: chartType, title: text.optional(), series: z.array(seriesSchema).max(255), anchor: z.object({ from: anchorPoint, to: anchorPoint }), stacked: z.enum(['none', 'stacked', 'percent']).optional(),
  legend: z.enum(['right', 'left', 'top', 'bottom', 'none']).optional(), xAxisTitle: text.optional(), yAxisTitle: text.optional(), style: z.record(z.string(), z.unknown()).optional(), dataLabels: z.boolean().optional(), gridlines: z.boolean().optional(), palette: z.string().optional(),
  titleRef: z.string().optional(), titleText: font.optional(), titleFormat: z.strictObject(shape).optional(), titleLayout: place.optional(), titleOverlay: z.boolean().optional(),
  legendText: font.optional(), legendFormat: z.strictObject(shape).optional(), legendLayout: rect.optional(), legendOverlay: z.boolean().optional(), legendHidden: z.array(z.number().int().min(0)).optional(),
  axes: z.strictObject({ cat: axis, val: axis, cat2: axis, val2: axis }).partial().optional(),
  area: z.strictObject({ ...shape, rounded: z.boolean().optional() }).optional(), plotArea: z.strictObject(shape).optional(), plotLayout: rect.extend({ outer: z.boolean().optional() }).optional(), text: font.optional(),
  gapWidth: z.number().min(0).max(500).optional(), overlap: z.number().min(-100).max(100).optional(), gapWidth2: z.number().min(0).max(500).optional(), overlap2: z.number().min(-100).max(100).optional(),
  firstSlice: z.number().min(0).max(360).optional(), hole: z.number().min(1).max(90).optional(),
  split: z.strictObject({ by: z.enum(['auto', 'position', 'value', 'percent', 'custom']), at: z.number().optional(), points: z.array(z.number().int().min(0)).optional(), size: z.number().min(5).max(200).optional() }).optional(),
  varyColors: z.boolean().optional(), dropLines: line.optional(), highLowLines: line.optional(), upDownBars: z.strictObject({ gapWidth: z.number().min(0).max(500), up: z.strictObject(shape), down: z.strictObject(shape) }).partial().optional(),
  dataTable: z.strictObject({ keys: z.boolean(), horizontal: z.boolean(), vertical: z.boolean(), outline: z.boolean(), text: font }).partial().optional(), blanks: z.enum(['gap', 'zero', 'span']).optional(), plotHidden: z.boolean().optional(),
  bubbleScale: z.number().min(0).max(300).optional(), bubbleSizeIsWidth: z.boolean().optional(), wireframe: z.boolean().optional(), from3d: z.string().optional(),
  bins: z.strictObject({ by: z.enum(['auto', 'width', 'count', 'category']), width: z.number().positive().optional(), count: z.number().int().min(1).max(1000).optional(), overflow: z.number().optional(), underflow: z.number().optional() }).optional(),
  box: z.strictObject({ inclusive: z.boolean(), mean: z.boolean(), outliers: z.boolean(), innerPoints: z.boolean(), meanLine: z.boolean() }).partial().optional(), parentLabels: z.enum(['none', 'banner', 'overlapping']).optional(), connectors: z.boolean().optional(),
  pivot: z.strictObject({ id: z.string(), buttons: z.boolean().optional() }).optional(), alt: text.optional(), altTitle: text.optional()
}) satisfies z.ZodType<Omit<ChartDef, 'id' | 'z'>>

/** What `action: "help"` answers: everything that can be in `data`, too long for the description. */
export const CHART_HELP = {
  variants: Object.fromEntries(VARIANTS.map((v) => [v.id, v.label])),
  data: {
    general: 'type, title ("" = none, missing = automatic), titleRef ("Sheet1!$A$1"), legend right|left|top|bottom|none, dataLabels, gridlines, xAxisTitle, yAxisTitle (as seen: x is the horizontal one), palette, gapWidth, overlap, varyColors, blanks gap|zero|span, plotHidden, alt, altTitle, text (font of the whole chart)',
    look: 'fill {none,color,transparency 0-1} or {gradient:{stops:[{at 0-1,color,transparency}],angle,path circle|rect|shape}}; line {none,color,width in points,dash solid|sysDot|sysDash|dash|dashDot|lgDash|lgDashDot|lgDashDotDot,transparency}; text {font,size,bold,italic,color}. Colors: "#RRGGBB" or theme colors "accent1".."accent6","tx1","bg1","tx2","bg2", with changes: "accent1 lumMod:60000 lumOff:40000" (40 % lighter), "accent1 lumMod:75000" (darker). area, plotArea, titleFormat, legendFormat: {fill,line}; area.rounded',
    places: 'titleLayout {x,y}, legendLayout and plotLayout {x,y,w,h} as fractions of the chart',
    series: 'values, categories, xValues (scatter, bubble), sizes (bubble), name (text or a cell), color, fill, line, marker {symbol,size,fill,line}, smooth, chartType + secondaryAxis (combo), explosion, points [{index,fill,line,marker,explosion,label}], labels {value,category,series,percent,cells,position,numberFormat,separator,text} or false, trendlines [{type linear|exponential|logarithmic|polynomial|power|movingAverage,order,period,forward,backward,intercept,equation,r2,line}], errorBars [{type fixed|percent|stdDev|stdErr|custom,value,plus,minus,show,noCap,axis}], subtotals (waterfall totals, 0-based points)',
    axes: 'axes {cat,val,cat2,val2: {min,max,major,minor,log,reverse,crosses,numberFormat,displayUnits,majorTick,minorTick,labels nextTo|low|high|none,rotation,type auto|text|date,baseUnit,majorGrid,minorGrid,line,text,hidden,title (secondary axes)}}. crosses = where this axis meets the other one',
    extras: 'dropLines, highLowLines, upDownBars {gapWidth,up,down}, dataTable {keys}, firstSlice, hole, split {by,at,size}, bins {by auto|width|count|category,width,count,overflow,underflow}, box {inclusive,mean,outliers,innerPoints,meanLine}, parentLabels, connectors, wireframe'
  }
}

const data = z.record(z.string(), z.unknown())
export const chartRegistry = {
  chart: {
    description: `Charts (saved as real Excel charts). Actions: list; add; update; remove; move; help (all variants and every formatting field of data; call it once before detailed formatting).
add: easiest is dataRange (cells with headers and labels; series are laid out as Excel does; seriesIn overrides the direction) plus variant (${VARIANTS.map((v) => v.id).join(', ')}), or pivot = name or id of a PivotTable for a PivotChart that follows it. Or give data.series:[{name?,values:"Sheet1!$B$2:$B$10",categories?}] and data.type. at = top-left cell (default: right of the data), width/height in pixels (default 480 x 288); newSheet = name for a chart sheet of its own ("" = automatic).
update: id + any of variant, dataRange, data, at/width/height. In data, objects such as axes merge into what is there and null removes a field; data.series replaces the series, but entries with index change just that series, e.g. data:{title:"Sales",axes:{val:{max:500,numberFormat:"#,##0"}},series:[{index:0,trendlines:[{type:"linear",equation:true}]}]}.
move: toSheet (with at) or newSheet.`,
    schema: z.object({
      sheet: z.string().optional().describe('Sheet name or id; omitted means active sheet'), action: z.enum(['add', 'update', 'remove', 'list', 'move', 'help']), id: z.string().optional(), variant: z.string().optional(), dataRange: z.string().optional(), seriesIn: z.enum(['rows', 'columns']).optional(),
      pivot: z.string().optional(), at: z.string().optional(), width: z.number().min(40).max(4000).optional(), height: z.number().min(40).max(4000).optional(), newSheet: z.string().max(31).optional(), toSheet: z.string().optional(), data: data.optional()
    })
  }
}

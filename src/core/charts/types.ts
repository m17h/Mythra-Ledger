/**
 * Everything a chart can say beyond its type, series and place. Every field is optional: missing
 * means "automatic", which is what a new chart in Excel looks like. Plain data (JSON), stored in
 * ChartDef and written to files as DrawingML (io/chartWrite.ts, io/chartexXml.ts).
 */

/**
 * A colour: "#RRGGBB", or a theme colour with changes, e.g. "accent1" or "tx1 lumMod:65000 lumOff:35000".
 * Resolve with colors.ts chartColor, the only place that knows what the theme colours are.
 */
export type ChartColor = string

export type DashStyle = 'solid' | 'sysDot' | 'sysDash' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot'

export interface GradientStop { at: number; color: ChartColor; transparency?: number }
export interface Gradient {
  stops: GradientStop[]
  /** Degrees clockwise, 0 = left to right. */
  angle?: number
  path?: 'circle' | 'rect' | 'shape'
  /** Centre of a path gradient, 0..1. */
  center?: [number, number]
}

export interface FillFormat {
  none?: boolean
  /** With a gradient: its first colour, for what can only have one. */
  color?: ChartColor
  /** 0 (solid) to 1 (invisible). */
  transparency?: number
  gradient?: Gradient
}

export interface LineFormat {
  none?: boolean
  color?: ChartColor
  /** Points. */
  width?: number
  dash?: DashStyle
  transparency?: number
  gradient?: Gradient
}

export interface ShapeFormat {
  fill?: FillFormat
  line?: LineFormat
}

export interface TextFormat {
  font?: string
  /** Points. */
  size?: number
  bold?: boolean
  italic?: boolean
  color?: ChartColor
}

/** A place inside the chart, as fractions of its width and height. */
export interface LayoutPoint { x: number; y: number }
export interface LayoutRect extends LayoutPoint { w: number; h: number }

export type MarkerSymbol = 'none' | 'auto' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'star' | 'plus' | 'dash' | 'dot'

export interface MarkerFormat extends ShapeFormat {
  symbol?: MarkerSymbol
  /** Points, 2-72. */
  size?: number
}

export type TrendlineType = 'linear' | 'exponential' | 'logarithmic' | 'polynomial' | 'power' | 'movingAverage'

export interface Trendline {
  type: TrendlineType
  name?: string
  /** Polynomial order, 2-6. */
  order?: number
  /** Moving average period. */
  period?: number
  /** Periods (categories) or x units drawn past the data. */
  forward?: number
  backward?: number
  intercept?: number
  equation?: boolean
  r2?: boolean
  line?: LineFormat
}

export interface ErrorBars {
  /** Scatter and bubble series can have both; everything else has 'y'. */
  axis?: 'x' | 'y'
  show: 'both' | 'plus' | 'minus'
  type: 'fixed' | 'percent' | 'stdDev' | 'stdErr' | 'custom'
  /** Amount (fixed), percentage, or number of deviations. */
  value?: number
  /** Custom amounts: a reference or a constant like {1,2,3}. */
  plus?: string
  minus?: string
  noCap?: boolean
  line?: LineFormat
}

export type LabelPosition = 'center' | 'insideEnd' | 'insideBase' | 'outsideEnd' | 'above' | 'below' | 'left' | 'right' | 'bestFit'

export interface DataLabels extends ShapeFormat {
  /** What the label says. With nothing set it is the value (the percentage in pies). */
  value?: boolean
  category?: boolean
  series?: boolean
  percent?: boolean
  bubbleSize?: boolean
  legendKey?: boolean
  /** Texts from cells ("Value From Cells"). */
  cells?: string
  position?: LabelPosition
  numberFormat?: string
  separator?: string
  leaderLines?: boolean
  text?: TextFormat
}

/** A label of one point: hidden, with its own text, or moved. */
export interface PointLabel extends DataLabels {
  hidden?: boolean
  custom?: string
  /** Moved from its automatic place, in fractions of the chart. */
  offset?: LayoutPoint
}

export interface PointFormat extends ShapeFormat {
  index: number
  marker?: MarkerFormat
  /** Pie: percent of the radius the slice is pulled out. */
  explosion?: number
  label?: PointLabel
}

/** cat = categories (or X values); val = values; cat2 / val2 = the secondary pair. */
export type AxisId = 'cat' | 'val' | 'cat2' | 'val2'
export type TickMark = 'none' | 'inside' | 'outside' | 'cross'
export type DateUnit = 'days' | 'months' | 'years'
export type DisplayUnits = 'hundreds' | 'thousands' | 'tenThousands' | 'hundredThousands' | 'millions' | 'tenMillions' | 'hundredMillions' | 'billions' | 'trillions'

export interface AxisFormat {
  /** The axis is not drawn (its scale still applies). For secondary axes: false shows a cat2 axis. */
  hidden?: boolean
  min?: number
  max?: number
  major?: number
  minor?: number
  /** Base of a logarithmic scale. */
  log?: number
  reverse?: boolean
  /** Where this axis meets the other one: a value there (or a category number), or its end. */
  crosses?: number | 'min' | 'max'
  numberFormat?: string
  displayUnits?: DisplayUnits | number
  /** Show "Millions" next to the axis (default on when there are units). */
  unitsLabel?: boolean
  majorTick?: TickMark
  minorTick?: TickMark
  labels?: 'nextTo' | 'low' | 'high' | 'none'
  /** Degrees, -90 to 90 (positive turns clockwise like Excel's custom angle). */
  rotation?: number
  /** Category axis: automatic, text, or dates placed by their distance. */
  type?: 'auto' | 'text' | 'date'
  baseUnit?: DateUnit
  majorUnit?: DateUnit
  minorUnit?: DateUnit
  /** Categories between labels / tick marks. */
  labelInterval?: number
  tickInterval?: number
  /** Value axis crosses between categories (true) or on them. Missing: as the chart type wants it. */
  between?: boolean
  /** False: one level of labels even when the categories have several. */
  multiLevel?: boolean
  /** Major gridlines (the value axis uses ChartDef.gridlines). */
  majorGrid?: boolean
  minorGrid?: boolean
  majorGridLine?: LineFormat
  minorGridLine?: LineFormat
  line?: LineFormat
  text?: TextFormat
  /** Title of a secondary axis; the primary ones are ChartDef.xAxisTitle / yAxisTitle. */
  title?: string
  titleRef?: string
  titleText?: TextFormat
  titleLayout?: LayoutPoint
}

export interface HistogramBins {
  by: 'auto' | 'width' | 'count' | 'category'
  width?: number
  count?: number
  overflow?: number
  underflow?: number
}

export interface BoxOptions {
  inclusive?: boolean
  /** Default on. */
  mean?: boolean
  outliers?: boolean
  innerPoints?: boolean
  meanLine?: boolean
}

export interface PieSplit {
  by: 'auto' | 'position' | 'value' | 'percent' | 'custom'
  /** How many, or below which value / percentage. */
  at?: number
  /** Points of the second plot (custom). */
  points?: number[]
  /** Size of the second plot in percent of the first (default 75). */
  size?: number
}

export interface PivotChartLink {
  /** PivotDef.id; the chart shows that report and follows its layout and filters. */
  id: string
  /** Field buttons on the chart (default on). */
  buttons?: boolean
}

/** The part of ChartDef defined here. */
export interface ChartOptions {
  /** Cell whose text is the chart title ("Sheet1!$A$1"). Wins over `title`. */
  titleRef?: string
  titleText?: TextFormat
  titleFormat?: ShapeFormat
  titleLayout?: LayoutPoint
  titleOverlay?: boolean
  legendText?: TextFormat
  legendFormat?: ShapeFormat
  legendLayout?: LayoutRect
  legendOverlay?: boolean
  /** Entries removed from the legend, by their position. */
  legendHidden?: number[]
  axes?: Partial<Record<AxisId, AxisFormat>>
  /** Chart area; `rounded` corners. */
  area?: ShapeFormat & { rounded?: boolean }
  plotArea?: ShapeFormat
  /** `outer`: the rectangle includes the axis labels. */
  plotLayout?: LayoutRect & { outer?: boolean }
  /** Text of the whole chart. */
  text?: TextFormat
  /** Percent of a bar's width. */
  gapWidth?: number
  overlap?: number
  /** The same for bars on the secondary axis. */
  gapWidth2?: number
  overlap2?: number
  /** Pies: angle of the first slice (degrees) and hole of a doughnut (percent). */
  firstSlice?: number
  hole?: number
  split?: PieSplit
  /** A colour per point (default for pies). */
  varyColors?: boolean
  dropLines?: LineFormat
  highLowLines?: LineFormat
  upDownBars?: { gapWidth?: number; up?: ShapeFormat; down?: ShapeFormat }
  dataTable?: { keys?: boolean; horizontal?: boolean; vertical?: boolean; outline?: boolean; text?: TextFormat }
  /** Empty cells as gaps (default), zero, or connected by the line. */
  blanks?: 'gap' | 'zero' | 'span'
  /** Also plot hidden rows and columns. */
  plotHidden?: boolean
  bubbleScale?: number
  bubbleSizeIsWidth?: boolean
  /** Contour chart: only the lines. */
  wireframe?: boolean
  /** The file has this chart in 3-D ("3-D Column"): shown flat, kept as it is in the file. */
  from3d?: string
  bins?: HistogramBins
  box?: BoxOptions
  /** Treemap: labels of the outer level. */
  parentLabels?: 'none' | 'banner' | 'overlapping'
  /** Waterfall: lines between the columns (default on). */
  connectors?: boolean
  pivot?: PivotChartLink
  /** Alternative text. */
  alt?: string
  altTitle?: string
}

/** The part of ChartSeries defined here (`color` stays the main colour of the series). */
export interface SeriesOptions {
  fill?: Omit<FillFormat, 'color'>
  line?: LineFormat
  marker?: MarkerFormat
  smooth?: boolean
  points?: PointFormat[]
  trendlines?: Trendline[]
  errorBars?: ErrorBars[]
  /** False: none, although the chart shows labels. */
  labels?: DataLabels | false
  /** Pie: percent all slices are pulled out. */
  explosion?: number
  invertIfNegative?: boolean
  /** Waterfall: points that are totals. */
  subtotals?: number[]
}

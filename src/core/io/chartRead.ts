/**
 * chartSpace XML -> ChartDef. Formatting equal to what a new chart has is left out of the
 * definition ("automatic", charts/defaults.ts), so charts keep following the theme and dark mode;
 * anything the model has no place for stays in the kept file part (chartMerge.ts).
 */
import type { ChartDef, ChartSeries, ChartType } from '../model/types'
import { accentColor } from '../charts/colors'
import { AUTO, autoBetween, autoGap, AUTO_HOLE, autoOverlap, AXIS_TITLE_PT, isXY, PIE_TYPES, TEXT_PT, TITLE_PT } from '../charts/defaults'
import type { AxisFormat, AxisId, ChartOptions, DataLabels, DisplayUnits, ErrorBars, LabelPosition, LayoutRect, MarkerFormat, MarkerSymbol, PointFormat, PieSplit, PointLabel, TextFormat, TickMark, Trendline } from '../charts/types'
import { lessAuto, lessAutoFill, plainText, readFill, readLine, readRotation, readText, shapeOf } from './drawingml'
import { child, children, findAll, local, parseXml, path, type XNode } from './xmlTree'

const val = (n: XNode | undefined, name: string) => child(n, name)?.attrs.val
const on = (n: XNode | undefined, name: string, missing = false) => { const c = child(n, name); return c ? c.attrs.val !== '0' && c.attrs.val !== 'false' : missing }
const numOf = (n: XNode | undefined, name: string): number | undefined => { const v = val(n, name); const x = v === undefined ? NaN : Number(v); return Number.isFinite(x) ? x : undefined }

export interface ReadChart {
  def: Omit<ChartDef, 'id' | 'anchor'>
  /** The PivotTable the chart belongs to, by name. */
  pivot?: { sheet: string; name: string }
  /** The file's axis ids and series numbers, for writing changes back into it. */
  axisIds: Partial<Record<AxisId | 'ser', string>>
  series: string[]
}

const KINDS: Record<string, ChartType> = {
  barChart: 'column', bar3DChart: 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pieOfPie', doughnutChart: 'doughnut',
  scatterChart: 'scatter', bubbleChart: 'bubble', radarChart: 'radar', stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface'
}
const NAMES_3D: Record<string, string> = { bar3DChart: '3-D Column', line3DChart: '3-D Line', area3DChart: '3-D Area', pie3DChart: '3-D Pie', surface3DChart: '3-D Surface' }

/** Reference or constants of a data source element. */
function source(n: XNode | undefined): string | undefined {
  if (!n) return undefined
  const f = path(n, 'numRef', 'f')?.text ?? path(n, 'strRef', 'f')?.text ?? path(n, 'multiLvlStrRef', 'f')?.text
  if (f !== undefined) return f.trim() || undefined
  const lit = child(n, 'numLit') ?? child(n, 'strLit')
  if (!lit) return undefined
  const count = numOf(lit, 'ptCount') ?? 0, text = local(lit.name) === 'strLit', by = new Map(children(lit, 'pt').map((p) => [Number(p.attrs.idx), child(p, 'v')?.text ?? '']))
  if (!count || count > 1000) return undefined
  return `{${Array.from({ length: count }, (_, i) => (text ? `"${(by.get(i) ?? '').replace(/"/g, '""')}"` : by.get(i) ?? '0')).join(',')}}`
}

const POS: Record<string, LabelPosition> = { ctr: 'center', inEnd: 'insideEnd', inBase: 'insideBase', outEnd: 'outsideEnd', t: 'above', b: 'below', l: 'left', r: 'right', bestFit: 'bestFit' }

class Reader {
  /** Format of the whole chart: what elements repeat of it is not theirs. */
  all: TextFormat | undefined
  constructor(private readonly def: Omit<ChartDef, 'id' | 'anchor'>) {}

  text(tx: XNode | undefined, size: number, color?: string): TextFormat | undefined {
    const t = readText(tx, size, color)
    if (!t || !this.all) return t
    const out = { ...t }, a = this.all
    for (const k of ['color', 'bold', 'italic', 'font'] as const) if (out[k] === a[k]) delete out[k]
    if (a.size && out.size !== undefined && (Math.abs(out.size - a.size) < 0.01 || (size === TITLE_PT && Math.abs(out.size - a.size * 1.2) < 0.06))) delete out.size
    return Object.keys(out).length ? out : undefined
  }

  labels(d: XNode, kind: ChartType, stacked: boolean): DataLabels | undefined {
    const show = (n: string) => on(d, n)
    const ext = findAll(d, 'showDataLabelsRange')[0], cells = !!ext && ext.attrs.val !== '0'
    const parts = { value: show('showVal'), category: show('showCatName'), series: show('showSerName'), percent: show('showPercent'), bubbleSize: show('showBubbleSize') }
    if (!cells && !Object.values(parts).some(Boolean)) return undefined
    const out: DataLabels = {}, pie = PIE_TYPES.has(kind), only = Object.entries(parts).filter(([, v]) => v).map(([k]) => k)
    // Just the usual content says nothing.
    if (cells || only.length !== 1 || only[0] !== (pie ? 'percent' : 'value')) for (const k of only) out[k as 'value'] = true
    if (cells) out.cells = ''
    if (show('showLegendKey')) out.legendKey = true
    const p = val(d, 'dLblPos') as keyof typeof POS | undefined, position = p ? POS[p] : kind === 'line' || kind === 'scatter' || kind === 'stock' ? 'right' : undefined
    const auto: LabelPosition | undefined = pie ? 'bestFit' : kind === 'line' || kind === 'scatter' ? 'above' : kind === 'column' || kind === 'bar' ? (stacked ? 'center' : 'outsideEnd') : kind === 'bubble' || kind === 'stock' ? 'right' : undefined
    if (position && position !== auto) out.position = position
    const f = child(d, 'numFmt')
    if (f && f.attrs.sourceLinked !== '1' && f.attrs.formatCode && f.attrs.formatCode !== 'General') out.numberFormat = f.attrs.formatCode
    const sep = child(d, 'separator')
    if (sep && sep.text !== ', ') out.separator = sep.text
    const sp = child(d, 'spPr')
    const shape = shapeOf(lessAutoFill(readFill(sp), null), lessAuto(readLine(sp), null))
    if (shape) Object.assign(out, shape)
    const t = this.text(child(d, 'txPr') ?? path(d, 'tx', 'rich'), TEXT_PT, AUTO.label)
    if (t) out.text = t
    const lead = pie ? val(d, 'showLeaderLines') : findAll(d, 'showLeaderLines')[0]?.attrs.val
    if (lead === '0' && pie) out.leaderLines = false
    if (lead === '1' && !pie) out.leaderLines = true
    return out
  }

  marker(m: XNode | undefined, color: string): MarkerFormat | undefined {
    if (!m) return undefined
    const symbol = val(m, 'symbol'), out: MarkerFormat = { symbol: symbol === 'picture' ? 'square' : ((symbol ?? 'auto') as MarkerSymbol) }
    if (symbol === 'none') return out
    const size = numOf(m, 'size')
    if (size !== undefined && size !== 5) out.size = size
    const sp = child(m, 'spPr'), fill = lessAutoFill(readFill(sp), color), line = lessAuto(readLine(sp), color, 0.75)
    if (fill) out.fill = fill
    if (line) out.line = line
    return out
  }

  trendline(t: XNode, color: string): Trendline {
    const type = ({ linear: 'linear', exp: 'exponential', log: 'logarithmic', poly: 'polynomial', power: 'power', movingAvg: 'movingAverage' } as const)[val(t, 'trendlineType') ?? 'linear'] ?? 'linear'
    const out: Trendline = { type }
    const name = child(t, 'name')?.text
    if (name) out.name = name
    if (type === 'polynomial') out.order = numOf(t, 'order') ?? 2
    if (type === 'movingAverage') out.period = numOf(t, 'period') ?? 2
    for (const k of ['forward', 'backward'] as const) if (numOf(t, k)) out[k] = numOf(t, k)
    if (numOf(t, 'intercept') !== undefined) out.intercept = numOf(t, 'intercept')
    if (on(t, 'dispEq')) out.equation = true
    if (on(t, 'dispRSqr')) out.r2 = true
    const line = lessAuto(readLine(child(t, 'spPr')), color, 1.5, 'sysDot')
    // A solid line is a choice: the automatic one is dotted.
    const ln = path(t, 'spPr', 'ln')
    if (ln && !line?.dash && child(ln, 'prstDash')?.attrs.val !== 'sysDot') out.line = { ...line, dash: 'solid' }
    else if (line) out.line = line
    return out
  }

  errorBars(e: XNode): ErrorBars {
    const type = ({ fixedVal: 'fixed', percentage: 'percent', stdDev: 'stdDev', stdErr: 'stdErr', cust: 'custom' } as const)[val(e, 'errValType') ?? 'fixedVal'] ?? 'fixed'
    const out: ErrorBars = { show: (val(e, 'errBarType') ?? 'both') as ErrorBars['show'], type }
    if (val(e, 'errDir') === 'x') out.axis = 'x'
    if (type !== 'custom' && type !== 'stdErr') out.value = numOf(e, 'val') ?? 1
    if (type === 'custom') for (const k of ['plus', 'minus'] as const) { const f = source(child(e, k)); if (f) out[k] = f }
    if (on(e, 'noEndCap')) out.noCap = true
    const line = lessAuto(readLine(child(e, 'spPr')), AUTO.error, 0.75)
    if (line) out.line = line
    return out
  }

  series(ser: XNode, kind: ChartType, groupLabels: XNode | undefined, stacked: boolean): ChartSeries {
    const s: ChartSeries = { values: '' }, idx = numOf(ser, 'idx') ?? 0
    const auto = accentColor(idx), pie = PIE_TYPES.has(kind), xy = isXY(kind)
    const tx = child(ser, 'tx'), txRef = path(tx, 'strRef', 'f')?.text
    if (txRef) s.name = txRef.trim()
    else if (child(tx, 'v')) s.name = child(tx, 'v')!.text
    if (xy) {
      s.values = source(child(ser, 'yVal')) ?? ''
      const x = source(child(ser, 'xVal'))
      if (x) s.xValues = x
      const z = kind === 'bubble' ? source(child(ser, 'bubbleSize')) : undefined
      if (z) s.sizes = z
    } else {
      s.values = source(child(ser, 'val')) ?? ''
      const c = source(child(ser, 'cat'))
      if (c) s.categories = c
    }
    // Colours: the fill of areas, the line of lines.
    const sp = child(ser, 'spPr'), fill = readFill(sp), line = readLine(sp), stroke = kind === 'line' || kind === 'scatter' || kind === 'stock' || (kind === 'radar' && !this.def.style?.filled)
    const markerFill = readFill(path(ser, 'marker', 'spPr'))
    const own = stroke ? (line && !line.none ? line.color : undefined) ?? (kind === 'scatter' || kind === 'stock' ? markerFill?.color : undefined) : fill?.color
    if (own !== undefined && own !== auto && !pie) s.color = own
    const color = s.color ?? auto
    if (!stroke) {
      if (fill?.gradient) s.fill = { gradient: fill.gradient }
      else if (fill && !pie) { if (fill.none) s.fill = { none: true }; else if (fill.transparency) s.fill = { transparency: fill.transparency } }
      const l = lessAuto(line, kind === 'bubble' || pie ? 'bg1' : null, pie ? 1.5 : 0.75)
      if (l) s.line = l
    } else if (kind === 'line' || kind === 'radar') {
      const l = lessAuto(line, color, 2.25)
      if (l) s.line = l
    }
    if (on(ser, 'invertIfNegative') && (kind === 'column' || kind === 'bar')) s.invertIfNegative = true
    if (pie && numOf(ser, 'explosion')) s.explosion = numOf(ser, 'explosion')
    const trends = children(ser, 'trendline').map((t) => this.trendline(t, color)), errors = children(ser, 'errBars').map((e) => this.errorBars(e))
    if (trends.length) s.trendlines = trends
    if (errors.length) s.errorBars = errors
    if (on(ser, 'smooth')) s.smooth = true

    // Points: formats, then labels of their own.
    const points = new Map<number, PointFormat>()
    const point = (i: number) => { let p = points.get(i); if (!p) points.set(i, (p = { index: i })); return p }
    const n = numOf(path(ser, 'val', 'numRef', 'numCache') ?? path(ser, 'val', 'numLit'), 'ptCount') ?? Infinity
    for (const d of children(ser, 'dPt')) {
      const i = numOf(d, 'idx')
      if (i === undefined) continue
      const dsp = child(d, 'spPr'), vary = pie || this.def.varyColors
      const was = vary ? accentColor(i) : color
      if (stroke) {
        const m = this.marker(child(d, 'marker'), color), l = lessAuto(readLine(dsp), color, 2.25)
        if (m && (m.fill || m.line || m.size !== undefined || (m.symbol && m.symbol !== 'circle' && m.symbol !== 'auto'))) point(i).marker = m
        if (l && JSON.stringify(l) !== JSON.stringify(s.line)) point(i).line = l
      } else {
        const f = lessAutoFill(readFill(dsp), was), l = lessAuto(readLine(dsp), kind === 'bubble' || pie ? 'bg1' : null, pie ? 1.5 : 0.75)
        if (f) point(i).fill = f
        if (l && JSON.stringify(l) !== JSON.stringify(s.line)) point(i).line = l
      }
      const ex = numOf(d, 'explosion')
      if (ex !== undefined && ex !== s.explosion && i <= n) point(i).explosion = ex
    }
    const dl = child(ser, 'dLbls') ?? groupLabels
    if (dl && !on(dl, 'delete')) {
      const all = this.labels(dl, kind, stacked), cells = findAll(ser, 'datalabelsRange')[0], range = child(cells, 'f')?.text.trim()
      const fixCells = (l: DataLabels) => { if (l.cells === '') { if (range) l.cells = range; else delete l.cells } }
      if (all) { fixCells(all); s.labels = all }
      for (const d of children(dl, 'dLbl')) {
        const i = numOf(d, 'idx')
        if (i === undefined) continue
        if (on(d, 'delete')) { if (all) point(i).label = { hidden: true }; continue }
        const l: PointLabel = { ...this.labels(d, kind, stacked) }
        fixCells(l)
        const rich = path(d, 'tx', 'rich')
        // Text made of fields ([VALUE], [CELLRANGE]) says the same as the switches do.
        if (rich && !findAll(rich, 'fld').length) l.custom = plainText(rich)
        const at = path(d, 'layout', 'manualLayout'), x = numOf(at, 'x'), y = numOf(at, 'y')
        if (x || y) l.offset = { x: x ?? 0, y: y ?? 0 }
        for (const k of Object.keys(l) as (keyof PointLabel)[]) if (all && JSON.stringify(l[k]) === JSON.stringify((all as PointLabel)[k])) delete l[k]
        if (Object.keys(l).length || !all) point(i).label = l
      }
      // Excel writes a label for every point when the texts come from cells.
      if (!all && range && s.values && [...points.values()].some((p) => p.label?.cells)) {
        const first = [...points.values()].find((p) => p.label?.cells)!.label!
        const { offset: _o, custom: _c, ...rest } = first
        s.labels = rest
        for (const p of points.values()) if (p.label) { for (const k of Object.keys(p.label) as (keyof PointLabel)[]) if (JSON.stringify(p.label[k]) === JSON.stringify((rest as PointLabel)[k])) delete p.label[k]; if (!Object.keys(p.label).length) delete p.label }
      }
    }
    const list = [...points.values()].filter((p) => Object.keys(p).length > 1).sort((a, b) => a.index - b.index)
    if (list.length) s.points = list
    return s
  }

  axis(ax: XNode, id: AxisId, kind: ChartType): AxisFormat {
    const f: AxisFormat = {}, scaling = child(ax, 'scaling'), isVal = local(ax.name) === 'valAx', second = id === 'val2' || id === 'cat2', xy = isXY(kind)
    if (on(ax, 'delete')) { if (id !== 'cat2') f.hidden = true } else if (id === 'cat2') f.hidden = false
    const log = numOf(scaling, 'logBase')
    if (log) f.log = log
    for (const k of ['min', 'max'] as const) if (numOf(scaling, k) !== undefined) f[k] = numOf(scaling, k)
    if (val(scaling, 'orientation') === 'maxMin') f.reverse = true
    const at = numOf(ax, 'crossesAt'), cr = val(ax, 'crosses')
    if (at !== undefined) f.crosses = at
    else if (cr === 'min' || (second && id === 'val2' && cr === 'autoZero')) f.crosses = 'min'
    else if (cr === 'max' && !second) f.crosses = 'max'
    else if (id === 'cat2' && cr === 'autoZero' && !on(ax, 'delete')) f.crosses = 0
    const nf = child(ax, 'numFmt')
    if (nf && nf.attrs.sourceLinked !== '1' && nf.attrs.formatCode && !(nf.attrs.formatCode === 'General') && !(this.def.stacked === 'percent' && nf.attrs.formatCode === '0%')) f.numberFormat = nf.attrs.formatCode
    const tick = (n: string): TickMark | undefined => { const v = val(ax, n); return v === 'in' ? 'inside' : v === 'out' ? 'outside' : v === 'cross' ? 'cross' : undefined }
    if (tick('majorTickMark')) f.majorTick = tick('majorTickMark')
    if (tick('minorTickMark')) f.minorTick = tick('minorTickMark')
    const pos = val(ax, 'tickLblPos')
    if (pos === 'low' || pos === 'high' || pos === 'none') f.labels = pos
    const sp = child(ax, 'spPr'), line = lessAuto(readLine(sp), isVal && !xy ? null : xy ? AUTO.xyAxis : AUTO.axis, 0.75)
    if (line) f.line = line
    const tx = child(ax, 'txPr'), t = this.text(tx, TEXT_PT, AUTO.text), rot = readRotation(tx)
    if (t) f.text = t
    if (rot !== undefined) f.rotation = rot
    const major = child(ax, 'majorGridlines'), minor = child(ax, 'minorGridlines')
    if (id !== 'val') f.majorGrid = !!major
    if (minor) f.minorGrid = true
    const gl = lessAuto(readLine(child(major, 'spPr')), AUTO.grid, 0.75), ml = lessAuto(readLine(child(minor, 'spPr')), AUTO.minorGrid, 0.75)
    if (gl) f.majorGridLine = gl
    if (ml) f.minorGridLine = ml
    if (isVal || local(ax.name) === 'dateAx') for (const [k, tag] of [['major', 'majorUnit'], ['minor', 'minorUnit']] as const) if (numOf(ax, tag)) f[k] = numOf(ax, tag)
    if (local(ax.name) === 'dateAx') {
      if (!on(ax, 'auto', true)) f.type = 'date'
      const u = (n: string) => val(ax, n) as AxisFormat['baseUnit']
      if (u('baseTimeUnit')) f.baseUnit = u('baseTimeUnit')
      if (u('majorTimeUnit')) f.majorUnit = u('majorTimeUnit')
      if (u('minorTimeUnit')) f.minorUnit = u('minorTimeUnit')
    } else if (local(ax.name) === 'catAx') {
      if (!on(ax, 'auto', true)) f.type = 'text'
      if (numOf(ax, 'tickLblSkip')) f.labelInterval = numOf(ax, 'tickLblSkip')
      if (numOf(ax, 'tickMarkSkip')) f.tickInterval = numOf(ax, 'tickMarkSkip')
      if (on(ax, 'noMultiLvlLbl')) f.multiLevel = false
    }
    const units = child(ax, 'dispUnits')
    if (units) {
      const u = val(units, 'builtInUnit') as DisplayUnits | undefined, own = numOf(units, 'custUnit')
      if (u || own) { f.displayUnits = u ?? own; if (!child(units, 'dispUnitsLbl')) f.unitsLabel = false }
    }
    const title = child(ax, 'title')
    if (title) {
      const r = path(title, 'tx', 'strRef', 'f')?.text
      if (r) f.titleRef = r.trim()
      else if (second) { const text = plainText(path(title, 'tx', 'rich')); if (text) f.title = text }
      const tt = this.text(path(title, 'tx', 'rich') ?? child(title, 'txPr'), AXIS_TITLE_PT, AUTO.text)
      if (tt) f.titleText = tt
      const l = layout(title)
      if (l) f.titleLayout = { x: l.x, y: l.y }
    }
    return f
  }
}

function layout(n: XNode | undefined): (LayoutRect & { target?: string }) | undefined {
  const m = path(n, 'layout', 'manualLayout')
  const x = numOf(m, 'x'), y = numOf(m, 'y')
  if (x === undefined || y === undefined || val(m, 'xMode') !== 'edge' || val(m, 'yMode') !== 'edge') return undefined
  return { x, y, w: numOf(m, 'w') ?? 0, h: numOf(m, 'h') ?? 0, ...(val(m, 'layoutTarget') ? { target: val(m, 'layoutTarget') } : {}) }
}

/** Parse a chartSpace part. Null when it has nothing we can plot. */
export function readClassicChart(xml: string): ReadChart | null {
  const root = parseXml(xml)
  const chart = child(root, 'chart'), plot = child(chart, 'plotArea')
  if (!plot) return null
  const groups = plot.children.filter((c) => KINDS[local(c.name)])
  if (!groups.length) return null
  const def: ReadChart['def'] = { type: 'column', series: [] }
  const r = new Reader(def)
  r.all = readText(child(root, 'txPr'), 10)
  if (r.all) def.text = r.all

  // --- types and stacking first: other parts depend on them
  const typeOf = (g: XNode): ChartType => { const k = KINDS[local(g.name)]; return k === 'column' && val(g, 'barDir') === 'bar' ? 'bar' : k === 'pieOfPie' && val(g, 'ofPieType') === 'bar' ? 'barOfPie' : k }
  const types = new Set(groups.map(typeOf))
  def.type = types.size === 1 ? [...types][0] : types.size === 2 && types.has('stock') && types.has('column') ? 'stock' : 'combo'
  for (const g of groups) { const how = val(g, 'grouping'); if (how === 'stacked') def.stacked = 'stacked'; if (how === 'percentStacked') def.stacked = 'percent' }
  const three = groups.map((g) => NAMES_3D[local(g.name)]).find(Boolean)
  if (three) def.from3d = three === '3-D Column' && def.type === 'bar' ? '3-D Bar' : three
  const style: Record<string, unknown> = {}
  if (types.has('radar') && val(groups[0], 'radarStyle') === 'filled') { style.filled = true; def.style = style }
  const pie = PIE_TYPES.has(def.type), xy = isXY(def.type)
  const allSer = groups.flatMap((g) => children(g, 'ser').map((ser) => ({ g, ser })))
  const vary = groups.some((g) => on(g, 'varyColors'))
  if (pie && !vary) def.varyColors = false
  if ((def.type === 'column' || def.type === 'bar') && vary && allSer.length === 1 && !child(child(allSer[0].ser, 'spPr'), 'solidFill')) def.varyColors = true

  // --- axes
  const axisIds: ReadChart['axisIds'] = {}
  const ids = (g: XNode) => children(g, 'axId').map((a) => a.attrs.val)
  const axes = new Map(plot.children.filter((c) => /^(cat|val|date|ser)Ax$/.test(local(c.name))).map((c) => [val(c, 'axId') ?? '', c]))
  const first = ids(groups[0]).join()
  const pairOf = (g: XNode): [string | undefined, string | undefined] => {
    const own = ids(g).filter((i) => axes.has(i)), value = own.filter((i) => local(axes.get(i)!.name) === 'valAx'), cat = own.find((i) => /^(cat|date)Ax$/.test(local(axes.get(i)!.name)))
    if (cat) return [cat, value[0]]
    // Two value axes: x comes first.
    const x = value.find((i) => /^[bt]$/.test(val(axes.get(i), 'axPos') ?? '')) ?? value[0]
    return [x, value.find((i) => i !== x)]
  }
  ;[axisIds.cat, axisIds.val] = pairOf(groups[0])
  const third = ids(groups[0]).find((i) => axes.has(i) && local(axes.get(i)!.name) === 'serAx')
  if (third) axisIds.ser = third
  const secondGroup = groups.find((g) => ids(g).join() !== first)
  if (secondGroup) [axisIds.cat2, axisIds.val2] = pairOf(secondGroup)

  // --- series
  const read: { s: ChartSeries; ser: XNode; type: ChartType; order: number }[] = []
  for (const g of groups) {
    const type = typeOf(g), grouping = val(g, 'grouping'), piled = grouping === 'stacked' || grouping === 'percentStacked'
    for (const ser of children(g, 'ser')) {
      const s = r.series(ser, type, child(g, 'dLbls'), piled)
      if (!s.values) continue
      if (def.type === 'combo' || (def.type === 'stock' && type !== 'stock')) s.chartType = type
      if (ids(g).join() !== first) s.secondaryAxis = true
      read.push({ s, ser, type, order: numOf(ser, 'order') ?? read.length })
    }
  }
  if (!read.length) return null
  // Groups are stored by type; the order of the series is their own (it matters for one type only).
  if (types.size === 1) read.sort((a, b) => a.order - b.order)
  def.series = read.map((x) => x.s)

  // Labels all series share are the chart's.
  const texts = def.series.map((s) => JSON.stringify(s.labels ?? null))
  if (texts.every((t) => t === '{}')) { def.dataLabels = true; for (const s of def.series) delete s.labels } else if (def.dataLabels) delete def.dataLabels

  // Markers and lines: the plain cases are one setting of the chart.
  const markers = read.filter((x) => x.type === 'line' || x.type === 'radar' || x.type === 'stock').map((x) => {
    const g = groups.find((q) => q.children.includes(x.ser))!, m = child(x.ser, 'marker'), color = x.s.color ?? accentColor(numOf(x.ser, 'idx') ?? 0)
    const showing = m || (x.type === 'line' ? on(g, 'marker') : x.type === 'radar' && val(g, 'radarStyle') === 'marker')
    return { x, m: m ? r.marker(m, color) : showing ? ({ symbol: 'auto' } as MarkerFormat) : undefined }
  })
  const plain = (m: MarkerFormat | undefined, symbol: MarkerSymbol) => !!m && m.symbol === symbol && Object.keys(m).length === 1
  if (markers.length && markers.every(({ m }) => plain(m, 'circle'))) style.markers = true
  else if (!style.filled) for (const { x, m } of markers) if (m && !plain(m, 'none')) x.s.marker = m
  const dots = read.filter((x) => x.type === 'scatter')
  if (dots.length) {
    const lines = dots.map((x) => ({ x, l: readLine(child(x.ser, 'spPr')), color: x.s.color ?? accentColor(numOf(x.ser, 'idx') ?? 0) }))
    const styleOf = val(groups.find((g) => local(g.name) === 'scatterChart'), 'scatterStyle')
    const extra = lines.map(({ l, color }) => (l?.none || (!l && styleOf === 'marker') ? null : lessAuto(l, color, 2.25) ?? {}))
    if (extra.every((e) => e && !Object.keys(e).length)) style.lines = true
    else if (extra.some((e) => e)) extra.forEach((e, i) => { lines[i].x.s.line = e ? { ...e, ...(Object.keys(e).length ? {} : { width: 2.25 }) } : { none: true } })
    else if (def.type === 'combo') lines.forEach(({ x }) => { x.s.line = { none: true } })
    const ms = dots.map((x, i) => (child(x.ser, 'marker') ? r.marker(child(x.ser, 'marker'), lines[i].color) : ({ symbol: 'auto' } as MarkerFormat)))
    if (ms.every((m) => plain(m, 'none'))) style.markers = false
    else ms.forEach((m, i) => { if (!plain(m, 'circle')) dots[i].s.marker = m })
  }
  if (read.some((x) => x.type === 'stock')) for (const x of read) if (x.type === 'stock') { const l = lessAuto(readLine(child(x.ser, 'spPr')), x.s.color ?? accentColor(numOf(x.ser, 'idx') ?? 0), 2.25); if (l && !l.none) x.s.line = l }

  // --- axes
  if (!pie) {
    const out: NonNullable<ChartOptions['axes']> = {}
    for (const id of ['cat', 'val', 'cat2', 'val2'] as const) {
      const ax = axes.get(axisIds[id] ?? '')
      if (!ax) continue
      const f = r.axis(ax, id, def.type)
      if (id === 'val') { if (!child(ax, 'majorGridlines')) def.gridlines = false; if (!xy) { const b = val(ax, 'crossBetween'); if (b && (b === 'between') !== autoBetween(def)) f.between = b === 'between' } }
      if (id === 'val2' && !xy) { const b = val(ax, 'crossBetween'); if (b && (b === 'between') !== autoBetween(def)) f.between = b === 'between' }
      out[id] = f
    }
    const auto = xy && def.gridlines !== false
    if (out.cat?.majorGrid === auto) delete out.cat.majorGrid
    for (const id of ['cat2', 'val2'] as const) if (out[id]?.majorGrid === false) delete out[id]!.majorGrid
    for (const id of Object.keys(out) as AxisId[]) if (!Object.keys(out[id]!).length) delete out[id]
    if (Object.keys(out).length) def.axes = out
    const horizontal = def.type === 'bar', title = (id: AxisId) => { const t = child(axes.get(axisIds[id] ?? ''), 'title'); return t && !path(t, 'tx', 'strRef') ? plainText(path(t, 'tx', 'rich')) : '' }
    const xt = title(horizontal ? 'val' : 'cat'), yt = title(horizontal ? 'cat' : 'val')
    if (xt) def.xAxisTitle = xt
    if (yt) def.yAxisTitle = yt
  }

  // --- groups
  const second = (g: XNode) => ids(g).join() !== first
  for (const g of groups) {
    const kind = local(g.name), type = typeOf(g)
    if (type === 'column' || type === 'bar') {
      const gap = numOf(g, 'gapWidth') ?? 150, lap = numOf(g, 'overlap') ?? 0, d = { stacked: def.stacked, type }
      if (gap !== autoGap(d, type)) def[second(g) ? 'gapWidth2' : 'gapWidth'] = gap
      else if (second(g) && def.gapWidth !== undefined) def.gapWidth2 = gap
      if (kind === 'barChart' && lap !== autoOverlap(d, type) && !(children(g, 'ser').length < 2 && !child(g, 'overlap'))) def[second(g) ? 'overlap2' : 'overlap'] = lap
      else if (second(g) && def.overlap !== undefined) def.overlap2 = lap
      if (child(g, 'serLines')) style.seriesLines = true
    }
    const one = (tag: string) => { const n = child(g, tag); return n ? lessAuto(readLine(child(n, 'spPr')), AUTO.lines, 0.75) ?? {} : undefined }
    if (one('dropLines')) def.dropLines = one('dropLines')
    if (one('hiLowLines') && (kind !== 'stockChart' || Object.keys(one('hiLowLines')!).length)) def.highLowLines = one('hiLowLines')
    const ud = child(g, 'upDownBars')
    if (ud) {
      const gap = numOf(ud, 'gapWidth') ?? 150
      const bar = (tag: string, fill: string) => { const sp = path(ud, tag, 'spPr'); return shapeOf(lessAutoFill(readFill(sp), fill), lessAuto(readLine(sp), AUTO.lines, 0.75)) }
      const up = bar('upBars', 'bg1'), down = bar('downBars', AUTO.lines), o = { ...(gap === 150 ? {} : { gapWidth: gap }), ...(up ? { up } : {}), ...(down ? { down } : {}) }
      if (kind !== 'stockChart' || Object.keys(o).length) def.upDownBars = o
    }
    if (pie) {
      const a = numOf(g, 'firstSliceAng'), hole = numOf(g, 'holeSize')
      if (a) def.firstSlice = a
      if (kind === 'doughnutChart' && (hole ?? 10) !== AUTO_HOLE) def.hole = hole ?? 10
      if (kind === 'ofPieChart') {
        const by = ({ pos: 'position', val: 'value', percent: 'percent', cust: 'custom' } as Partial<Record<string, PieSplit['by']>>)[val(g, 'splitType') ?? ''], at = numOf(g, 'splitPos'), size = numOf(g, 'secondPieSize'), gap = numOf(g, 'gapWidth')
        const split = { by: by ?? 'auto', ...(at !== undefined && by && by !== 'custom' ? { at } : {}), ...(by === 'custom' ? { points: children(child(g, 'custSplit'), 'secondPiePt').map((p) => Number(p.attrs.val)) } : {}), ...(size !== undefined && size !== 75 ? { size } : {}) }
        if (split.by !== 'auto' || split.size !== undefined) def.split = split
        if (gap !== undefined && gap !== 100) def.gapWidth = gap
      }
    }
    if (type === 'bubble') {
      const s = numOf(g, 'bubbleScale')
      if (s !== undefined && s !== 100) def.bubbleScale = s
      if (on(g, 'showNegBubbles')) style.negativeBubbles = true
      if (val(g, 'sizeRepresents') === 'w') def.bubbleSizeIsWidth = true
    }
    if (type === 'surface' && on(g, 'wireframe')) def.wireframe = true
  }
  if (Object.keys(style).length) def.style = style

  // --- title, legend, areas
  const t = child(chart, 'title'), deleted = on(chart, 'autoTitleDeleted')
  if (t) {
    const f = path(t, 'tx', 'strRef', 'f')?.text
    if (f) def.titleRef = f.trim()
    else if (child(t, 'tx')) def.title = plainText(path(t, 'tx', 'rich'))
    const tt = r.text(path(t, 'tx', 'rich') ?? child(t, 'txPr'), TITLE_PT, AUTO.title), l = layout(t), sp = child(t, 'spPr'), shape = shapeOf(lessAutoFill(readFill(sp), null), lessAuto(readLine(sp), null))
    if (tt) def.titleText = tt
    if (l) def.titleLayout = { x: l.x, y: l.y }
    if (shape) def.titleFormat = shape
    if (on(t, 'overlay')) def.titleOverlay = true
  } else if (deleted || def.series.length !== 1) def.title = ''
  const legend = child(chart, 'legend'), pos = val(legend, 'legendPos')
  def.legend = !legend ? 'none' : pos === 'l' ? 'left' : pos === 't' ? 'top' : pos === 'b' ? 'bottom' : 'right'
  if (legend) {
    const lt = r.text(child(legend, 'txPr'), TEXT_PT, AUTO.text), l = layout(legend), sp = child(legend, 'spPr'), shape = shapeOf(lessAutoFill(readFill(sp), null), lessAuto(readLine(sp), null))
    const gone = children(legend, 'legendEntry').filter((e) => on(e, 'delete')).map((e) => numOf(e, 'idx') ?? 0)
    if (lt) def.legendText = lt
    if (l) def.legendLayout = { x: l.x, y: l.y, w: l.w, h: l.h }
    if (shape) def.legendFormat = shape
    if (gone.length) def.legendHidden = gone
    if (on(legend, 'overlay')) def.legendOverlay = true
  }
  const pl = layout(plot)
  if (pl && pl.w > 0 && pl.h > 0) def.plotLayout = { x: pl.x, y: pl.y, w: pl.w, h: pl.h, ...(pl.target === 'inner' ? {} : { outer: true }) }
  const psp = child(plot, 'spPr'), pshape = shapeOf(lessAutoFill(readFill(psp), null), lessAuto(readLine(psp), null))
  if (pshape) def.plotArea = pshape
  const csp = child(root, 'spPr'), area = { ...shapeOf(lessAutoFill(readFill(csp), 'bg1'), lessAuto(readLine(csp), AUTO.border, 0.75)), ...(on(root, 'roundedCorners') ? { rounded: true } : {}) }
  if (Object.keys(area).length) def.area = area
  const table = child(plot, 'dTable')
  if (table) {
    const tt = r.text(child(table, 'txPr'), TEXT_PT, AUTO.text)
    def.dataTable = { ...(on(table, 'showKeys') ? {} : { keys: false }), ...(on(table, 'showHorzBorder') ? {} : { horizontal: false }), ...(on(table, 'showVertBorder') ? {} : { vertical: false }), ...(on(table, 'showOutline') ? {} : { outline: false }), ...(tt ? { text: tt } : {}) }
  }
  if (!on(chart, 'plotVisOnly', true)) def.plotHidden = true
  const blanks = val(chart, 'dispBlanksAs')
  if (blanks === 'span' || blanks === 'zero') def.blanks = blanks

  const out: ReadChart = { def, axisIds, series: read.map((x) => val(x.ser, 'idx') ?? '0') }
  const source = path(root, 'pivotSource', 'name')?.text
  if (source) {
    const m = /^(?:\[[^\]]*\])?(.*)!([^!]*)$/.exec(source.trim())
    if (m) out.pivot = { sheet: m[1].replace(/^'|'$/g, '').replace(/''/g, "'").replace(/^\[[^\]]*\]/, ''), name: m[2] }
    const zones = findAll(root, 'pivotOptions')[0]
    def.pivot = { id: '', ...(zones && on(zones, 'dropZonesVisible') ? {} : { buttons: false }) }
  }
  return out
}

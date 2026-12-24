/**
 * The chart types of Excel 2016 (histogram, Pareto, box and whisker, waterfall, treemap, sunburst,
 * funnel) as cx:chartSpace parts, both ways. Of map charts (regionMap) the model has the data and the
 * formats; projection, region and the cached outlines stay in the file's part.
 */
import type { ChartDef, ChartSeries, ChartType } from '../model/types'
import type { Workbook } from '../model/workbook'
import { AUTO, autoGap, AXIS_TITLE_PT, TEXT_PT, TITLE_PT, WHITE_LABELS } from '../charts/defaults'
import { readRef, resolveChartData, type ChartData } from '../charts/data'
import { saysNothing } from '../charts/labels'
import type { AxisFormat, AxisId, BoxOptions, ChartOptions, DataLabels, DisplayUnits, HistogramBins, LabelPosition, PointFormat, TextFormat } from '../charts/types'
import { fillXml, lessAuto, lessAutoFill, lnXml, plainText, readFill, readLine, readText, shapeOf, solidXml, spPrXml } from './drawingml'
import { escapeXml } from './ooxml'
import { child, children, parseXml, path, type XNode } from './xmlTree'

export const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
export const NS_CX2 = 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex'
export const NS_CX4 = 'http://schemas.microsoft.com/office/drawing/2016/5/10/chartex'
export const REL_CHARTEX = 'http://schemas.microsoft.com/office/2014/relationships/chartEx'
export const CT_CHARTEX = 'application/vnd.ms-office.chartex+xml'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const LAYOUT: Partial<Record<ChartType, string>> = { histogram: 'clusteredColumn', pareto: 'clusteredColumn', boxWhisker: 'boxWhisker', waterfall: 'waterfall', treemap: 'treemap', sunburst: 'sunburst', funnel: 'funnel', map: 'regionMap' }
const bare = (f: string) => escapeXml(f.replace(/^=/, ''))
const num = (v: number) => String(Number(v.toPrecision(12)))

// ---------------------------------------------------------------------------
// writing
// ---------------------------------------------------------------------------

interface Ctx { wb: Workbook; sheetId: string; def: ChartDef; data: ChartData }

function dim(ctx: Ctx, tag: 'strDim' | 'numDim', type: string, f: string): string {
  const cells = readRef(ctx.wb, ctx.sheetId, f, 0, !!ctx.def.plotHidden), vals = cells?.values ?? [], [rows, cols] = cells?.shape ?? [vals.length, 1]
  const across = rows === 1 && cols > 1, wide = tag === 'strDim' && rows > 1 && cols > 1, n = wide ? rows : vals.length
  const pt = (i: number, v: unknown) => (v === null || v === undefined || v === '' ? '' : `<cx:pt idx="${i}">${escapeXml(typeof v === 'object' ? (v as { code: string }).code : String(v))}</cx:pt>`)
  // Several levels: the innermost first.
  const levels = Array.from({ length: wide ? cols : 1 }, (_, l) => `<cx:lvl ptCount="${n}"${tag === 'numDim' ? ` formatCode="${escapeXml(cells?.formats.find((x) => x) ?? 'General')}"` : ''}>${Array.from({ length: n }, (_x, i) => pt(i, wide ? vals[i * cols + (cols - 1 - l)] : tag === 'numDim' && typeof vals[i] !== 'number' ? null : vals[i])).join('')}</cx:lvl>`)
  return `<cx:${tag} type="${type}"><cx:f${across ? ' dir="row"' : ''}>${bare(f)}</cx:f>${levels.join('')}</cx:${tag}>`
}

const over = (def: ChartDef, t: TextFormat | undefined, title = false): TextFormat | undefined => (def.text ? { ...def.text, ...(title && def.text.size ? { size: def.text.size * 1.2 } : {}), ...t } : t)
function txPr(t: TextFormat | undefined, size: number, color: string, text?: string, rot?: number): string {
  if (!t && text === undefined && rot === undefined) return ''
  const attrs = `sz="${Math.round((t?.size ?? size) * 100)}" b="${t?.bold ? 1 : 0}"${t?.italic ? ' i="1"' : ''}`, inner = `${solidXml(t?.color ?? color)}${t?.font ? `<a:latin typeface="${escapeXml(t.font)}"/>` : ''}`
  return `<cx:txPr><a:bodyPr${rot === undefined ? '' : ` rot="${Math.round(rot * 60000)}" vert="horz"`}/><a:lstStyle/><a:p><a:pPr><a:defRPr ${attrs}>${inner}</a:defRPr></a:pPr>${text ? `<a:r><a:rPr lang="en-US" ${attrs}>${inner}</a:rPr><a:t>${escapeXml(text)}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></cx:txPr>`
}
const txData = (text: string, f?: string) => `<cx:tx><cx:txData>${f ? `<cx:f>${bare(f)}</cx:f>` : ''}<cx:v>${escapeXml(text)}</cx:v></cx:txData></cx:tx>`

const POS: Partial<Record<LabelPosition, string>> = { center: 'ctr', insideEnd: 'inEnd', insideBase: 'inBase', outsideEnd: 'outEnd', above: 't', below: 'b', left: 'l', right: 'r', bestFit: 'bestFit' }
const HIERARCHY = new Set<ChartType>(['treemap', 'sunburst'])
function labelsXml(ctx: Ctx, s: ChartSeries): string {
  const { def } = ctx, all: DataLabels | undefined = s.labels === false ? undefined : s.labels ?? (def.dataLabels ? {} : undefined)
  if (!all) return ''
  const body = (l: DataLabels) => (l.numberFormat ? `<cx:numFmt formatCode="${escapeXml(l.numberFormat)}" sourceLinked="0"/>` : '') + (l.fill || l.line ? spPrXml(l, undefined, undefined, 0.75, 'cx:spPr') : '') + txPr(over(def, l.text), TEXT_PT, WHITE_LABELS.has(def.type) ? 'bg1' : AUTO.label) +
    `<cx:visibility seriesName="${l.series ? 1 : 0}" categoryName="${l.category ? 1 : 0}" value="${l.value || saysNothing(l) ? 1 : 0}"/>` + (l.separator !== undefined ? `<cx:separator>${escapeXml(l.separator)}</cx:separator>` : '')
  const auto = def.type === 'waterfall' || def.type === 'histogram' || def.type === 'pareto' ? 'outEnd' : def.type === 'boxWhisker' ? 'r' : HIERARCHY.has(def.type) ? undefined : 'ctr'
  const at = (all.position && POS[all.position]) || auto
  const own = (s.points ?? []).filter((p) => p.label)
  return `<cx:dataLabels${at ? ` pos="${at}"` : ''}>${body(all)}${own.filter((p) => !p.label!.hidden).map((p) => `<cx:dataLabel idx="${p.index}"${p.label!.position && POS[p.label!.position] ? ` pos="${POS[p.label!.position]}"` : ''}>${body({ ...all, ...p.label })}</cx:dataLabel>`).join('')}${own.filter((p) => p.label!.hidden).map((p) => `<cx:dataLabelHidden idx="${p.index}"/>`).join('')}</cx:dataLabels>`
}

function layoutPr(def: ChartDef, s: ChartSeries): string {
  switch (def.type) {
    case 'waterfall': return `<cx:layoutPr>${def.connectors === false ? '<cx:visibility connectorLines="0"/>' : ''}<cx:subtotals>${(s.subtotals ?? []).map((i) => `<cx:idx val="${i}"/>`).join('')}</cx:subtotals></cx:layoutPr>`
    case 'treemap': return `<cx:layoutPr><cx:parentLabelLayout val="${def.parentLabels ?? 'overlapping'}"/></cx:layoutPr>`
    case 'boxWhisker': {
      const b = def.box ?? {}
      return `<cx:layoutPr><cx:visibility meanLine="${b.meanLine ? 1 : 0}" meanMarker="${b.mean === false ? 0 : 1}" nonoutliers="${b.innerPoints ? 1 : 0}" outliers="${b.outliers === false ? 0 : 1}"/><cx:statistics quartileMethod="${b.inclusive ? 'inclusive' : 'exclusive'}"/></cx:layoutPr>`
    }
    case 'histogram':
    case 'pareto': {
      const b = def.bins
      if (b?.by === 'category' || (!b && def.type === 'pareto' && s.categories)) return '<cx:layoutPr><cx:aggregation/></cx:layoutPr>'
      return `<cx:layoutPr><cx:binning intervalClosed="r"${b?.underflow !== undefined ? ` underflow="${num(b.underflow)}"` : ''}${b?.overflow !== undefined ? ` overflow="${num(b.overflow)}"` : ''}>${b?.by === 'width' && b.width ? `<cx:binSize val="${num(b.width)}"/>` : b?.by === 'count' && b.count ? `<cx:binCount val="${Math.round(b.count)}"/>` : ''}</cx:binning></cx:layoutPr>`
    }
    case 'map': return '<cx:layoutPr><cx:geography cultureLanguage="en-US" cultureRegion="US" attribution="Powered by Bing"/></cx:layoutPr>'
    default: return ''
  }
}

const TICKS = { inside: 'in', outside: 'out', cross: 'cross', none: 'none' } as const
function axisXml(ctx: Ctx, id: 'cat' | 'val' | 'val2', n: number): string {
  const { def, data } = ctx, f: AxisFormat = def.axes?.[id] ?? {}, cat = id === 'cat'
  const title = data.titles?.[id] ?? (id === 'cat' ? def.xAxisTitle : id === 'val' ? def.yAxisTitle : f.title)
  const v = (name: string, x: number | undefined, auto?: string) => (x !== undefined ? ` ${name}="${num(x)}"` : auto ? ` ${name}="${auto}"` : '')
  const scaling = cat ? `<cx:catScaling gapWidth="${num((def.gapWidth ?? autoGap(def)) / 100)}"/>` : `<cx:valScaling${v('max', f.max, id === 'val2' ? '1' : undefined)}${v('min', f.min, id === 'val2' ? '0' : undefined)}${v('majorUnit', f.major)}${v('minorUnit', f.minor)}/>`
  const grid = (tag: string, l: AxisFormat['line'], auto: string) => `<cx:${tag}>${l ? `<cx:spPr>${lnXml(l, auto)}</cx:spPr>` : ''}</cx:${tag}>`
  const major = id === 'val' ? def.gridlines !== false && def.type !== 'funnel' : !!f.majorGrid
  const units = id === 'val2' ? '<cx:units unit="percentage"/>' : typeof f.displayUnits === 'string' ? `<cx:units unit="${f.displayUnits}">${f.unitsLabel === false ? '' : '<cx:unitsLabel/>'}</cx:units>` : ''
  return `<cx:axis id="${n}"${f.hidden ? ' hidden="1"' : ''}>${scaling}` +
    (title || f.titleRef ? `<cx:title>${txData(title ?? '', f.titleRef)}${txPr(over(def, f.titleText), AXIS_TITLE_PT, AUTO.text, title ?? '')}</cx:title>` : '') + units +
    (major ? grid('majorGridlines', f.majorGridLine, AUTO.grid) : '') + (f.minorGrid ? grid('minorGridlines', f.minorGridLine, AUTO.minorGrid) : '') +
    (f.majorTick && f.majorTick !== 'none' ? `<cx:majorTickMarks type="${TICKS[f.majorTick]}"/>` : '') + (f.minorTick && f.minorTick !== 'none' ? `<cx:minorTickMarks type="${TICKS[f.minorTick]}"/>` : '') +
    (f.labels === 'none' ? '' : '<cx:tickLabels/>') + (f.numberFormat ? `<cx:numFmt formatCode="${escapeXml(f.numberFormat)}" sourceLinked="0"/>` : '') +
    (f.line ? `<cx:spPr>${lnXml(f.line, cat ? AUTO.axis : null)}</cx:spPr>` : '') + txPr(over(def, f.text), TEXT_PT, AUTO.text, undefined, f.rotation) + '</cx:axis>'
}

export function chartexXml(wb: Workbook, sheetId: string, def: ChartDef): string {
  const ctx: Ctx = { wb, sheetId, def, data: resolveChartData(wb, sheetId, def) }, type = def.type, hierarchy = HIERARCHY.has(type)
  const list = type === 'boxWhisker' ? def.series : def.series.slice(0, 1)
  const data = list.map((s, i) => `<cx:data id="${i}">${s.categories ? dim(ctx, 'strDim', 'cat', s.categories) : ''}${type === 'map' && ctx.data.series[i]?.labelTexts ? dim(ctx, 'strDim', 'colorStr', s.values) : dim(ctx, 'numDim', type === 'map' ? 'colorVal' : hierarchy ? 'size' : 'val', s.values)}</cx:data>`).join('')
  const pareto = type === 'pareto'
  const series = list.map((s, i) => {
    const shape = s.color || s.fill || s.line ? `<cx:spPr>${fillXml(s.fill, s.color)}${lnXml(s.line, undefined)}</cx:spPr>` : ''
    const pts = (s.points ?? []).filter((p) => p.fill || p.line).map((p) => `<cx:dataPt idx="${p.index}">${spPrXml(p, undefined, undefined, 0.75, 'cx:spPr')}</cx:dataPt>`).join('')
    const name = s.name ? txData(ctx.data.series[i]?.name ?? '', /!/.test(s.name) ? s.name : undefined) : ''
    return `<cx:series layoutId="${LAYOUT[type]}" uniqueId="{0000000${i.toString(16)}-4D59-4C65-8000-000000000000}">${name}${shape}${pts}${labelsXml(ctx, s)}<cx:dataId val="${i}"/>${layoutPr(def, s)}${pareto ? '<cx:axisId val="1"/>' : ''}</cx:series>`
  }).join('') + (pareto ? '<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="{00000001-4D59-4C65-8000-000000000000}"><cx:axisId val="2"/></cx:series>' : '')
  const axes = hierarchy || type === 'map' ? '' : axisXml(ctx, 'cat', 0) + (type === 'funnel' ? '' : axisXml(ctx, 'val', 1)) + (pareto ? axisXml(ctx, 'val2', 2) : '')

  const text = def.titleRef ? ctx.data.titles?.chart ?? '' : def.title ?? (list.length === 1 ? undefined : 'Chart Title')
  const title = def.title === '' && !def.titleRef ? '' : `<cx:title pos="t" align="ctr" overlay="${def.titleOverlay ? 1 : 0}">${text === undefined ? '' : txData(text, def.titleRef)}${def.titleFormat ? spPrXml(def.titleFormat, undefined, undefined, 0.75, 'cx:spPr') : ''}${text === undefined && !def.titleText && !def.text ? '' : txPr(over(def, def.titleText, true), TITLE_PT, AUTO.title, text)}</cx:title>`

  const pos = def.legend ?? (type === 'waterfall' || list.length > 1 ? 'bottom' : 'none')
  const legend = pos === 'none' ? '' : `<cx:legend pos="${{ right: 'r', left: 'l', top: 't', bottom: 'b' }[pos]}" align="ctr" overlay="${def.legendOverlay ? 1 : 0}">${def.legendFormat ? spPrXml(def.legendFormat, undefined, undefined, 0.75, 'cx:spPr') : ''}${txPr(over(def, def.legendText), TEXT_PT, AUTO.text)}</cx:legend>`
  const surface = def.plotArea ? `<cx:plotSurface>${spPrXml(def.plotArea, undefined, undefined, 0.75, 'cx:spPr')}</cx:plotSurface>` : ''
  const area = def.area?.fill || def.area?.line ? spPrXml(def.area, 'bg1', AUTO.border, 0.75, 'cx:spPr') : ''
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:cx="${NS_CX}"><cx:chartData>${data}</cx:chartData><cx:chart>${title}<cx:plotArea><cx:plotAreaRegion>${surface}${series}</cx:plotAreaRegion>${axes}</cx:plotArea>${legend}</cx:chart>${area}</cx:chartSpace>`
}
/** Whether our writer made this part (Excel gives its series other ids). */
export const isGeneratedChartex = (xml: string): boolean => xml.includes('-4D59-4C65-8000-000000000000}')

// ---------------------------------------------------------------------------
// reading
// ---------------------------------------------------------------------------

const KIND: Record<string, ChartType> = { boxWhisker: 'boxWhisker', waterfall: 'waterfall', treemap: 'treemap', sunburst: 'sunburst', funnel: 'funnel', regionMap: 'map', clusteredColumn: 'histogram' }
const BACK: Record<string, LabelPosition> = { ctr: 'center', inEnd: 'insideEnd', inBase: 'insideBase', outEnd: 'outsideEnd', t: 'above', b: 'below', l: 'left', r: 'right', bestFit: 'bestFit' }
const yes = (v: string | undefined, missing = false) => (v === undefined ? missing : v === '1' || v === 'true')
const n = (v: string | undefined): number | undefined => { const x = v === undefined || v === '' || v === 'auto' ? NaN : Number(v); return Number.isFinite(x) ? x : undefined }

/** Null for kinds this reader does not know. References may be hidden names of the workbook. */
export function readChartex(xml: string): Omit<ChartDef, 'id' | 'anchor'> | null {
  const root = parseXml(xml), chart = child(root, 'chart'), plot = child(chart, 'plotArea'), region = child(plot, 'plotAreaRegion')
  const all = children(region, 'series'), main = all.filter((s) => s.attrs.layoutId !== 'paretoLine')
  const kind = KIND[main[0]?.attrs.layoutId ?? '']
  if (!kind || main.some((s) => s.attrs.layoutId !== main[0].attrs.layoutId)) return null
  const def: Omit<ChartDef, 'id' | 'anchor'> = { type: all.length > main.length ? 'pareto' : kind, series: [] }
  const all_ = readText(child(root, 'txPr'), 10)
  if (all_) def.text = all_
  const data = new Map(children(child(root, 'chartData'), 'data').map((d) => [d.attrs.id, d]))
  const first = child(main[0], 'layoutPr')
  for (const s of main) {
    const d = data.get(child(s, 'dataId')?.attrs.val ?? '0'), text = children(d, 'strDim'), out: ChartSeries = { values: (path(d, 'numDim', 'f') ?? child(text.find((x) => x.attrs.type === 'colorStr'), 'f'))?.text.trim() ?? '' }
    if (!out.values) continue
    const cat = child(text.find((x) => x.attrs.type === 'cat') ?? text.find((x) => x.attrs.type !== 'colorStr'), 'f')?.text.trim()
    if (cat) out.categories = cat
    const tx = path(s, 'tx', 'txData'), name = child(tx, 'f')?.text.trim() || child(tx, 'v')?.text
    if (name) out.name = name
    const sp = child(s, 'spPr'), fill = readFill(sp), line = readLine(sp)
    if (fill?.color) out.color = fill.color
    if (fill?.none) out.fill = { none: true }
    else if (fill?.gradient) out.fill = { gradient: fill.gradient }
    else if (fill?.transparency) out.fill = { transparency: fill.transparency }
    if (line) out.line = line
    const points = new Map<number, PointFormat>(), point = (i: number) => { let q = points.get(i); if (!q) points.set(i, (q = { index: i })); return q }
    for (const q of children(s, 'dataPt')) { const shape = shapeOf(readFill(child(q, 'spPr')), readLine(child(q, 'spPr'))); if (shape) Object.assign(point(Number(q.attrs.idx)), shape) }
    const labels = child(s, 'dataLabels')
    if (labels) {
      const read = (l: XNode): DataLabels => {
        const v = child(l, 'visibility')?.attrs ?? {}, o: DataLabels = {}, parts = { value: yes(v.value, true), category: yes(v.categoryName), series: yes(v.seriesName) }
        if (!(parts.value && !parts.category && !parts.series)) for (const k of ['value', 'category', 'series'] as const) if (parts[k]) o[k] = true
        const p = BACK[l.attrs.pos ?? '']
        const usual = def.type === 'waterfall' || def.type === 'histogram' || def.type === 'pareto' ? 'outsideEnd' : def.type === 'boxWhisker' ? 'right' : 'center'
        if (p && p !== usual) o.position = p
        const f = child(l, 'numFmt')?.attrs
        if (f?.formatCode && !yes(f.sourceLinked)) o.numberFormat = f.formatCode
        const t = readText(child(l, 'txPr'), TEXT_PT, WHITE_LABELS.has(def.type) ? 'bg1' : AUTO.label), shape = shapeOf(lessAutoFill(readFill(child(l, 'spPr')), null), lessAuto(readLine(child(l, 'spPr')), null))
        if (t) o.text = t
        if (shape) Object.assign(o, shape)
        const sep = child(l, 'separator')
        if (sep && sep.text !== ', ') o.separator = sep.text
        return o
      }
      out.labels = read(labels)
      for (const q of children(labels, 'dataLabel')) point(Number(q.attrs.idx)).label = read(q)
      for (const q of children(labels, 'dataLabelHidden')) point(Number(q.attrs.idx)).label = { hidden: true }
    }
    if (points.size) out.points = [...points.values()].sort((a, b) => a.index - b.index)
    const subtotals = children(path(s, 'layoutPr', 'subtotals'), 'idx').map((i) => Number(i.attrs.val))
    if (subtotals.length) out.subtotals = subtotals
    def.series.push(out)
  }
  if (!def.series.length) return null
  if (def.series.every((s) => s.labels && !Object.keys(s.labels).length)) { def.dataLabels = true; for (const s of def.series) delete s.labels }
  const vis = child(first, 'visibility')?.attrs ?? {}
  if (kind === 'waterfall' && vis.connectorLines !== undefined && !yes(vis.connectorLines)) def.connectors = false
  if (kind === 'treemap') { const p = child(first, 'parentLabelLayout')?.attrs.val as ChartOptions['parentLabels']; if (p && p !== 'overlapping') def.parentLabels = p; if (!child(first, 'parentLabelLayout')) def.parentLabels = 'none' }
  if (kind === 'boxWhisker') {
    const b: BoxOptions = {}
    if (yes(vis.meanLine)) b.meanLine = true
    if (vis.meanMarker !== undefined && !yes(vis.meanMarker)) b.mean = false
    // Without the element Excel shows every point.
    if (yes(vis.nonoutliers, !child(first, 'visibility'))) b.innerPoints = true
    if (vis.outliers !== undefined && !yes(vis.outliers)) b.outliers = false
    if (child(first, 'statistics')?.attrs.quartileMethod === 'inclusive') b.inclusive = true
    if (Object.keys(b).length) def.box = b
  }
  if (kind === 'histogram') {
    const b = child(first, 'binning'), category = !!child(first, 'aggregation')
    const bins: HistogramBins = { by: category ? 'category' : 'auto' }
    // Older files give the size as the text of the element.
    const size = child(b, 'binSize'), count = child(b, 'binCount'), of = (e: XNode | undefined) => n(e?.attrs.val) ?? n(e?.text.trim())
    if (of(size)) { bins.by = 'width'; bins.width = of(size) }
    if (of(count)) { bins.by = 'count'; bins.count = of(count) }
    if (n(b?.attrs.underflow) !== undefined) bins.underflow = n(b?.attrs.underflow)
    if (n(b?.attrs.overflow) !== undefined) bins.overflow = n(b?.attrs.overflow)
    const usual = def.type === 'pareto' && def.series[0].categories ? 'category' : 'auto'
    if (bins.by !== usual || Object.keys(bins).length > 1) def.bins = bins
  }

  // --- axes
  const axes: NonNullable<ChartOptions['axes']> = {}, list = children(plot, 'axis')
  const cat = list.find((a) => child(a, 'catScaling')), values = list.filter((a) => child(a, 'valScaling'))
  for (const [id, a] of [['cat', cat], ['val', values[0]], ['val2', values[1]]] as [AxisId, XNode | undefined][]) {
    if (!a) continue
    const f: AxisFormat = {}, vs = child(a, 'valScaling')?.attrs ?? {}
    if (yes(a.attrs.hidden)) f.hidden = true
    if (id === 'cat') { const g = n(child(a, 'catScaling')?.attrs.gapWidth); if (g !== undefined && Math.abs(g * 100 - autoGap(def)) > 0.5) def.gapWidth = Math.round(g * 100) }
    for (const [k, at] of [['min', 'min'], ['max', 'max'], ['major', 'majorUnit'], ['minor', 'minorUnit']] as const) { const x = n(vs[at]); if (x !== undefined && !(id === 'val2' && ((k === 'min' && x === 0) || (k === 'max' && x === 1)))) f[k] = x }
    if (id === 'val' && !child(a, 'majorGridlines')) def.gridlines = false
    if (id !== 'val' && child(a, 'majorGridlines')) f.majorGrid = true
    if (child(a, 'minorGridlines')) f.minorGrid = true
    const gl = lessAuto(readLine(path(a, 'majorGridlines', 'spPr')), AUTO.grid, 0.75), line = lessAuto(readLine(child(a, 'spPr')), id === 'cat' ? AUTO.axis : null, 0.75), t = readText(child(a, 'txPr'), TEXT_PT, AUTO.text)
    if (gl) f.majorGridLine = gl
    if (line) f.line = line
    if (t) f.text = t
    if (!child(a, 'tickLabels')) f.labels = 'none'
    for (const [k, tag] of [['majorTick', 'majorTickMarks'], ['minorTick', 'minorTickMarks']] as const) { const m = child(a, tag)?.attrs.type; if (m && m !== 'none') f[k] = m === 'in' ? 'inside' : m === 'out' ? 'outside' : 'cross' }
    const nf = child(a, 'numFmt')?.attrs
    if (nf?.formatCode && !yes(nf.sourceLinked)) f.numberFormat = nf.formatCode
    const u = child(a, 'units')
    if (u && id !== 'val2' && u.attrs.unit && u.attrs.unit !== 'percentage') { f.displayUnits = u.attrs.unit as DisplayUnits; if (!child(u, 'unitsLabel')) f.unitsLabel = false }
    const title = child(a, 'title'), text = titleOf(title)
    if (text?.f) f.titleRef = text.f
    if (title) { const tt = readText(child(title, 'txPr') ?? path(title, 'tx', 'rich'), AXIS_TITLE_PT, AUTO.text); if (tt) f.titleText = tt }
    if (text?.v && !text.f) { if (id === 'cat') def.xAxisTitle = text.v; else if (id === 'val') def.yAxisTitle = text.v; else f.title = text.v }
    if (Object.keys(f).length) axes[id] = f
  }
  if (Object.keys(axes).length) def.axes = axes

  const title = child(chart, 'title'), text = titleOf(title)
  if (!title) def.title = ''
  else {
    if (text?.f) def.titleRef = text.f
    else if (text?.v) def.title = text.v
    const t = readText(child(title, 'txPr') ?? path(title, 'tx', 'rich'), TITLE_PT, AUTO.title), shape = shapeOf(readFill(child(title, 'spPr')), readLine(child(title, 'spPr')))
    if (t) def.titleText = t
    if (shape) def.titleFormat = shape
    if (yes(title.attrs.overlay)) def.titleOverlay = true
  }
  const legend = child(chart, 'legend')
  def.legend = !legend ? 'none' : (({ r: 'right', l: 'left', t: 'top', b: 'bottom' }) as const)[(legend.attrs.pos ?? 'r') as 'r'] ?? 'right'
  if (legend) { const t = readText(child(legend, 'txPr'), TEXT_PT, AUTO.text), shape = shapeOf(readFill(child(legend, 'spPr')), readLine(child(legend, 'spPr'))); if (t) def.legendText = t; if (shape) def.legendFormat = shape; if (yes(legend.attrs.overlay)) def.legendOverlay = true }
  const surface = path(region, 'plotSurface', 'spPr') ?? child(plot, 'spPr'), pa = shapeOf(readFill(surface), readLine(surface))
  if (pa) def.plotArea = pa
  const csp = child(root, 'spPr'), area = shapeOf(lessAutoFill(readFill(csp), 'bg1'), lessAuto(readLine(csp), AUTO.border, 0.75))
  if (area) def.area = area
  return def
}
function titleOf(t: XNode | undefined): { v?: string; f?: string } | undefined {
  const tx = child(t, 'tx')
  if (!tx) return undefined
  const d = child(tx, 'txData')
  return d ? { v: child(d, 'v')?.text, f: child(d, 'f')?.text.trim() || undefined } : { v: plainText(child(tx, 'rich')) }
}


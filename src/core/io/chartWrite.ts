/**
 * ChartDef -> chartSpace XML (ECMA-376 Part 1 §21.2). Automatic formatting is written out the way
 * Excel writes it for a new chart, so a chart looks the same here and there. The newer chart types
 * are written by chartexXml.ts.
 */
import { parseSheetRange, quoteSheetName } from '../model/address'
import { shownError, type ChartDef, type ChartSeries, type ChartType } from '../model/types'
import type { Workbook } from '../model/workbook'
import { effectiveType, readRef, resolveChartData, seriesName, type ChartData } from '../charts/data'
import { AUTO, autoBetween, autoGap, AUTO_HOLE, autoOverlap, AXIS_TITLE_PT, isXY, PIE_TYPES, TEXT_PT, TITLE_PT } from '../charts/defaults'
import { saysNothing } from '../charts/labels'
import { autoColor } from '../charts/palette'
import { splitPoints } from '../charts/pie'
import { followPivot, pivotOfChart } from '../charts/pivotChart'
import type { AxisFormat, AxisId, ChartColor, DataLabels, ErrorBars, LabelPosition, LayoutRect, LineFormat, MarkerFormat, PointFormat, PointLabel, TextFormat, Trendline } from '../charts/types'
import { layered } from '../charts/gradient'
import { fillXml, lnXml, richXml, solidXml, spPrXml, txPrXml } from './drawingml'
import { escapeXml } from './ooxml'

export const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const NS_C15 = 'http://schemas.microsoft.com/office/drawing/2012/chart'
export const EXT = { labelRange: '{02D57815-91ED-43cb-92C2-25804820EDAC}', labels: '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}', pivot: '{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}' }
/** Our axis ids, by axis. */
export const AXIS_IDS: Record<AxisId | 'ser', number> = { cat: 500000001, val: 500000002, cat2: 500000003, val2: 500000004, ser: 500000005 }

const ref = (f: string) => escapeXml(f.replace(/^=/, ''))
export const isCellRef = (s: string | undefined): boolean => !!s && (/!/.test(s) || /^\$?[A-Z]{1,3}\$?\d+$/.test(s)) && !!parseSheetRange(s.replace(/^=/, ''))
const flag = (tag: string, on: unknown) => `<c:${tag} val="${on ? 1 : 0}"/>`
const num = (v: number) => String(Number(v.toPrecision(15)))

function numCache(values: (number | null)[], fmt = 'General', tag = 'c:numCache'): string {
  const pts = values.map((v, i) => (v === null || !Number.isFinite(v) ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')
  return `<${tag}><c:formatCode>${escapeXml(fmt)}</c:formatCode><c:ptCount val="${values.length}"/>${pts}</${tag}>`
}
const points = (values: string[]) => values.map((v, i) => (v === '' ? '' : `<c:pt idx="${i}"><c:v>${escapeXml(v)}</c:v></c:pt>`)).join('')
const strCache = (values: string[]) => `<c:strCache><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${escapeXml(v)}</c:v></c:pt>`).join('')}</c:strCache>`

interface Ctx { wb: Workbook; sheetId: string; def: ChartDef; data: ChartData }

const read = (ctx: Ctx, f: string | undefined) => readRef(ctx.wb, ctx.sheetId, f, 0, !!ctx.def.plotHidden || !!ctx.def.pivot)
function numRef(ctx: Ctx, f: string): string {
  // Constants ({1,2,3}) are written as they are.
  const cells = read(ctx, f), vals = (cells?.values ?? []).map((v) => (typeof v === 'number' ? v : null))
  if (/^=?\s*\{/.test(f)) return numCache(vals, 'General', 'c:numLit')
  return `<c:numRef><c:f>${ref(f)}</c:f>${numCache(vals, cells?.formats.find((x) => x) ?? 'General')}</c:numRef>`
}
function catRef(ctx: Ctx, f: string, series: number): string {
  const cells = read(ctx, f), vals = cells?.values ?? []
  const text = (v: (typeof vals)[number]) => (v === null ? '' : typeof v === 'object' ? shownError(v) : String(v))
  if (/^=?\s*\{/.test(f)) return vals.every((v) => typeof v === 'number') ? numCache(vals as number[], 'General', 'c:numLit') : `<c:strLit><c:ptCount val="${vals.length}"/>${points(vals.map(text))}</c:strLit>`
  const [rows, cols] = cells?.shape ?? [1, 1], n = ctx.data.series[series]?.values.length ?? 0
  if (rows > 1 && cols > 1) {
    const down = n === rows || n !== cols, len = down ? rows : cols, depth = down ? cols : rows
    const level = (l: number) => Array.from({ length: len }, (_, i) => text(vals[down ? i * cols + l : l * cols + i] ?? null))
    // Innermost level first.
    return `<c:multiLvlStrRef><c:f>${ref(f)}</c:f><c:multiLvlStrCache><c:ptCount val="${len}"/>${Array.from({ length: depth }, (_, k) => `<c:lvl>${points(level(depth - 1 - k))}</c:lvl>`).join('')}</c:multiLvlStrCache></c:multiLvlStrRef>`
  }
  if (vals.length && vals.every((v) => typeof v === 'number' || v === null)) return `<c:numRef><c:f>${ref(f)}</c:f>${numCache(vals as (number | null)[], cells?.formats.find((x) => x) ?? 'General')}</c:numRef>`
  return `<c:strRef><c:f>${ref(f)}</c:f>${strCache(vals.map(text))}</c:strRef>`
}
function seriesTx(ctx: Ctx, s: ChartSeries, i: number): string {
  const name = ctx.data.series[i]?.name ?? seriesName(ctx.wb, ctx.sheetId, s.name, i)
  return s.name && isCellRef(s.name) ? `<c:tx><c:strRef><c:f>${ref(s.name)}</c:f>${strCache([name])}</c:strRef></c:tx>` : `<c:tx><c:v>${escapeXml(name)}</c:v></c:tx>`
}

/** An element's text format over that of the whole chart. */
function T(ctx: Ctx, t: TextFormat | undefined, title = false): TextFormat | undefined {
  const all = ctx.def.text
  return all ? { ...all, ...(title && all.size ? { size: all.size * 1.2 } : {}), ...t } : t
}

type Group = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'ofPie' | 'scatter' | 'bubble' | 'radar' | 'stock' | 'surface'

// ---------------------------------------------------------------------------
// labels, trendlines, error bars
// ---------------------------------------------------------------------------

const POSITIONS: Record<LabelPosition, string> = { center: 'ctr', insideEnd: 'inEnd', insideBase: 'inBase', outsideEnd: 'outEnd', above: 't', below: 'b', left: 'l', right: 'r', bestFit: 'bestFit' }
/** Positions a kind of chart allows (anything else makes Excel refuse the file). */
const ALLOWED: Partial<Record<Group, string[]>> = { bar: ['ctr', 'inEnd', 'inBase', 'outEnd'], line: ['t', 'b', 'l', 'r', 'ctr'], stock: ['t', 'b', 'l', 'r', 'ctr'], scatter: ['t', 'b', 'l', 'r', 'ctr'], bubble: ['t', 'b', 'l', 'r', 'ctr'], pie: ['ctr', 'inEnd', 'outEnd', 'bestFit'], ofPie: ['ctr', 'inEnd', 'outEnd', 'bestFit'] }
function positionXml(ctx: Ctx, l: DataLabels, group: Group): string {
  let p = l.position ? POSITIONS[l.position] : group === 'line' || group === 'scatter' ? 't' : undefined
  if (p === 'outEnd' && group === 'bar' && ctx.def.stacked && ctx.def.stacked !== 'none') p = undefined
  return p && ALLOWED[group]?.includes(p) ? `<c:dLblPos val="${p}"/>` : ''
}
function labelBody(ctx: Ctx, l: DataLabels, group: Group, plainPercent: boolean): string {
  const nothing = saysNothing(l), pie = group === 'pie' || group === 'doughnut' || group === 'ofPie'
  return (l.numberFormat ? `<c:numFmt formatCode="${escapeXml(l.numberFormat)}" sourceLinked="0"/>` : '') +
    spPrXml(l, null, null) + txPrXml(T(ctx, l.text), TEXT_PT, AUTO.label) + positionXml(ctx, l, group) +
    flag('showLegendKey', l.legendKey) + flag('showVal', l.value || (nothing && !(pie && plainPercent))) + flag('showCatName', l.category) + flag('showSerName', l.series) + flag('showPercent', l.percent || (nothing && pie && plainPercent)) + flag('showBubbleSize', l.bubbleSize) +
    (l.separator !== undefined ? `<c:separator>${escapeXml(l.separator)}</c:separator>` : '')
}
const labelExt = (l: DataLabels, extra = '') => `<c:extLst><c:ext uri="${EXT.labels}" xmlns:c15="${NS_C15}">${extra}${l.cells ? '<c15:showDataLabelsRange val="1"/>' : ''}${l.leaderLines !== undefined && !extra ? `<c15:showLeaderLines val="${l.leaderLines ? 1 : 0}"/>` : ''}</c:ext></c:extLst>`

function labelsXml(ctx: Ctx, s: ChartSeries, group: Group): string {
  const all: DataLabels | undefined = s.labels === false ? undefined : s.labels ?? (ctx.def.dataLabels ? {} : undefined)
  const own = (s.points ?? []).filter((p) => p.label).sort((a, b) => a.index - b.index)
  if (!all && !own.length) return s.labels === false && ctx.def.dataLabels ? '<c:dLbls><c:delete val="1"/></c:dLbls>' : ''
  const pie = group === 'pie' || group === 'ofPie'
  let x = '<c:dLbls>'
  for (const p of own) {
    const l = p.label!
    if (l.hidden) { x += `<c:dLbl><c:idx val="${p.index}"/><c:delete val="1"/></c:dLbl>`; continue }
    const m: PointLabel = { ...all, ...l }
    if (!saysNothing(l)) for (const k of ['value', 'category', 'series', 'percent', 'bubbleSize'] as const) m[k] = l[k]
    x += `<c:dLbl><c:idx val="${p.index}"/>${l.offset ? `<c:layout><c:manualLayout><c:x val="${num(l.offset.x)}"/><c:y val="${num(l.offset.y)}"/></c:manualLayout></c:layout>` : ''}${l.custom !== undefined ? `<c:tx>${richXml(l.custom, T(ctx, m.text), TEXT_PT, AUTO.label)}</c:tx>` : ''}${labelBody(ctx, m, group, true)}${m.cells ? labelExt({ cells: m.cells }) : ''}</c:dLbl>`
  }
  if (!all) return `${x}${flag('showLegendKey', 0)}${flag('showVal', 0)}${flag('showCatName', 0)}${flag('showSerName', 0)}${flag('showPercent', 0)}${flag('showBubbleSize', 0)}</c:dLbls>`
  x += labelBody(ctx, all, group, true)
  if (pie) x += flag('showLeaderLines', all.leaderLines !== false) + (all.leaderLines === false ? '' : `<c:leaderLines>${spPrXml(undefined, undefined, AUTO.leader)}</c:leaderLines>`)
  if (all.cells || (!pie && all.leaderLines !== undefined)) x += labelExt(pie ? { ...all, leaderLines: undefined } : all)
  return x + '</c:dLbls>'
}

const TREND: Record<Trendline['type'], string> = { linear: 'linear', exponential: 'exp', logarithmic: 'log', polynomial: 'poly', power: 'power', movingAverage: 'movingAvg' }
function trendXml(ctx: Ctx, t: Trendline, color: ChartColor): string {
  return '<c:trendline>' + (t.name !== undefined ? `<c:name>${escapeXml(t.name)}</c:name>` : '') +
    `<c:spPr>${lnXml({ dash: 'sysDot', ...t.line }, color, 1.5, true)}</c:spPr><c:trendlineType val="${TREND[t.type]}"/>` +
    (t.type === 'polynomial' ? `<c:order val="${Math.max(2, Math.min(6, Math.round(t.order ?? 2)))}"/>` : '') + (t.type === 'movingAverage' ? `<c:period val="${Math.max(2, Math.round(t.period ?? 2))}"/>` : '') +
    (t.type !== 'movingAverage' ? (t.forward ? `<c:forward val="${num(t.forward)}"/>` : '') + (t.backward ? `<c:backward val="${num(t.backward)}"/>` : '') + (t.intercept !== undefined ? `<c:intercept val="${num(t.intercept)}"/>` : '') : '') +
    flag('dispRSqr', t.r2) + flag('dispEq', t.equation) +
    (t.equation || t.r2 ? `<c:trendlineLbl><c:numFmt formatCode="General" sourceLinked="0"/>${txPrXml(T(ctx, undefined), TEXT_PT, AUTO.label)}</c:trendlineLbl>` : '') + '</c:trendline>'
}
const ERR: Record<ErrorBars['type'], string> = { fixed: 'fixedVal', percent: 'percentage', stdDev: 'stdDev', stdErr: 'stdErr', custom: 'cust' }
function errorXml(ctx: Ctx, e: ErrorBars, xy: boolean): string {
  const amounts = (tag: string, f: string | undefined) => (f ? `<c:${tag}>${numRef(ctx, f)}</c:${tag}>` : `<c:${tag}>${numCache([0], 'General', 'c:numLit')}</c:${tag}>`)
  return `<c:errBars>${xy ? `<c:errDir val="${e.axis ?? 'y'}"/>` : ''}<c:errBarType val="${e.show}"/><c:errValType val="${ERR[e.type]}"/>${flag('noEndCap', e.noCap)}` +
    (e.type === 'custom' ? amounts('plus', e.plus) + amounts('minus', e.minus) : e.type === 'stdErr' ? '' : `<c:val val="${num(e.value ?? (e.type === 'percent' ? 5 : 1))}"/>`) +
    `<c:spPr>${lnXml(e.line, AUTO.error)}</c:spPr></c:errBars>`
}

function markerXml(m: MarkerFormat | undefined, auto: 'none' | 'circle', color: ChartColor): string {
  const symbol = m?.symbol ?? auto
  if (symbol === 'none') return '<c:marker><c:symbol val="none"/></c:marker>'
  const open = symbol === 'x' || symbol === 'star' || symbol === 'plus'
  return `<c:marker>${symbol === 'auto' ? '' : `<c:symbol val="${symbol}"/>`}<c:size val="${Math.max(2, Math.min(72, Math.round(m?.size ?? 5)))}"/>${spPrXml(m, open ? null : color, color)}</c:marker>`
}

// ---------------------------------------------------------------------------
// series
// ---------------------------------------------------------------------------

function pointXml(ctx: Ctx, p: PointFormat, group: Group, s: ChartSeries, color: ChartColor): string {
  const pie = group === 'pie' || group === 'doughnut' || group === 'ofPie'
  let x = `<c:dPt><c:idx val="${p.index}"/>`
  if (group === 'bar' || group === 'bubble') x += flag('invertIfNegative', 0)
  if (group === 'line' || group === 'scatter' || group === 'radar') x += p.marker || p.fill ? markerXml({ ...s.marker, ...p.marker, fill: p.marker?.fill ?? p.fill ?? s.marker?.fill, line: p.marker?.line ?? s.marker?.line }, 'circle', color) : ''
  if (group !== 'area' && group !== 'surface') x += flag('bubble3D', 0)
  if (pie && p.explosion !== undefined) x += `<c:explosion val="${Math.round(p.explosion)}"/>`
  if (group === 'line' || group === 'scatter' || group === 'radar') x += p.line ? `<c:spPr>${lnXml(layered(s.line, p.line), color, 2.25, true)}</c:spPr>` : ''
  else x += spPrXml({ fill: layered(s.fill, p.fill), line: p.line ?? s.line }, color, pie ? 'bg1' : undefined, pie ? 1.5 : 0.75)
  void ctx
  return x + '</c:dPt>'
}

function pointsXml(ctx: Ctx, i: number, group: Group, color: ChartColor): string {
  const { def, data } = ctx, s = def.series[i], pie = group === 'pie' || group === 'doughnut' || group === 'ofPie'
  const own = new Map((s.points ?? []).filter((p) => p.fill || p.line || p.marker || p.explosion !== undefined).map((p) => [p.index, p]))
  const vary = pie ? def.varyColors !== false : !!def.varyColors && def.series.length === 1 && group === 'bar'
  const n = data.series[i]?.values.length ?? 0
  const list = new Set<number>([...own.keys()].filter((k) => k < n || !n))
  // Excel writes a point per slice, coloured by its position.
  if (vary && n <= 1000) for (let k = 0; k < n; k++) list.add(k)
  const single = pie && data.categories.length === 1 && s.color
  let out = [...list].sort((a, b) => a - b).map((k) => pointXml(ctx, own.get(k) ?? { index: k }, group, s, vary && !single ? autoColor(k, def.palette) : color)).join('')
  // The slice that stands for the second plot.
  if (group === 'ofPie' && vary && n) out += pointXml(ctx, own.get(n) ?? { index: n }, group, s, autoColor(n, def.palette))
  return out
}

function serXml(ctx: Ctx, i: number, group: Group): string {
  const { def } = ctx, s = def.series[i]
  const color: ChartColor = s.color ?? autoColor(i, def.palette)
  const xy = group === 'scatter' || group === 'bubble', pie = group === 'pie' || group === 'doughnut' || group === 'ofPie'
  let x = `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${seriesTx(ctx, s, i)}`
  if (group === 'line') x += `<c:spPr>${lnXml(s.line, color, 2.25, true)}</c:spPr>` + markerXml(s.marker, def.style?.markers === true ? 'circle' : 'none', color)
  else if (group === 'radar') x += def.style?.filled ? spPrXml({ fill: s.fill, line: s.line }, color, undefined) : `<c:spPr>${lnXml(s.line, color, 2.25, true)}</c:spPr>` + markerXml(s.marker, def.style?.markers === true ? 'circle' : 'none', color)
  else if (group === 'scatter') {
    const lines = s.line ? !s.line.none : def.style?.lines === true || (def.type === 'combo' && !def.style)
    x += `<c:spPr>${lines ? lnXml(s.line, color, 2.25, true) : '<a:ln w="25400" cap="rnd"><a:noFill/><a:round/></a:ln>'}</c:spPr>` + markerXml(s.marker, def.style?.markers === false ? 'none' : 'circle', color)
  } else if (group === 'stock') x += `<c:spPr>${s.line && !s.line.none ? lnXml(s.line, color, 2.25, true) : '<a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln>'}</c:spPr>` + markerXml(s.marker, 'none', color)
  else if (pie) x += s.fill || s.line ? spPrXml({ fill: s.fill, line: s.line }, undefined, undefined, 1.5) : def.varyColors === false ? spPrXml(undefined, color, 'bg1', 1.5) : ''
  else x += spPrXml({ fill: s.fill, line: s.line }, color, group === 'bubble' ? 'bg1' : undefined)
  if (group === 'bar' || group === 'bubble') x += flag('invertIfNegative', s.invertIfNegative)
  if (pie && s.explosion) x += `<c:explosion val="${Math.round(s.explosion)}"/>`
  if (group !== 'surface') x += pointsXml(ctx, i, group, color) + labelsXml(ctx, s, group)
  if (!pie && group !== 'radar' && group !== 'surface') {
    if (group !== 'stock' && !(def.stacked && def.stacked !== 'none')) x += (s.trendlines ?? []).map((t) => trendXml(ctx, t, color)).join('')
    const bars = (s.errorBars ?? []).filter((e) => xy || e.axis !== 'x')
    x += (xy ? bars.slice(0, 2) : bars.slice(0, 1)).map((e) => errorXml(ctx, e, xy)).join('')
  }
  if (xy) {
    if (s.xValues) x += `<c:xVal>${catRef(ctx, s.xValues, i)}</c:xVal>`
    x += `<c:yVal>${numRef(ctx, s.values)}</c:yVal>`
    if (group === 'bubble') x += `<c:bubbleSize>${numRef(ctx, s.sizes ?? s.values)}</c:bubbleSize>${flag('bubble3D', 0)}`
    else x += flag('smooth', s.smooth ?? def.style?.smooth === true)
  } else {
    if (s.categories) x += `<c:cat>${catRef(ctx, s.categories, i)}</c:cat>`
    x += `<c:val>${numRef(ctx, s.values)}</c:val>`
    if (group === 'line' || group === 'stock') x += flag('smooth', s.smooth ?? def.style?.smooth === true)
  }
  const cells = s.labels ? s.labels.cells : undefined
  if (cells) {
    const texts = ctx.data.series[i]?.labelTexts ?? []
    x += `<c:extLst><c:ext uri="${EXT.labelRange}" xmlns:c15="${NS_C15}"><c15:datalabelsRange><c15:f>${ref(cells)}</c15:f><c15:dlblRangeCache><c:ptCount val="${texts.length}"/>${points(texts)}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>`
  }
  return x + '</c:ser>'
}

// ---------------------------------------------------------------------------
// axes
// ---------------------------------------------------------------------------

const TICKS = { none: 'none', inside: 'in', outside: 'out', cross: 'cross' } as const
const layoutXml = (l: LayoutRect | { x: number; y: number } | undefined, target?: 'inner' | 'outer') =>
  l ? `<c:layout><c:manualLayout>${target ? `<c:layoutTarget val="${target}"/>` : ''}<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="${num(l.x)}"/><c:y val="${num(l.y)}"/>${'w' in l ? `<c:w val="${num(l.w)}"/><c:h val="${num(l.h)}"/>` : ''}</c:manualLayout></c:layout>` : ''

function axisTitle(ctx: Ctx, id: AxisId, title: string | undefined, vertical: boolean): string {
  const f = ctx.def.axes?.[id]
  if (!title && !f?.titleRef) return ''
  const rot = vertical ? -90 : undefined
  const tx = f?.titleRef ? `<c:tx><c:strRef><c:f>${ref(f.titleRef)}</c:f>${strCache([ctx.data.titles?.[id] ?? ''])}</c:strRef></c:tx>` : `<c:tx>${richXml(title!, T(ctx, f?.titleText), AXIS_TITLE_PT, AUTO.text, rot)}</c:tx>`
  return `<c:title>${tx}${layoutXml(f?.titleLayout)}<c:overlay val="0"/>${f?.titleRef ? txPrXml(T(ctx, f?.titleText), AXIS_TITLE_PT, AUTO.text, rot) : ''}</c:title>`
}

/** The parts all axes have, from axId to crosses. */
function axisHead(ctx: Ctx, id: AxisId, runsX: boolean, line: ChartColor | null, title: string | undefined, grid: boolean, format: string): string {
  const f: AxisFormat = ctx.def.axes?.[id] ?? {}, secondary = id === 'val2' || id === 'cat2'
  const other: AxisId = id === 'cat' ? 'val' : id === 'val' ? 'cat' : id === 'cat2' ? 'val2' : 'cat2'
  const far = f.crosses === 'max' || (secondary && f.crosses === undefined), hidden = id === 'cat2' ? f.hidden !== false : !!f.hidden
  const date = f.type === 'date' || !!ctx.data.dates
  const bounds = id.startsWith('val') || isXY(ctx.def.type) || date
  const gridLine = (tag: string, l: LineFormat | undefined, auto: ChartColor) => `<c:${tag}><c:spPr>${lnXml(l, auto)}</c:spPr></c:${tag}>`
  return `<c:axId val="${AXIS_IDS[id]}"/><c:scaling>${f.log ? `<c:logBase val="${num(f.log)}"/>` : ''}<c:orientation val="${f.reverse ? 'maxMin' : 'minMax'}"/>${bounds && f.max !== undefined ? `<c:max val="${num(f.max)}"/>` : ''}${bounds && f.min !== undefined ? `<c:min val="${num(f.min)}"/>` : ''}</c:scaling>${flag('delete', hidden)}<c:axPos val="${runsX ? (far ? 't' : 'b') : far ? 'r' : 'l'}"/>` +
    (grid ? gridLine('majorGridlines', f.majorGridLine, AUTO.grid) : '') + (f.minorGrid ? gridLine('minorGridlines', f.minorGridLine, AUTO.minorGrid) : '') + axisTitle(ctx, id, title, !runsX) +
    `<c:numFmt formatCode="${escapeXml(f.numberFormat ?? format)}" sourceLinked="${f.numberFormat !== undefined || format === '0%' ? 0 : 1}"/><c:majorTickMark val="${TICKS[f.majorTick ?? 'none']}"/><c:minorTickMark val="${TICKS[f.minorTick ?? 'none']}"/><c:tickLblPos val="${f.labels ?? 'nextTo'}"/>` +
    `<c:spPr><a:noFill/>${lnXml(f.line, line)}</c:spPr>${txPrXml(T(ctx, f.text), TEXT_PT, AUTO.text, f.rotation ?? -1000)}<c:crossAx val="${AXIS_IDS[other]}"/>` +
    (typeof f.crosses === 'number' ? `<c:crossesAt val="${num(f.crosses)}"/>` : `<c:crosses val="${far ? 'max' : f.crosses === 'min' ? 'min' : 'autoZero'}"/>`)
}

function valAxis(ctx: Ctx, id: 'val' | 'val2' | 'cat' | 'cat2', runsX: boolean): string {
  const { def } = ctx, f: AxisFormat = def.axes?.[id] ?? {}, xy = isXY(def.type), isX = id === 'cat' || id === 'cat2'
  const grid = id === 'val' ? def.gridlines !== false : f.majorGrid ?? (id === 'cat' && xy && def.gridlines !== false)
  const title = id === 'cat' ? def.xAxisTitle : id === 'val' ? (runsX ? def.xAxisTitle : def.yAxisTitle) : f.title
  const pct = def.stacked === 'percent' && !isX
  const units = f.displayUnits
  return `<c:valAx>${axisHead(ctx, id, runsX, xy ? AUTO.xyAxis : null, title, !!grid, pct ? '0%' : (isX ? ctx.data.xFormat : ctx.data.valueFormat) ?? 'General')}<c:crossBetween val="${!xy && (f.between ?? autoBetween(def)) ? 'between' : 'midCat'}"/>` +
    (f.major ? `<c:majorUnit val="${num(f.major)}"/>` : '') + (f.minor ? `<c:minorUnit val="${num(f.minor)}"/>` : '') +
    (units ? `<c:dispUnits>${typeof units === 'number' ? `<c:custUnit val="${num(units)}"/>` : `<c:builtInUnit val="${units}"/>`}${f.unitsLabel === false ? '' : `<c:dispUnitsLbl>${txPrXml(T(ctx, undefined), AXIS_TITLE_PT, AUTO.text, runsX ? undefined : -90)}</c:dispUnitsLbl>`}</c:dispUnits>` : '') + '</c:valAx>'
}

function catAxis(ctx: Ctx, id: 'cat' | 'cat2', runsX: boolean): string {
  const { def } = ctx, f: AxisFormat = def.axes?.[id] ?? {}
  const title = id === 'cat' ? (runsX ? def.xAxisTitle : def.yAxisTitle) : f.title
  const date = f.type === 'date' || (f.type !== 'text' && !!ctx.data.dates && def.type !== 'radar' && def.type !== 'surface')
  const head = axisHead(ctx, id, runsX, AUTO.axis, title, !!f.majorGrid, ctx.data.categoryFormat ?? 'General'), auto = flag('auto', !f.type || f.type === 'auto')
  if (date) return `<c:dateAx>${head}${auto}<c:lblOffset val="100"/>${f.baseUnit ? `<c:baseTimeUnit val="${f.baseUnit}"/>` : ''}${f.major ? `<c:majorUnit val="${num(f.major)}"/>` : ''}${f.majorUnit ? `<c:majorTimeUnit val="${f.majorUnit}"/>` : ''}${f.minor ? `<c:minorUnit val="${num(f.minor)}"/>` : ''}${f.minorUnit ? `<c:minorTimeUnit val="${f.minorUnit}"/>` : ''}</c:dateAx>`
  return `<c:catAx>${head}${auto}<c:lblAlgn val="ctr"/><c:lblOffset val="100"/>${f.labelInterval ? `<c:tickLblSkip val="${Math.round(f.labelInterval)}"/>` : ''}${f.tickInterval ? `<c:tickMarkSkip val="${Math.round(f.tickInterval)}"/>` : ''}${flag('noMultiLvlLbl', f.multiLevel === false)}</c:catAx>`
}

// ---------------------------------------------------------------------------
// the chart
// ---------------------------------------------------------------------------

const axIds = (...ids: (AxisId | 'ser')[]) => ids.map((i) => `<c:axId val="${AXIS_IDS[i]}"/>`).join('')

function plotXml(ctx: Ctx): string {
  const { def } = ctx, type = def.type
  const grouping = def.stacked === 'stacked' ? 'stacked' : def.stacked === 'percent' ? 'percentStacked' : null
  const all = def.series.map((_, i) => i)
  const ser = (group: Group, list: number[]) => list.map((i) => serXml(ctx, i, group)).join('')
  const vary = flag('varyColors', PIE_TYPES.has(type) ? def.varyColors !== false : def.varyColors)
  const extraLine = (tag: string, l: LineFormat | undefined, auto: ChartColor = AUTO.lines) => (l ? `<c:${tag}><c:spPr>${lnXml(l, auto)}</c:spPr></c:${tag}>` : '')
  const secondary = all.filter((i) => def.series[i].secondaryAxis), primary = all.filter((i) => !def.series[i].secondaryAxis)
  // A chart cannot have only secondary axes.
  const two = primary.length ? [primary, secondary].filter((l) => l.length) : [all]
  const upDown = (auto: boolean) => {
    const u = def.upDownBars ?? (auto ? {} : undefined)
    return u ? `<c:upDownBars><c:gapWidth val="${Math.round(u.gapWidth ?? 150)}"/><c:upBars>${spPrXml(u.up, 'bg1', AUTO.lines)}</c:upBars><c:downBars>${spPrXml(u.down, AUTO.lines, AUTO.lines)}</c:downBars></c:upDownBars>` : ''
  }
  const bars = (list: number[], dir: 'bar' | 'col', second: boolean) => `<c:barChart><c:barDir val="${dir}"/><c:grouping val="${grouping ?? 'clustered'}"/>${vary}${ser('bar', list)}<c:gapWidth val="${Math.round((second ? def.gapWidth2 : undefined) ?? def.gapWidth ?? autoGap(def, dir === 'bar' ? 'bar' : 'column'))}"/><c:overlap val="${Math.round((second ? def.overlap2 : undefined) ?? def.overlap ?? autoOverlap(def, dir === 'bar' ? 'bar' : 'column'))}"/>${def.style?.seriesLines && grouping ? extraLine('serLines', {}, AUTO.lines) : ''}${second ? axIds('cat2', 'val2') : axIds('cat', 'val')}</c:barChart>`
  const lines = (list: number[], second: boolean, how: string) => `<c:lineChart><c:grouping val="${how}"/>${vary}${ser('line', list)}${extraLine('dropLines', def.dropLines, AUTO.lines)}${extraLine('hiLowLines', def.highLowLines)}${upDown(false)}<c:marker val="1"/>${second ? axIds('cat2', 'val2') : axIds('cat', 'val')}</c:lineChart>`
  const areas = (list: number[], second: boolean) => `<c:areaChart><c:grouping val="${grouping ?? 'standard'}"/>${vary}${ser('area', list)}${extraLine('dropLines', def.dropLines)}${second ? axIds('cat2', 'val2') : axIds('cat', 'val')}</c:areaChart>`
  const stock = (list: number[], second: boolean) => `<c:stockChart>${ser('stock', list)}<c:hiLowLines><c:spPr>${lnXml(def.highLowLines, AUTO.lines)}</c:spPr></c:hiLowLines>${upDown(list.length === 4)}${second ? axIds('cat2', 'val2') : axIds('cat', 'val')}</c:stockChart>`
  const scatter = (list: number[], second: boolean) => `<c:scatterChart><c:scatterStyle val="lineMarker"/>${vary}${ser('scatter', list)}${second ? axIds('cat2', 'val2') : axIds('cat', 'val')}</c:scatterChart>`
  const bubble = (list: number[], second: boolean) => `<c:bubbleChart>${vary}${ser('bubble', list)}<c:bubbleScale val="${Math.max(0, Math.min(300, Math.round(def.bubbleScale ?? 100)))}"/>${flag('showNegBubbles', def.style?.negativeBubbles)}${def.bubbleSizeIsWidth ? '<c:sizeRepresents val="w"/>' : ''}${second ? axIds('cat2', 'val2') : axIds('cat', 'val')}</c:bubbleChart>`
  const pair = (horizontal: boolean, second: boolean) => (second ? valAxis(ctx, 'val2', horizontal) + catAxis(ctx, 'cat2', !horizontal) : catAxis(ctx, 'cat', !horizontal) + valAxis(ctx, 'val', horizontal))
  const xyPair = (second: boolean) => (second ? valAxis(ctx, 'val2', false) + valAxis(ctx, 'cat2', true) : valAxis(ctx, 'cat', true) + valAxis(ctx, 'val', false))
  switch (type) {
    case 'column':
    case 'bar':
      return two.map((l, k) => bars(l, type === 'bar' ? 'bar' : 'col', k > 0)).join('') + two.map((_, k) => pair(type === 'bar', k > 0)).join('')
    case 'line': return two.map((l, k) => lines(l, k > 0, grouping ?? 'standard')).join('') + two.map((_, k) => pair(false, k > 0)).join('')
    case 'area': return two.map((l, k) => areas(l, k > 0)).join('') + two.map((_, k) => pair(false, k > 0)).join('')
    case 'pie': return `<c:pieChart>${vary}${ser('pie', all.slice(0, 1))}<c:firstSliceAng val="${Math.round(def.firstSlice ?? 0)}"/></c:pieChart>`
    case 'doughnut': return `<c:doughnutChart>${vary}${ser('doughnut', all)}<c:firstSliceAng val="${Math.round(def.firstSlice ?? 0)}"/><c:holeSize val="${Math.max(10, Math.min(90, Math.round(def.hole ?? AUTO_HOLE)))}"/></c:doughnutChart>`
    case 'pieOfPie':
    case 'barOfPie': {
      const s = def.split ?? { by: 'auto' as const }, at = s.at ?? (s.by === 'position' ? splitPoints(ctx.data.series[0]?.values ?? [], s).size : s.by === 'percent' ? 10 : 0)
      const how = { auto: '', position: 'pos', value: 'val', percent: 'percent', custom: 'cust' }[s.by]
      return `<c:ofPieChart><c:ofPieType val="${type === 'barOfPie' ? 'bar' : 'pie'}"/>${vary}${ser('ofPie', all.slice(0, 1))}<c:gapWidth val="${Math.round(def.gapWidth ?? autoGap(def))}"/>${how ? `<c:splitType val="${how}"/>` : ''}${how && how !== 'cust' ? `<c:splitPos val="${num(at)}"/>` : ''}${how === 'cust' ? `<c:custSplit>${(s.points ?? []).map((k) => `<c:secondPiePt val="${k}"/>`).join('')}</c:custSplit>` : ''}<c:secondPieSize val="${Math.max(5, Math.min(200, Math.round(s.size ?? 75)))}"/>${extraLine('serLines', {}, AUTO.leader)}</c:ofPieChart>`
    }
    case 'scatter': return two.map((l, k) => scatter(l, k > 0)).join('') + two.map((_, k) => xyPair(k > 0)).join('')
    case 'bubble': return two.map((l, k) => bubble(l, k > 0)).join('') + two.map((_, k) => xyPair(k > 0)).join('')
    case 'radar': return `<c:radarChart><c:radarStyle val="${def.style?.filled ? 'filled' : 'marker'}"/>${vary}${ser('radar', all)}${axIds('cat', 'val')}</c:radarChart>` + pair(false, false)
    case 'surface': return `<c:surfaceChart>${flag('wireframe', def.wireframe)}${ser('surface', all)}<c:bandFmts/>${axIds('cat', 'val', 'ser')}</c:surfaceChart>${pair(false, false)}<c:serAx><c:axId val="${AXIS_IDS.ser}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${AXIS_IDS.cat}"/><c:crosses val="autoZero"/></c:serAx>`
    case 'stock': {
      const volume = all.filter((i) => effectiveType(def, i) === 'column'), prices = all.filter((i) => effectiveType(def, i) !== 'column')
      const second = volume.length > 0 && prices.some((i) => def.series[i].secondaryAxis)
      return (volume.length ? bars(volume, 'col', false) : '') + stock(prices, second) + pair(false, false) + (second ? pair(false, true) : '')
    }
    default: {
      const by = (t: ChartType[], list: number[]) => list.filter((i) => t.includes(effectiveType(def, i)))
      const horizontal = all.length > 0 && all.every((i) => effectiveType(def, i) === 'bar')
      let groups = '', x2 = false
      two.forEach((list, k) => {
        const second = k > 0, cols = by(['column', 'bar'], list), ar = by(['area'], list), li = by(['line'], list), sc = by(['scatter'], list)
        if (ar.length) groups += areas(ar, second)
        if (cols.length) groups += bars(cols, horizontal ? 'bar' : 'col', second)
        if (li.length) groups += lines(li, second, 'standard')
        if (sc.length) groups += scatter(sc, second)
        if (second && sc.length === list.length) x2 = true
      })
      return groups + pair(horizontal, false) + (two.length > 1 ? (x2 ? valAxis(ctx, 'val2', false) + valAxis(ctx, 'cat2', true) : pair(horizontal, true)) : '')
    }
  }
}

function titleXml(ctx: Ctx): string {
  const { def, data } = ctx
  const head = (tx: string, own: boolean) => `<c:title>${tx}${layoutXml(def.titleLayout)}${flag('overlay', def.titleOverlay)}${spPrXml(def.titleFormat, null, null)}${own ? '' : txPrXml(T(ctx, def.titleText, true), TITLE_PT, AUTO.title)}</c:title>`
  if (def.titleRef) return head(`<c:tx><c:strRef><c:f>${ref(def.titleRef)}</c:f>${strCache([data.titles?.chart ?? ''])}</c:strRef></c:tx>`, false)
  if (def.title === '') return ''
  if (def.title === undefined) return def.series.length === 1 ? head('', false) : def.pivot ? '' : head(`<c:tx>${richXml('Chart Title', T(ctx, def.titleText, true), TITLE_PT, AUTO.title)}</c:tx>`, true)
  return head(`<c:tx>${richXml(def.title, T(ctx, def.titleText, true), TITLE_PT, AUTO.title)}</c:tx>`, true)
}

/** Name of a PivotTable as charts give it: "[Book.xlsx]Sheet 1!PivotTable1". Excel fills in the file. */
export const pivotSourceName = (sheet: string, pivot: string): string => `[]${quoteSheetName(sheet)}!${pivot}`

/** The extension that shows every field button of a PivotChart. */
export const pivotButtonsExt = (p: string): string =>
  `<${p}ext uri="${EXT.pivot}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:pivotOptions>${['dropZoneFilter', 'dropZoneCategories', 'dropZoneData', 'dropZoneSeries', 'dropZonesVisible'].map((z) => `<c14:${z} val="1"/>`).join('')}</c14:pivotOptions></${p}ext>`

/** The <c:chartSpace> part for a chart. */
export function classicChartXml(wb: Workbook, sheetId: string, input: ChartDef): string {
  const def = input.pivot ? followPivot(wb, input) : input
  const ctx: Ctx = { wb, sheetId, def, data: resolveChartData(wb, sheetId, def) }
  const plot = plotXml(ctx), title = titleXml(ctx)
  const pie = PIE_TYPES.has(def.type)
  const legendPos = def.legend ?? (pie || def.type === 'surface' || def.series.length > 1 ? 'bottom' : 'none')
  const legend = legendPos === 'none' ? '' : `<c:legend><c:legendPos val="${{ right: 'r', left: 'l', top: 't', bottom: 'b' }[legendPos]}"/>${(def.legendHidden ?? []).map((i) => `<c:legendEntry><c:idx val="${i}"/><c:delete val="1"/></c:legendEntry>`).join('')}${layoutXml(def.legendLayout)}${flag('overlay', def.legendOverlay)}${spPrXml(def.legendFormat, null, null)}${txPrXml(T(ctx, def.legendText), TEXT_PT, AUTO.text)}</c:legend>`
  const t = def.dataTable
  const table = t && !pie && !isXY(def.type) && def.type !== 'radar' && def.type !== 'surface' ? `<c:dTable>${flag('showHorzBorder', t.horizontal !== false)}${flag('showVertBorder', t.vertical !== false)}${flag('showOutline', t.outline !== false)}${flag('showKeys', t.keys !== false)}<c:spPr><a:noFill/>${lnXml(undefined, AUTO.grid)}</c:spPr>${txPrXml(T(ctx, t.text), TEXT_PT, AUTO.text)}</c:dTable>` : ''
  const hit = def.pivot ? pivotOfChart(wb, def) : null
  const pivot = hit ? `<c:pivotSource><c:name>${escapeXml(pivotSourceName(hit.sheet.name, hit.pivot.name))}</c:name><c:fmtId val="0"/></c:pivotSource>` : ''
  const ext = hit && def.pivot!.buttons !== false ? `<c:extLst>${pivotButtonsExt('c:')}</c:extLst>` : ''
  const l = def.plotLayout
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">${flag('roundedCorners', def.area?.rounded)}${pivot}<c:chart>${title}<c:autoTitleDeleted val="${title ? 0 : 1}"/><c:plotArea>${l ? layoutXml(l, l.outer ? 'outer' : 'inner') : '<c:layout/>'}${plot}${table}${spPrXml(def.plotArea, null, null)}</c:plotArea>${legend}<c:plotVisOnly val="${def.plotHidden ? 0 : 1}"/><c:dispBlanksAs val="${def.blanks ?? 'gap'}"/></c:chart><c:spPr>${fillXml(def.area?.fill, 'bg1')}${lnXml(def.area?.line, AUTO.border)}</c:spPr>${chartText(def)}${ext}</c:chartSpace>`
}
/** Text format of the whole chart (elements write their own as well, so this only matters for new ones). */
function chartText(def: ChartDef): string {
  const t = def.text
  if (!t) return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
  return `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr${t.size ? ` sz="${Math.round(t.size * 100)}"` : ''}${t.bold ? ' b="1"' : ''}${t.italic ? ' i="1"' : ''}>${t.color ? solidXml(t.color) : ''}${t.font ? `<a:latin typeface="${escapeXml(t.font)}"/>` : ''}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`
}

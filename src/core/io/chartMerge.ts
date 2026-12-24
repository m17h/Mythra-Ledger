/**
 * Writing an edited chart back into the chart part it was opened from. The part keeps everything
 * the model has no field for (pictures and patterns as fills, effects, 3-D views, extensions …); only what differs
 * between the definition read at import (`was`) and today's (`now`) is replaced. See merge3.
 */
import type { ChartDef, ChartSeries } from '../model/types'
import { CHARTEX } from '../charts/defaults'
import { AXIS_IDS, NS_A, NS_C, NS_R, pivotButtonsExt } from './chartWrite'
import { escapeXml, unescapeXml } from './ooxml'
import { NS_CX } from './chartexXml'
import type { AxisId } from '../charts/types'
import { attr, clone, elementsOf, kid, kidsNamed, local, merge3, parseEl, serialize, setAttr, sortKids, walk, type El } from './preserve/xml'

const SER = ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'pictureOptions', 'marker', 'explosion', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'xVal', 'val', 'yVal', 'shape', 'bubbleSize', 'bubble3D', 'smooth', 'extLst']
const LABEL_TAIL = ['numFmt', 'spPr', 'txPr', 'dLblPos', 'showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']
const AXIS = ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'crossBetween', 'auto', 'lblAlgn', 'lblOffset', 'baseTimeUnit', 'majorUnit', 'majorTimeUnit', 'minorUnit', 'minorTimeUnit', 'tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl', 'dispUnits', 'extLst']
const GROUP = ['ofPieType', 'barDir', 'wireframe', 'scatterStyle', 'radarStyle', 'grouping', 'varyColors', 'ser', 'dLbls', 'gapWidth', 'gapDepth', 'overlap', 'splitType', 'splitPos', 'custSplit', 'secondPieSize', 'shape', 'serLines', 'dropLines', 'hiLowLines', 'upDownBars', 'marker', 'bubble3D', 'bubbleScale', 'showNegBubbles', 'sizeRepresents', 'firstSliceAng', 'holeSize', 'bandFmts', 'smooth', 'axId', 'extLst']
const GROUPS = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'ofPieChart', 'doughnutChart', 'scatterChart', 'bubbleChart', 'radarChart', 'stockChart', 'surfaceChart', 'surface3DChart']
/** Schema order of the children of every element the writer produces. */
const ORDER: Record<string, readonly string[]> = {
  chartSpace: ['date1904', 'lang', 'roundedCorners', 'AlternateContent', 'style', 'clrMapOvr', 'pivotSource', 'protection', 'chart', 'spPr', 'txPr', 'externalData', 'printSettings', 'userShapes', 'extLst'],
  chart: ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst'],
  title: ['tx', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'],
  legend: ['legendPos', 'legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'],
  dTable: ['showHorzBorder', 'showVertBorder', 'showOutline', 'showKeys', 'spPr', 'txPr', 'extLst'],
  scaling: ['logBase', 'orientation', 'max', 'min', 'extLst'],
  ser: SER, dPt: ['idx', 'invertIfNegative', 'marker', 'bubble3D', 'explosion', 'spPr', 'pictureOptions', 'extLst'],
  dLbls: ['dLbl', 'delete', ...LABEL_TAIL], dLbl: ['idx', 'delete', 'layout', 'tx', ...LABEL_TAIL],
  trendline: ['name', 'spPr', 'trendlineType', 'order', 'period', 'forward', 'backward', 'intercept', 'dispRSqr', 'dispEq', 'trendlineLbl', 'extLst'],
  errBars: ['errDir', 'errBarType', 'errValType', 'noEndCap', 'plus', 'minus', 'val', 'spPr', 'extLst'],
  marker: ['symbol', 'size', 'spPr', 'extLst'],
  upDownBars: ['gapWidth', 'upBars', 'downBars', 'extLst'],
  dispUnits: ['custUnit', 'builtInUnit', 'dispUnitsLbl', 'extLst'],
  manualLayout: ['layoutTarget', 'xMode', 'yMode', 'wMode', 'hMode', 'x', 'y', 'w', 'h', 'extLst'],
  spPr: ['xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'],
  ln: ['noFill', 'solidFill', 'gradFill', 'pattFill', 'prstDash', 'custDash', 'round', 'bevel', 'miter', 'headEnd', 'tailEnd', 'extLst'],
  defRPr: ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'effectLst', 'highlight', 'latin', 'ea', 'cs', 'sym'],
  catAx: AXIS, valAx: AXIS, dateAx: AXIS, serAx: AXIS, ...Object.fromEntries(GROUPS.map((g) => [g, GROUP]))
}
const FILLS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'])
/** One choice each: replaced as a whole when changed. */
const LOOSE = new Set([...FILLS, 'cat', 'val', 'xVal', 'yVal', 'bubbleSize', 'plus', 'minus', 'custSplit', 'datalabelsRange', 'layout', 'subtotals', 'binning', 'strDim', 'numDim'])
const ATOMIC = new Set([...LOOSE, 'tx'])

/** The same for the newer charts (cx:). */
const CX_AXIS = ['catScaling', 'valScaling', 'title', 'units', 'majorGridlines', 'minorGridlines', 'majorTickMarks', 'minorTickMarks', 'tickLabels', 'numFmt', 'spPr', 'txPr', 'extLst']
const CX_LABELS = ['numFmt', 'spPr', 'txPr', 'visibility', 'separator', 'dataLabel', 'dataLabelHidden', 'extLst']
const ORDER_CX: Record<string, readonly string[]> = {
  spPr: ORDER.spPr, ln: ORDER.ln, defRPr: ORDER.defRPr,
  chartSpace: ['chartData', 'chart', 'spPr', 'txPr', 'clrMapOvr', 'fmtOvrs', 'printSettings', 'extLst'],
  chart: ['title', 'plotArea', 'legend', 'extLst'],
  title: ['tx', 'spPr', 'txPr', 'extLst'], legend: ['spPr', 'txPr', 'extLst'],
  data: ['strDim', 'numDim', 'extLst'],
  plotArea: ['plotAreaRegion', 'axis', 'spPr', 'extLst'], plotAreaRegion: ['plotSurface', 'series', 'extLst'],
  series: ['tx', 'spPr', 'valueColors', 'valueColorPositions', 'dataPt', 'dataLabels', 'dataId', 'layoutPr', 'axisId', 'extLst'],
  layoutPr: ['parentLabelLayout', 'regionLabelLayout', 'visibility', 'aggregation', 'binning', 'geography', 'statistics', 'subtotals', 'extLst'],
  dataLabels: CX_LABELS, dataLabel: CX_LABELS, axis: CX_AXIS
}

// The third axis of a 3-D chart is not one of ours.
const groupIds = (g: El) => kidsNamed(g, 'axId').slice(0, 2).map((a) => attr(a, 'val')).join()

/** Give every element its identity among its siblings. */
function identify(root: El, keys: WeakMap<El, string>): void {
  walk(root, (el) => {
    const seen = new Map<string, number>()
    for (const k of elementsOf(el)) {
      const n = local(k.name), v = (t: string) => attr(kid(k, t), 'val')
      let key = n
      if (n === 'ser') key = `ser:${v('idx')}`
      else if (n === 'series') key = `series:${k.attrs.layoutId}`
      else if (n === 'dPt' || n === 'dLbl' || n === 'legendEntry') key = `${n}:${v('idx')}`
      else if (n === 'dataPt' || n === 'dataLabelHidden' || n === 'dataLabel' || n === 'axis' || n === 'data') key = `${n}:${k.attrs.idx ?? k.attrs.id}`
      else if (n === 'ext') key = `ext:${k.attrs.uri}`
      else if (/^(cat|val|date|ser)Ax$/.test(n)) key = `ax:${v('axId')}`
      else if (n === 'axId') key = `axId:${k.attrs.val}`
      else if (n === 'errBars') key = `errBars:${v('errDir') ?? 'y'}`
      else if (/Chart$/.test(n) && GROUPS.includes(n)) key = `${n}:${groupIds(k)}`
      else if (FILLS.has(n)) key = 'fill'
      else if (n === 'crossesAt') key = 'crosses'
      else if (n === 'custUnit') key = 'builtInUnit'
      const i = seen.get(key) ?? 0
      seen.set(key, i + 1)
      keys.set(k, i ? `${key}#${i}` : key)
    }
  })
}

/** Which series of `was` every series of `now` is (they carry no id of their own). */
export function matchSeries(was: readonly ChartSeries[], now: readonly ChartSeries[]): number[] {
  const free = new Set(was.map((_, i) => i))
  const take = (test: (a: ChartSeries, i: number) => boolean) => { for (const i of free) if (test(was[i], i)) { free.delete(i); return i } return -1 }
  const out = now.map((s, i) => (was[i] && was[i].values === s.values && was[i].name === s.name && free.delete(i) ? i : -1))
  now.forEach((s, i) => { if (out[i] < 0) out[i] = take((a) => a.values === s.values && a.name === s.name) })
  now.forEach((s, i) => { if (out[i] < 0) out[i] = take((a) => a.values === s.values) })
  // A series pointed at other cells keeps its place.
  now.forEach((_, i) => { if (out[i] < 0 && now.length === was.length && free.delete(i)) out[i] = i })
  return out
}

/** A generated chart in the terms of the file: its axis ids, series numbers and 3-D groups. */
function localise(root: El, axes: Partial<Record<AxisId | 'ser', string>>, idx: string[], three: boolean): void {
  const ids = new Map<string, string>()
  for (const id of Object.keys(axes) as (AxisId | 'ser')[]) if (axes[id]) ids.set(String(AXIS_IDS[id]), axes[id]!)
  walk(root, (el) => {
    const n = local(el.name)
    if (n === 'axId' || n === 'crossAx') { const to = ids.get(attr(el, 'val') ?? ''); if (to) setAttr(el, 'val', to) }
    if (n === 'ser') { const i = kid(el, 'idx'), to = idx[Number(attr(i, 'val'))]; if (i && to !== undefined) setAttr(i, 'val', to) }
  })
  if (!three) return
  const plot = kid(kid(root, 'chart'), 'plotArea')
  for (const g of elementsOf(plot)) {
    const n = local(g.name)
    if (!/^(bar|line|area|pie|surface)Chart$/.test(n)) continue
    g.name = g.name.replace(/Chart$/, '3DChart')
    // Not allowed on 3-D groups.
    g.kids = elementsOf(g).filter((k) => !['overlap', 'marker', 'firstSliceAng', 'serLines', 'hiLowLines', 'upDownBars'].includes(local(k.name)))
  }
}

/** Labels set on a whole group are moved to its series, where the writer has them. */
function spreadLabels(raw: El): void {
  const plot = kid(kid(raw, 'chart'), 'plotArea')
  for (const g of elementsOf(plot)) {
    if (!GROUPS.includes(local(g.name))) continue
    const d = kid(g, 'dLbls')
    if (!d || !elementsOf(d).some((k) => /^show(Val|CatName|SerName|Percent|BubbleSize)$/.test(local(k.name)) && attr(k, 'val') !== '0')) continue
    for (const s of kidsNamed(g, 'ser')) if (!kid(s, 'dLbls')) { s.kids.push(clone(d)); sortKids(s.kids as El[], SER) }
    g.kids = g.kids.filter((k) => k !== d)
  }
}

export interface MergeInput {
  /** The part, with its references already where the cells are now. */
  raw: string
  was: ChartDef
  now: ChartDef
  write(def: ChartDef): string
  /** What the reader found in the part. */
  axisIds: Partial<Record<AxisId | 'ser', string>>
  series: string[]
}

/** The part with today's chart in it, or null when they have nothing in common any more. */
export function mergeChartXml(m: MergeInput): string | null {
  const ex = CHARTEX.has(m.was.type)
  if (ex !== CHARTEX.has(m.now.type)) return null
  const raw = parseEl(m.raw), W = parseEl(m.write(m.was)), N = parseEl(m.write(m.now))
  for (const [p, uri] of ex ? [['cx', NS_CX], ['a', NS_A], ['r', NS_R]] : [['c', NS_C], ['a', NS_A], ['r', NS_R]]) {
    const has = raw.attrs[`xmlns:${p}`]
    if (has === undefined) raw.attrs[`xmlns:${p}`] = uri
    else if (has !== uri) return null
  }
  if (!ex) {
    const match = matchSeries(m.was.series, m.now.series)
    let next = Math.max(-1, ...m.series.map(Number)) + 1
    localise(W, m.axisIds, m.series, !!m.was.from3d)
    localise(N, m.axisIds, match.map((i) => (i >= 0 && m.series[i] !== undefined ? m.series[i] : String(next++))), !!m.now.from3d)
    // Automatic order numbers follow the file's as long as nothing moved.
    if (match.every((v, i) => v === i) && match.length === m.was.series.length) for (const t of [W, N]) walk(t, (el) => { if (local(el.name) === 'ser') el.kids = el.kids.filter((k) => typeof k === 'string' || local(k.name) !== 'order') })
    spreadLabels(raw)
  }
  const keys = new WeakMap<El, string>()
  for (const t of [raw, W, N]) identify(t, keys)
  // A text in one piece keeps its settings; one of several formatted pieces is replaced whole.
  let pieces = false
  walk(raw, (el) => { const rich = local(el.name) === 'title' ? kid(kid(el, 'tx'), 'rich') : undefined; if (rich && (kidsNamed(rich, 'p').length !== 1 || kidsNamed(kid(rich, 'p')!, 'r').length !== 1)) pieces = true })
  const opts = { key: (el: El) => keys.get(el) ?? local(el.name), order: ex ? ORDER_CX : ORDER, atomic: pieces ? ATOMIC : LOOSE }
  if (!ex) keepSeries(raw, W, N, keys, opts)
  const out = merge3(raw, W, N, opts)
  if (!ex) {
    // Lines, markers and the like only belong to some kinds of groups; a new group is ours whole.
    const plot = kid(kid(out, 'chart'), 'plotArea'), chart = kid(out, 'chart')
    if (chart && !elementsOf(plot).some((g) => /3DChart$/.test(local(g.name)))) chart.kids = elementsOf(chart).filter((k) => !['view3D', 'floor', 'sideWall', 'backWall'].includes(local(k.name)))
    if (!plot || !elementsOf(plot).some((g) => GROUPS.includes(local(g.name)))) return null
    // Axes come after the groups and before the table.
    const rank = (k: El) => { const n = local(k.name); return n === 'layout' ? 0 : GROUPS.includes(n) ? 1 : /Ax$/.test(n) ? 2 : n === 'dTable' ? 3 : n === 'spPr' ? 4 : 5 }
    // Stable: the first pair of axes is the primary one for Excel.
    plot.kids = elementsOf(plot).sort((a, b) => rank(a) - rank(b))
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(out)}`
}

/**
 * The part with its link to a PivotTable as it is now: under its present name, or without one.
 * Undefined: the table is not one of the model's, so what the file says stays.
 */
export function relinkPivot(xml: string, link: { name: string; buttons?: boolean } | null | undefined): string {
  if (link === undefined || !/<(?:[\w.-]+:)?pivotSource\b/.test(xml)) return xml
  const root = parseEl(xml), source = kid(root, 'pivotSource'), ext = kid(root, 'extLst')
  if (!source) return xml
  const text = (el: El | undefined) => (el ? el.kids.filter((k) => typeof k === 'string').join('') : ''), name = kid(source, 'name')
  if (link && link.buttons === undefined && name && unescapeXml(text(name)).replace(/\[[^\]]*\]/, '[]') === link.name) return xml
  if (link && name) name.kids = [escapeXml(link.name)]
  else {
    root.kids = root.kids.filter((k) => k !== source)
    const chart = kid(root, 'chart')
    if (chart) chart.kids = chart.kids.filter((k) => typeof k === 'string' || local(k.name) !== 'pivotFmts')
  }
  if (ext && (!link || link.buttons !== undefined)) {
    ext.kids = ext.kids.filter((k) => typeof k === 'string' || !elementsOf(k).some((o) => local(o.name) === 'pivotOptions'))
    if (link?.buttons) ext.kids.push(parseEl(pivotButtonsExt(kidPrefix(ext))))
    if (!elementsOf(ext).length) root.kids = root.kids.filter((k) => k !== ext)
  } else if (link?.buttons) root.kids.push({ name: root.name.replace('chartSpace', 'extLst'), attrs: {}, kids: [parseEl(pivotButtonsExt(kidPrefix(root)))] })
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(root)}`
}
const kidPrefix = (el: El) => (el.name.includes(':') ? el.name.slice(0, el.name.indexOf(':') + 1) : '')

/** What a chart part has that the model does not, in words (for the save warning). */
export function chartDetails(xml: string): string[] {
  const has = (tag: string) => new RegExp(`<(?:[\\w.-]+:)?(?:${tag})\\b`).test(xml)
  return [
    ...(has('view3D') ? ['3-D view'] : []),
    ...(has('blipFill|pattFill') ? ['picture and pattern fills'] : []),
    ...(/<(?:[\w.-]+:)?(defRPr|rPr)\b(?:(?!<\/(?:[\w.-]+:)?\1>)[^])*<(?:[\w.-]+:)?gradFill\b/.test(xml.replace(/<(?:[\w.-]+:)?(?:defRPr|rPr)\b[^>]*\/>/g, '')) ? ['text filled with a gradient'] : []),
    ...(/<(?:[\w.-]+:)?(?:effectLst|scene3d|sp3d)\b[^>]*[^/]>/.test(xml) ? ['effects'] : []),
    ...(has('userShapes') ? ['shapes drawn inside'] : [])
  ]
}

/** A series that moves to another axis (a new group for the file) takes its details along. */
function keepSeries(raw: El, W: El, N: El, keys: WeakMap<El, string>, opts: Parameters<typeof merge3>[3]): void {
  const groups = (t: El) => elementsOf(kid(kid(t, 'chart'), 'plotArea')).filter((g) => GROUPS.includes(local(g.name)))
  const have = new Set(groups(raw).map((g) => keys.get(g)))
  const find = (t: El, kind: string, key: string | undefined) => { for (const g of groups(t)) if (local(g.name) === kind) for (const s of kidsNamed(g, 'ser')) if (keys.get(s) === key) return s; return undefined }
  for (const g of groups(N)) {
    const inFile = have.has(keys.get(g))
    g.kids = elementsOf(g).map((s) => {
      if (local(s.name) !== 'ser') return s
      const key = keys.get(s), r = find(raw, local(g.name), key), w = find(W, local(g.name), key)
      if (!r || !w) return s
      const home = inFile && groups(raw).some((q) => keys.get(q) === keys.get(g) && kidsNamed(q, 'ser').includes(r))
      if (home) return s
      const merged = merge3(r, w, s, opts)
      keys.set(merged, key!)
      return merged
    })
  }
}


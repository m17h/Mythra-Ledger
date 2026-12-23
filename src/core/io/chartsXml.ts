/**
 * Native Excel charts (DrawingML, ECMA-376 Part 1 §21.2): Cellar charts are written as real
 * xl/charts/chartN.xml parts anchored in the sheet's drawing, so Excel (and LibreOffice, Numbers)
 * show them; native charts in opened files are read into Cellar's chart model.
 *
 * Cellar's sidecar stays the source of truth for Cellar-only styling: each written chart records its
 * drawing name and a fingerprint of the chart XML. Unedited charts come back exactly from the
 * sidecar (with the native anchor); charts edited in Excel use the parsed native definition plus
 * the Cellar-only fields; charts added in Excel are parsed; charts deleted in Excel stay deleted.
 * Pure TS (no DOM, no Node) apart from the JSZip instance passed in.
 */
import type JSZip from 'jszip'
import { parseSheetRange } from '../model/address'
import type { ChartDef, ChartSeries, ChartType } from '../model/types'
import type { Workbook } from '../model/workbook'
import { readRef, seriesName, effectiveType } from '../charts/data'
import { seriesColorRef } from '../charts/palette'
import { drawingColor, schemeColor } from './colorXml'
import { escapeXml } from './ooxml'
import { child, children, findAll, local, parseXml, path, type XNode } from './xmlTree'

const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
export const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
export const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing'
export const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
export const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml'
const EMU_PER_PX = 9525

/** FNV-1a fingerprint (same scheme as the sidecar signatures). */
export function chartFingerprint(s: string): string {
  let h = 2166136261
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619)
  return (h >>> 0).toString(16)
}

// ---------------------------------------------------------------------------
// export: ChartDef -> chartSpace XML
// ---------------------------------------------------------------------------

const ref = (f: string) => escapeXml(f.replace(/^=/, ''))
const isCellRef = (s: string | undefined) => !!s && (/!/.test(s) || /^\$?[A-Z]{1,3}\$?\d+$/.test(s)) && !!parseSheetRange(s.replace(/^=/, ''))
const solid = (c: string) => `<c:spPr><a:solidFill>${drawingColor(c)}</a:solidFill></c:spPr>`
const line = (c: string, w = 28575) => `<c:spPr><a:ln w="${w}" cap="rnd"><a:solidFill>${drawingColor(c)}</a:solidFill><a:round/></a:ln></c:spPr>`

function rich(text: string, size = 1400): string {
  return `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="${size}" b="0"/><a:t>${escapeXml(text)}</a:t></a:r></a:p></c:rich></c:tx>`
}

function numCache(values: (number | null)[], fmt = 'General'): string {
  const pts = values.map((v, i) => (v === null || !Number.isFinite(v) ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')
  return `<c:numCache><c:formatCode>${escapeXml(fmt)}</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numCache>`
}
function strCache(values: string[]): string {
  return `<c:strCache><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${escapeXml(v)}</c:v></c:pt>`).join('')}</c:strCache>`
}

interface Ctx {
  wb: Workbook
  sheetId: string
}

function numRef(ctx: Ctx, f: string): string {
  const cells = readRef(ctx.wb, ctx.sheetId, f)
  const vals = (cells?.values ?? []).map((v) => (typeof v === 'number' ? v : null))
  const fmt = cells?.formats.find((x) => x) ?? 'General'
  return `<c:numRef><c:f>${ref(f)}</c:f>${numCache(vals, fmt)}</c:numRef>`
}
function catRef(ctx: Ctx, f: string): string {
  const cells = readRef(ctx.wb, ctx.sheetId, f)
  const vals = cells?.values ?? []
  if (vals.length && vals.every((v) => typeof v === 'number' || v === null)) return `<c:numRef><c:f>${ref(f)}</c:f>${numCache(vals as (number | null)[])}</c:numRef>`
  return `<c:strRef><c:f>${ref(f)}</c:f>${strCache(vals.map((v) => (v === null ? '' : typeof v === 'object' ? v.code : String(v))))}</c:strRef>`
}
function seriesTx(ctx: Ctx, s: ChartSeries, i: number): string {
  if (s.name && isCellRef(s.name)) return `<c:tx><c:strRef><c:f>${ref(s.name)}</c:f>${strCache([seriesName(ctx.wb, ctx.sheetId, s.name, i)])}</c:strRef></c:tx>`
  return `<c:tx><c:v>${escapeXml(seriesName(ctx.wb, ctx.sheetId, s.name, i))}</c:v></c:tx>`
}

type Group = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'radar' | 'stock'

function serXml(ctx: Ctx, def: ChartDef, s: ChartSeries, i: number, group: Group, labels: boolean): string {
  const color = s.color ?? seriesColorRef(i, def.palette, ctx.wb.theme.colors)
  let x = `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${seriesTx(ctx, s, i)}`
  if (group === 'line' || group === 'radar') x += line(color) + `<c:marker><c:symbol val="${def.style?.markers === true || group === 'radar' ? 'circle' : 'none'}"/></c:marker>`
  else if (group === 'scatter') x += (def.style?.lines === true ? line(color, 19050) : '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>') + `<c:marker><c:symbol val="circle"/><c:size val="5"/>${solid(color)}</c:marker>`
  else if (group === 'stock') x += '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
  else if (group === 'pie' || group === 'doughnut') {
    const n = readRef(ctx.wb, ctx.sheetId, s.values)?.values.length ?? 0
    for (let k = 0; k < n; k++) x += `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/>${solid(seriesColorRef(k, def.palette, ctx.wb.theme.colors))}</c:dPt>`
  } else x += solid(color)
  if (group === 'bar') x += '<c:invertIfNegative val="0"/>'
  if (labels) x += `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${group === 'pie' || group === 'doughnut' ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${group === 'pie' || group === 'doughnut' ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`
  if (group === 'scatter' || group === 'bubble') {
    if (s.xValues) x += `<c:xVal>${catRef(ctx, s.xValues)}</c:xVal>`
    x += `<c:yVal>${numRef(ctx, s.values)}</c:yVal>`
    if (group === 'bubble') x += `<c:bubbleSize>${numRef(ctx, s.sizes ?? s.values)}</c:bubbleSize><c:bubble3D val="0"/>`
    else x += '<c:smooth val="0"/>'
  } else {
    if (s.categories) x += `<c:cat>${catRef(ctx, s.categories)}</c:cat>`
    x += `<c:val>${numRef(ctx, s.values)}</c:val>`
    if (group === 'line') x += '<c:smooth val="0"/>'
  }
  return x + '</c:ser>'
}

function axes(def: ChartDef, cat: number, val: number, opts: { xy?: boolean; horizontal?: boolean; secondary?: boolean; deleteCat?: boolean }): string {
  const grid = def.gridlines !== false && !opts.secondary ? '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' : ''
  const title = (t: string | undefined) => (t ? `<c:title>${rich(t, 1000)}<c:overlay val="0"/></c:title>` : '')
  const catPos = opts.horizontal ? 'l' : 'b'
  const valPos = opts.horizontal ? 'b' : opts.secondary ? 'r' : 'l'
  const xTitle = opts.secondary ? undefined : def.xAxisTitle
  const yTitle = opts.secondary ? undefined : def.yAxisTitle
  const catAx = opts.xy
    ? `<c:valAx><c:axId val="${cat}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${title(xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${val}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
    : `<c:catAx><c:axId val="${cat}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${opts.deleteCat ? 1 : 0}"/><c:axPos val="${catPos}"/>${title(opts.horizontal ? yTitle : xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${val}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`
  const valAx = `<c:valAx><c:axId val="${val}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${valPos}"/>${grid}${title(opts.horizontal ? xTitle : yTitle)}<c:numFmt formatCode="${def.stacked === 'percent' ? '0%' : 'General'}" sourceLinked="${def.stacked === 'percent' ? 0 : 1}"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cat}"/><c:crosses val="${opts.secondary ? 'max' : 'autoZero'}"/><c:crossBetween val="${opts.xy ? 'midCat' : 'between'}"/></c:valAx>`
  return catAx + valAx
}

/** The <c:chartSpace> part for a chart. */
export function chartSpaceXml(wb: Workbook, sheetId: string, def: ChartDef): string {
  const ctx: Ctx = { wb, sheetId }
  const grouping = def.stacked === 'stacked' ? 'stacked' : def.stacked === 'percent' ? 'percentStacked' : null
  const labels = !!def.dataLabels
  const AX1 = 500000001
  const AX2 = 500000002
  const AX3 = 500000003
  const AX4 = 500000004
  let plot = ''
  const idx = def.series.map((_, i) => i)
  const ser = (group: Group, list: number[]) => list.map((i) => serXml(ctx, def, def.series[i], i, group, labels)).join('')
  const axIds = (a: number, b: number) => `<c:axId val="${a}"/><c:axId val="${b}"/>`
  switch (def.type) {
    case 'column':
    case 'bar':
      plot = `<c:barChart><c:barDir val="${def.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping ?? 'clustered'}"/><c:varyColors val="0"/>${ser('bar', idx)}<c:gapWidth val="${grouping ? 150 : 219}"/>${grouping ? '<c:overlap val="100"/>' : '<c:overlap val="-27"/>'}${axIds(AX1, AX2)}</c:barChart>` + axes(def, AX1, AX2, { horizontal: def.type === 'bar' })
      break
    case 'line':
      plot = `<c:lineChart><c:grouping val="${grouping ?? 'standard'}"/><c:varyColors val="0"/>${ser('line', idx)}<c:marker val="1"/>${axIds(AX1, AX2)}</c:lineChart>` + axes(def, AX1, AX2, {})
      break
    case 'area':
      plot = `<c:areaChart><c:grouping val="${grouping ?? 'standard'}"/><c:varyColors val="0"/>${ser('area', idx)}${axIds(AX1, AX2)}</c:areaChart>` + axes(def, AX1, AX2, {})
      break
    case 'pie':
      plot = `<c:pieChart><c:varyColors val="1"/>${ser('pie', idx.slice(0, 1))}<c:firstSliceAng val="0"/></c:pieChart>`
      break
    case 'doughnut':
      plot = `<c:doughnutChart><c:varyColors val="1"/>${ser('doughnut', idx.slice(0, 1))}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`
      break
    case 'scatter':
      plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser('scatter', idx)}${axIds(AX1, AX2)}</c:scatterChart>` + axes(def, AX1, AX2, { xy: true })
      break
    case 'bubble':
      plot = `<c:bubbleChart><c:varyColors val="0"/>${ser('bubble', idx)}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/>${axIds(AX1, AX2)}</c:bubbleChart>` + axes(def, AX1, AX2, { xy: true })
      break
    case 'radar':
      plot = `<c:radarChart><c:radarStyle val="${def.style?.filled ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${ser('radar', idx)}${axIds(AX1, AX2)}</c:radarChart>` + axes(def, AX1, AX2, {})
      break
    case 'stock':
      plot = `<c:stockChart>${ser('stock', idx)}<c:hiLowLines/>${idx.length === 4 ? '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>' : ''}${axIds(AX1, AX2)}</c:stockChart>` + axes(def, AX1, AX2, {})
      break
    case 'combo': {
      const by = (t: ChartType, secondary: boolean) => idx.filter((i) => effectiveType(def, i) === t && !!def.series[i].secondaryAxis === secondary)
      const groups: string[] = []
      const secondaryUsed = def.series.some((s) => s.secondaryAxis)
      for (const secondary of secondaryUsed ? [false, true] : [false]) {
        const [a, b] = secondary ? [AX3, AX4] : [AX1, AX2]
        const cols = [...by('column', secondary), ...by('bar', secondary)]
        if (cols.length) groups.push(`<c:barChart><c:barDir val="col"/><c:grouping val="${grouping ?? 'clustered'}"/><c:varyColors val="0"/>${ser('bar', cols)}<c:gapWidth val="219"/>${grouping ? '<c:overlap val="100"/>' : '<c:overlap val="-27"/>'}${axIds(a, b)}</c:barChart>`)
        const areas = by('area', secondary)
        if (areas.length) groups.push(`<c:areaChart><c:grouping val="${grouping ?? 'standard'}"/><c:varyColors val="0"/>${ser('area', areas)}${axIds(a, b)}</c:areaChart>`)
        const lines = by('line', secondary)
        if (lines.length) groups.push(`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser('line', lines)}<c:marker val="1"/>${axIds(a, b)}</c:lineChart>`)
      }
      plot = groups.join('') + axes(def, AX1, AX2, {}) + (secondaryUsed ? axes(def, AX3, AX4, { secondary: true, deleteCat: true }) : '')
      break
    }
  }
  const titleText = def.title === undefined ? (def.series.length === 1 ? null : 'Chart Title') : def.title
  const title = def.title === '' ? '' : titleText === null ? '<c:title><c:overlay val="0"/></c:title>' : `<c:title>${rich(titleText)}<c:overlay val="0"/></c:title>`
  const pie = def.type === 'pie' || def.type === 'doughnut'
  const legendPos = def.legend ?? (pie || def.series.length > 1 ? 'bottom' : 'none')
  const legend = legendPos === 'none' ? '' : `<c:legend><c:legendPos val="${{ right: 'r', left: 'l', top: 't', bottom: 'b' }[legendPos]}"/><c:overlay val="0"/></c:legend>`
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${def.title === '' ? 1 : 0}"/><c:plotArea><c:layout/>${plot}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>`
}

/** Whether a chart part was written by chartSpaceXml (nothing in it is unknown to the model). */
export const isGeneratedChart = (xml: string): boolean =>
  xml.includes(`<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:roundedCorners val="0"/><c:chart>`)

/** xdr:twoCellAnchor holding a chart graphic frame. */
export function chartAnchorXml(def: ChartDef, frameId: number, name: string, relId: string): string {
  const pt = (tag: string, a: ChartDef['anchor']['from']) => `<xdr:${tag}><xdr:col>${a.col}</xdr:col><xdr:colOff>${Math.round((a.dx ?? 0) * EMU_PER_PX)}</xdr:colOff><xdr:row>${a.row}</xdr:row><xdr:rowOff>${Math.round((a.dy ?? 0) * EMU_PER_PX)}</xdr:rowOff></xdr:${tag}>`
  return `<xdr:twoCellAnchor editAs="oneCell">${pt('from', def.anchor.from)}${pt('to', def.anchor.to)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${frameId}" name="${escapeXml(name)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
}

function relsAdd(rels: string | undefined, entries: { id: string; type: string; target: string }[]): string {
  const base = rels ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  return base.replace('</Relationships>', () => entries.map((e) => `<Relationship Id="${e.id}" Type="${e.type}" Target="${escapeXml(e.target)}"/>`).join('') + '</Relationships>')
}

export function resolvePart(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = base.split('/')
  parts.pop()
  for (const p of target.split('/')) {
    if (p === '..') parts.pop()
    else if (p && p !== '.') parts.push(p)
  }
  return parts.join('/')
}
const relsPathOf = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels')

export interface WrittenChart {
  id: string
  nativeName: string
  nativeHash: string
}

/**
 * Write a sheet's charts as native parts into `zip`, adding them to the sheet's drawing (creating
 * one if ExcelJS wrote none). Anchors in the drawing are ordered by z (charts and pictures).
 * Returns the updated sheet XML (with <drawing> when added) and what was written for the sidecar.
 */
export async function writeSheetCharts(
  zip: JSZip,
  sheetPath: string,
  sheetXml: string,
  wb: Workbook,
  sheetId: string,
  charts: ChartDef[],
  imageZ: (number | undefined)[],
  counter: { chart: number; drawing: number }
): Promise<{ xml: string; written: WrittenChart[] }> {
  if (!charts.length) return { xml: sheetXml, written: [] }
  const sheetRelsPath = relsPathOf(sheetPath)
  let sheetRels = await zip.file(sheetRelsPath)?.async('string')
  const drawingRel = sheetRels && /<Relationship\b[^>]*Type="[^"]*\/drawing"[^>]*>/.exec(sheetRels)?.[0]
  let drawingPath: string
  let drawingXml: string
  let xml = sheetXml
  if (drawingRel) {
    drawingPath = resolvePart(sheetPath, /Target="([^"]+)"/.exec(drawingRel)![1])
    drawingXml = (await zip.file(drawingPath)?.async('string')) ?? ''
  } else {
    while (zip.file(`xl/drawings/drawing${++counter.drawing}.xml`)) {
      /* find a free name */
    }
    drawingPath = `xl/drawings/drawing${counter.drawing}.xml`
    drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"></xdr:wsDr>`
    const id = 'rIdCellarDrawing'
    sheetRels = relsAdd(sheetRels, [{ id, type: REL_DRAWING, target: `../drawings/drawing${counter.drawing}.xml` }])
    zip.file(sheetRelsPath, sheetRels)
    // CT_Worksheet: <drawing> comes after headerFooter/breaks/ignoredErrors, before legacyDrawing … extLst.
    xml = xml.replace(/<legacyDrawing\b|<legacyDrawingHF\b|<drawingHF\b|<picture\b|<oleObjects\b|<controls\b|<webPublishItems\b|<tableParts\b|<extLst\b|<\/worksheet>/, (m) => `<drawing xmlns:r="${NS_R}" r:id="${id}"/>${m}`)
    await addContentType(zip, '/' + drawingPath, CT_DRAWING)
  }
  const drawingRelsPath = relsPathOf(drawingPath)
  const relEntries: { id: string; type: string; target: string }[] = []
  const written: WrittenChart[] = []
  const anchors: { z: number; order: number; xml: string }[] = []
  const parts: string[] = []
  // Existing anchors (ExcelJS pictures, in p.images order).
  const body = /<xdr:wsDr\b[^>]*>([\s\S]*)<\/xdr:wsDr>/.exec(drawingXml)?.[1] ?? ''
  const existing = [...body.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/xdr:\1>/g)].map((m) => m[0])
  existing.forEach((a, i) => anchors.push({ z: imageZ[i] ?? i, order: anchors.length, xml: a }))
  charts.forEach((def, i) => {
    const n = ++counter.chart
    const part = `xl/charts/chart${n}.xml`
    const chartXml = chartSpaceXml(wb, sheetId, def)
    zip.file(part, chartXml)
    parts.push(part)
    const relId = `rIdCellarChart${n}`
    relEntries.push({ id: relId, type: REL_CHART, target: `../charts/chart${n}.xml` })
    const nativeName = `Chart ${n}`
    anchors.push({ z: def.z ?? existing.length + i, order: anchors.length, xml: chartAnchorXml(def, 1000 + n, nativeName, relId) })
    written.push({ id: def.id, nativeName, nativeHash: chartFingerprint(chartXml) })
  })
  for (const part of parts) await addContentType(zip, "/" + part, CT_CHART)
  anchors.sort((a, b) => a.z - b.z || a.order - b.order)
  const open = /<xdr:wsDr\b[^>]*>/.exec(drawingXml)![0]
  const withC = open.includes('xmlns:a=') ? open : open.replace('>', ` xmlns:a="${NS_A}">`)
  zip.file(drawingPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${withC}${anchors.map((a) => a.xml).join('')}</xdr:wsDr>`)
  zip.file(drawingRelsPath, relsAdd(await zip.file(drawingRelsPath)?.async('string'), relEntries))
  return { xml, written }
}

async function addContentType(zip: JSZip, partName: string, type: string): Promise<void> {
  const types = await zip.file('[Content_Types].xml')!.async('string')
  if (types.includes(`PartName="${partName}"`)) return
  zip.file('[Content_Types].xml', types.replace('</Types>', () => `<Override PartName="${partName}" ContentType="${type}"/></Types>`))
}

// ---------------------------------------------------------------------------
// import: chart XML -> ChartDef
// ---------------------------------------------------------------------------

export interface NativeChart {
  def: Omit<ChartDef, 'id'>
  nativeName: string
  nativeHash: string
  /** Where it was read: position in the drawing, relationship id there, chart part. */
  at: number
  rel: string
  part: string
}

const val = (n: XNode | undefined, name: string) => child(n, name)?.attrs.val
const textOf = (n: XNode | undefined): string =>
  n ? findAll(n, 't').map((t) => t.text).join('') : ''

function seriesFrom(ser: XNode, kind: string, index: number): ChartSeries {
  const s: ChartSeries = { values: '' }
  const tx = child(ser, 'tx')
  const txRef = path(tx, 'strRef', 'f')?.text
  if (txRef) s.name = txRef.trim()
  else if (child(tx, 'v')) s.name = child(tx, 'v')!.text
  const fOf = (n: XNode | undefined) => (n ? path(n, 'numRef', 'f')?.text ?? path(n, 'strRef', 'f')?.text ?? path(n, 'multiLvlStrRef', 'f')?.text : undefined)?.trim()
  if (kind === 'scatter' || kind === 'bubble') {
    s.values = fOf(child(ser, 'yVal')) ?? ''
    const x = fOf(child(ser, 'xVal'))
    if (x) s.xValues = x
    const z = fOf(child(ser, 'bubbleSize'))
    if (z) s.sizes = z
  } else {
    s.values = fOf(child(ser, 'val')) ?? ''
    const c = fOf(child(ser, 'cat'))
    if (c) s.categories = c
  }
  if (kind !== 'pie' && kind !== 'doughnut') {
    const fill = path(ser, 'spPr', 'solidFill') ?? path(ser, 'spPr', 'ln', 'solidFill'), rgb = child(fill, 'srgbClr')?.attrs.val, scheme = child(fill, 'schemeClr')
    const color = rgb ? '#' + rgb.toUpperCase() : scheme && schemeColor(scheme.attrs.val ?? '', scheme.children.map((m) => ({ name: local(m.name), val: Number(m.attrs.val) })))
    // The colour the series would get by itself is no choice of the user's.
    if (color && color !== seriesColorRef(index)) s.color = color
  }
  return s
}

const KINDS: Record<string, ChartType> = {
  barChart: 'column', bar3DChart: 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'bubble', radarChart: 'radar', stockChart: 'stock'
}

/** Parse a chartSpace part into a Cellar chart definition (anchor filled in by the caller). */
export function chartFromXml(xml: string): Omit<ChartDef, 'id' | 'anchor'> | null {
  const root = parseXml(xml)
  const chart = child(root, 'chart')
  const plot = child(chart, 'plotArea')
  if (!plot) return null
  const groups = plot.children.filter((c) => KINDS[local(c.name)])
  if (!groups.length) return null
  const series: ChartSeries[] = []
  const types = new Set<ChartType>()
  let stacked: ChartDef['stacked']
  const axisIds = groups.map((g) => children(g, 'axId').map((a) => a.attrs.val))
  for (const [gi, g] of groups.entries()) {
    const kind = local(g.name)
    let type = KINDS[kind]
    if (kind.startsWith('bar') && val(g, 'barDir') === 'bar') type = 'bar'
    types.add(type)
    const grouping = val(g, 'grouping')
    if (grouping === 'stacked') stacked = 'stacked'
    if (grouping === 'percentStacked') stacked = 'percent'
    for (const ser of children(g, 'ser')) {
      const s = seriesFrom(ser, KINDS[kind], series.length)
      if (!s.values) continue
      if (groups.length > 1) {
        s.chartType = type
        if (gi > 0 && axisIds[gi].join() !== axisIds[0].join()) s.secondaryAxis = true
      }
      series.push(s)
    }
  }
  const def: Omit<ChartDef, 'id' | 'anchor'> = { type: types.size > 1 ? 'combo' : [...types][0], series }
  if (stacked && def.type !== 'pie' && def.type !== 'doughnut') def.stacked = stacked
  const t = child(chart, 'title')
  const deleted = val(chart, 'autoTitleDeleted') === '1'
  if (t && child(t, 'tx')) def.title = textOf(child(t, 'tx'))
  else if (!t && deleted) def.title = ''
  const legend = child(chart, 'legend')
  const pos = val(legend, 'legendPos')
  def.legend = !legend ? 'none' : pos === 'r' || pos === 'tr' ? 'right' : pos === 'l' ? 'left' : pos === 't' ? 'top' : 'bottom'
  const axTitle = (ax: XNode | undefined) => (ax && child(child(ax, 'title'), 'tx') ? textOf(child(child(ax, 'title'), 'tx')) : undefined)
  const catAx = child(plot, 'catAx') ?? child(plot, 'dateAx')
  const valAxes = children(plot, 'valAx')
  const horizontal = def.type === 'bar'
  const xAx = def.type === 'scatter' || def.type === 'bubble' ? valAxes.find((a) => val(a, 'axPos') === 'b') ?? valAxes[0] : catAx
  const yAx = def.type === 'scatter' || def.type === 'bubble' ? valAxes.find((a) => a !== xAx) : valAxes[0]
  const xt = axTitle(horizontal ? yAx : xAx)
  const yt = axTitle(horizontal ? xAx : yAx)
  if (xt) def.xAxisTitle = xt
  if (yt) def.yAxisTitle = yt
  if (yAx && !child(yAx, 'majorGridlines') && def.type !== 'pie' && def.type !== 'doughnut') def.gridlines = false
  if (groups.some((g) => val(child(g, 'dLbls'), 'showVal') === '1' || val(child(g, 'dLbls'), 'showPercent') === '1') || findAll(plot, 'ser').some((s) => val(child(s, 'dLbls'), 'showVal') === '1' || val(child(s, 'dLbls'), 'showPercent') === '1')) def.dataLabels = true
  if (groups.some((g) => local(g.name) === 'lineChart') && findAll(plot, 'symbol').some((s) => s.attrs.val && s.attrs.val !== 'none')) def.style = { markers: true }
  return def
}

/** Native charts of a sheet (via its drawing), in drawing order. Damaged parts are skipped. */
export async function readSheetCharts(zip: JSZip, sheetPath: string): Promise<NativeChart[]> {
  const rels = await zip.file(relsPathOf(sheetPath))?.async('string')
  const drawingTarget = rels && /<Relationship\b[^>]*Type="[^"]*\/drawing"[^>]*Target="([^"]+)"|<Relationship\b[^>]*Target="([^"]+)"[^>]*Type="[^"]*\/drawing"/.exec(rels)
  if (!drawingTarget) return []
  const drawingPath = resolvePart(sheetPath, drawingTarget[1] ?? drawingTarget[2])
  const drawingXml = await zip.file(drawingPath)?.async('string')
  if (!drawingXml || !drawingXml.includes('drawingml/2006/chart')) return []
  const drels = (await zip.file(relsPathOf(drawingPath))?.async('string')) ?? ''
  const targets = new Map([...drels.matchAll(/<Relationship\b([^>]*)\/?>/g)].map((m) => [/\bId="([^"]+)"/.exec(m[1])?.[1], /\bTarget="([^"]+)"/.exec(m[1])?.[1]]))
  const out: NativeChart[] = []
  let root: XNode
  try {
    root = parseXml(drawingXml)
  } catch {
    return []
  }
  for (const [at, anchor] of root.children.entries()) {
    const kind = local(anchor.name)
    if (kind !== 'twoCellAnchor' && kind !== 'oneCellAnchor') continue
    const frame = child(anchor, 'graphicFrame')
    const chartEl = frame && findAll(frame, 'chart').find((c) => Object.keys(c.attrs).some((a) => local(a) === 'id'))
    if (!chartEl) continue
    const rid = Object.entries(chartEl.attrs).find(([a]) => local(a) === 'id')![1]
    const target = targets.get(rid)
    if (!target) continue
    const part = resolvePart(drawingPath, target)
    const xml = await zip.file(part)?.async('string')
    if (!xml) continue
    let parsed: ReturnType<typeof chartFromXml>
    try {
      parsed = chartFromXml(xml)
    } catch {
      continue
    }
    if (!parsed) continue
    const pt = (n: XNode | undefined) => ({ col: Number(child(n, 'col')?.text ?? 0), row: Number(child(n, 'row')?.text ?? 0), dx: Number(child(n, 'colOff')?.text ?? 0) / EMU_PER_PX, dy: Number(child(n, 'rowOff')?.text ?? 0) / EMU_PER_PX })
    const from = pt(child(anchor, 'from'))
    let to = pt(child(anchor, 'to'))
    if (kind === 'oneCellAnchor') {
      const ext = child(anchor, 'ext')
      to = { ...from, dx: (from.dx ?? 0) + Number(ext?.attrs.cx ?? 0) / EMU_PER_PX, dy: (from.dy ?? 0) + Number(ext?.attrs.cy ?? 0) / EMU_PER_PX }
    }
    const nativeName = path(frame, 'nvGraphicFramePr', 'cNvPr')?.attrs.name ?? ''
    out.push({ def: { ...parsed, anchor: { from, to } }, nativeName, nativeHash: chartFingerprint(xml), at, rel: rid, part })
  }
  return out
}

/** Cellar-only chart fields kept from the sidecar when a chart was edited in Excel. */
const CELLAR_ONLY: (keyof ChartDef)[] = ['palette', 'style', 'z']

/**
 * Combine native charts with sidecar charts (which carry nativeName/nativeHash when Cellar wrote
 * them natively). Sidecar charts written before native export (no nativeName) are kept as-is.
 */
export function mergeCharts(native: NativeChart[], sidecar: (ChartDef & { nativeName?: string; nativeHash?: string })[], newId: () => string): ChartDef[] {
  const legacy = sidecar.filter((c) => !c.nativeName)
  const byName = new Map(sidecar.filter((c) => c.nativeName).map((c) => [c.nativeName!, c]))
  const out: ChartDef[] = legacy.map(strip)
  for (const n of native) {
    const s = byName.get(n.nativeName)
    if (s && s.nativeHash === n.nativeHash) out.push({ ...strip(s), anchor: n.def.anchor })
    else if (s) {
      const merged: ChartDef = { ...(n.def as ChartDef), id: s.id }
      for (const k of CELLAR_ONLY) if (s[k] !== undefined) (merged as unknown as Record<string, unknown>)[k] = s[k]
      // Series colours chosen in Cellar win when Excel only restyled defaults.
      out.push(merged)
    } else out.push({ ...(n.def as ChartDef), id: newId() })
  }
  return out
}

function strip(c: ChartDef & { nativeName?: string; nativeHash?: string }): ChartDef {
  const { nativeName: _a, nativeHash: _b, ...rest } = c
  void _a
  void _b
  return rest
}

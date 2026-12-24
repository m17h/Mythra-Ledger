/**
 * Native Excel charts (DrawingML, ECMA-376 Part 1 §21.2): Cellar charts are written as real
 * xl/charts/chartN.xml parts anchored in the sheet's drawing, so Excel (and LibreOffice, Numbers)
 * show them; native charts in opened files are read into Cellar's chart model. This file is the
 * package side of it; the chart parts themselves: chartWrite.ts, chartRead.ts, chartexXml.ts (types
 * of Excel 2016), chartMerge.ts (edits written back into the part of an opened file).
 *
 * Cellar's sidecar stays the source of truth for Cellar-only styling: each written chart records its
 * drawing name and a fingerprint of the chart XML. Unedited charts come back exactly from the
 * sidecar (with the native anchor); charts edited in Excel use the parsed native definition plus
 * the Cellar-only fields; charts added in Excel are parsed; charts deleted in Excel stay deleted.
 * Pure TS (no DOM, no Node) apart from the JSZip instance passed in.
 */
import type JSZip from 'jszip'
import type { ChartDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { CHARTEX } from '../charts/defaults'
import { readClassicChart, type ReadChart } from './chartRead'
import { CHART_COLORS_XML, CHART_STYLE_XML, CT_CHART_COLORS, CT_CHART_STYLE, REL_CHART_COLORS, REL_CHART_STYLE } from './chartStyleXml'
import { classicChartXml, NS_A, NS_C, NS_R } from './chartWrite'
import { chartexXml, CT_CHARTEX, isGeneratedChartex, NS_CX, NS_CX2, NS_CX4, readChartex, REL_CHARTEX } from './chartexXml'
import { mapChartRefs } from '../charts/refs'
import { chartSheetXml, CT_CHARTSHEET, readChartSheet, type ChartSheetProps } from './chartSheetXml'
import { elements, escapeXml, unescapeXml } from './ooxml'
import { child, findAll, local, parseXml, path, type XNode } from './xmlTree'

const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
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
// export
// ---------------------------------------------------------------------------

/** The part of a chart, in the format its type needs. */
export const chartSpaceXml = (wb: Workbook, sheetId: string, def: ChartDef): string => (CHARTEX.has(def.type) ? chartexXml(wb, sheetId, def) : classicChartXml(wb, sheetId, def))

/** How a chart part is stored in the package. */
const chartPartKind = (def: Pick<ChartDef, 'type'>): { name: 'chart' | 'chartEx'; type: string; rel: string } =>
  CHARTEX.has(def.type) ? { name: 'chartEx', type: CT_CHARTEX, rel: REL_CHARTEX } : { name: 'chart', type: CT_CHART, rel: REL_CHART }

/** Whether a chart part was written by chartSpaceXml (nothing in it is unknown to the model). */
export const isGeneratedChart = (xml: string): boolean =>
  xml.includes(`<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:roundedCorners val="`) || isGeneratedChartex(xml)

export interface NewPart { name: string; data: string; type: string }

/** The parts of chart number `n` of the package: the chart itself and what has to stand beside it. */
export function chartParts(wb: Workbook, sheetId: string, def: ChartDef, n: number): { target: string; rel: string; xml: string; parts: NewPart[] } {
  const kind = chartPartKind(def), file = `${kind.name}${n}.xml`, xml = chartSpaceXml(wb, sheetId, def)
  const parts: NewPart[] = [{ name: `xl/charts/${file}`, data: xml, type: kind.type }]
  if (kind.name === 'chartEx') parts.push(
    { name: `xl/charts/chartExStyle${n}.xml`, data: CHART_STYLE_XML, type: CT_CHART_STYLE },
    { name: `xl/charts/chartExColors${n}.xml`, data: CHART_COLORS_XML, type: CT_CHART_COLORS },
    { name: `xl/charts/_rels/${file}.rels`, data: relsAdd(undefined, [{ id: 'rId1', type: REL_CHART_STYLE, target: `chartExStyle${n}.xml` }, { id: 'rId2', type: REL_CHART_COLORS, target: `chartExColors${n}.xml` }]), type: '' }
  )
  return { target: `../charts/${file}`, rel: kind.rel, xml, parts }
}

/** The anchor of a chart: where its corners are. */
const cornersXml = (a: ChartDef['anchor']): string => (['from', 'to'] as const).map((tag) => `<xdr:${tag}><xdr:col>${a[tag].col}</xdr:col><xdr:colOff>${Math.round((a[tag].dx ?? 0) * EMU_PER_PX)}</xdr:colOff><xdr:row>${a[tag].row}</xdr:row><xdr:rowOff>${Math.round((a[tag].dy ?? 0) * EMU_PER_PX)}</xdr:rowOff></xdr:${tag}>`).join('')

/** The graphic frame holding a chart. */
export function chartFrameXml(def: ChartDef, frameId: number, name: string, relId: string): string {
  const alt = `${def.alt ? ` descr="${escapeXml(def.alt)}"` : ''}${def.altTitle ? ` title="${escapeXml(def.altTitle)}"` : ''}`, props = `<xdr:cNvPr id="${frameId}" name="${escapeXml(name)}"${alt}/>`
  const frame = (uri: string, chart: string) => `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${props}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${uri}">${chart}</a:graphicData></a:graphic></xdr:graphicFrame>`
  if (!CHARTEX.has(def.type)) return frame(NS_C, `<c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${relId}"/>`)
  // Programs without these types show the text instead, as with files of Excel itself.
  const cx = def.type === 'funnel' ? 'cx2' : def.type === 'map' ? 'cx4' : 'cx1', ns = cx === 'cx2' ? NS_CX2 : cx === 'cx4' ? NS_CX4 : 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'
  return `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:${cx}="${ns}" Requires="${cx}">${frame(NS_CX, `<cx:chart xmlns:cx="${NS_CX}" xmlns:r="${NS_R}" r:id="${relId}"/>`)}</mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>This chart isn't available in your version of Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`
}

/** xdr:twoCellAnchor holding a chart. */
export const chartAnchorXml = (def: ChartDef, frameId: number, name: string, relId: string): string =>
  `<xdr:twoCellAnchor>${cornersXml(def.anchor)}${chartFrameXml(def, frameId, name, relId)}<xdr:clientData/></xdr:twoCellAnchor>`

/** The drawing of a chart sheet: one chart filling the page. */
export const chartSheetDrawing = (def: ChartDef, name: string, relId: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="8677275" cy="6286500"/>${chartFrameXml(def, 2, name, relId).replace(/<xdr:cNvGraphicFramePr\/>/, '<xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr>')}<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`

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
  const parts: [string, string][] = []
  // Existing anchors (ExcelJS pictures, in p.images order).
  const body = /<xdr:wsDr\b[^>]*>([\s\S]*)<\/xdr:wsDr>/.exec(drawingXml)?.[1] ?? ''
  const existing = [...body.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/xdr:\1>/g)].map((m) => m[0])
  existing.forEach((a, i) => anchors.push({ z: imageZ[i] ?? i, order: anchors.length, xml: a }))
  charts.forEach((def, i) => {
    const n = ++counter.chart, made = chartParts(wb, sheetId, def, n)
    for (const p of made.parts) { zip.file(p.name, p.data); if (p.type) parts.push([p.name, p.type]) }
    const relId = `rIdCellarChart${n}`
    relEntries.push({ id: relId, type: made.rel, target: made.target })
    const nativeName = `Chart ${n}`
    anchors.push({ z: def.z ?? existing.length + i, order: anchors.length, xml: chartAnchorXml(def, 1000 + n, nativeName, relId) })
    written.push({ id: def.id, nativeName, nativeHash: chartFingerprint(made.xml) })
  })
  for (const [part, type] of parts) await addContentType(zip, '/' + part, type)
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

/** The parts of a chart sheet made here, relationships included. */
export function newChartSheet(wb: Workbook, sheet: Sheet, target: string, n: number, drawing: string, selected: readonly boolean[]): NewPart[] {
  const def = sheet.props.charts[0], made = chartParts(wb, sheet.id, def, n)
  return [
    ...made.parts,
    { name: drawing, data: chartSheetDrawing(def, 'Chart 1', 'rId1'), type: CT_DRAWING },
    { name: relsPathOf(drawing), data: relsAdd(undefined, [{ id: 'rId1', type: made.rel, target: made.target }]), type: '' },
    { name: target, data: chartSheetXml(sheet.props, 'rId1', selected), type: CT_CHARTSHEET },
    { name: relsPathOf(target), data: relsAdd(undefined, [{ id: 'rId1', type: REL_DRAWING, target: `../drawings/${drawing.split('/').pop()}` }]), type: '' }
  ]
}

// ---------------------------------------------------------------------------
// import
// ---------------------------------------------------------------------------

export interface NativeChart {
  def: Omit<ChartDef, 'id'>
  nativeName: string
  nativeHash: string
  /** Where it was read: relationship id in the drawing, chart part. */
  rel: string
  part: string
  /** The PivotTable it belongs to; linked once the PivotTables are read. */
  pivot?: ReadChart['pivot']
}

/** Parse a chart part into a Cellar chart definition (anchor filled in by the caller). */
export function chartFromXml(xml: string): Omit<ChartDef, 'id' | 'anchor'> | null {
  return readChart(xml)?.def ?? null
}
function readChart(xml: string): Pick<ReadChart, 'def' | 'pivot'> | null {
  if (xml.includes(NS_CX) && /<(?:[\w.-]+:)?chartSpace\b[^>]*2014\/chartex/.test(xml)) { const def = readChartex(xml); return def && { def } }
  return readClassicChart(xml)
}

/** Native charts of a sheet (via its drawing), in drawing order. Damaged parts are skipped. */
export async function readSheetCharts(zip: JSZip, sheetPath: string): Promise<NativeChart[]> {
  const rels = await zip.file(relsPathOf(sheetPath))?.async('string')
  const drawingTarget = rels && /<Relationship\b[^>]*Type="[^"]*\/drawing"[^>]*Target="([^"]+)"|<Relationship\b[^>]*Target="([^"]+)"[^>]*Type="[^"]*\/drawing"/.exec(rels)
  if (!drawingTarget) return []
  const drawingPath = resolvePart(sheetPath, drawingTarget[1] ?? drawingTarget[2])
  const drawingXml = await zip.file(drawingPath)?.async('string')
  if (!drawingXml || !/drawingml\/2006\/chart|2014\/chartex/.test(drawingXml)) return []
  const drels = (await zip.file(relsPathOf(drawingPath))?.async('string')) ?? ''
  const targets = new Map([...drels.matchAll(/<Relationship\b([^>]*)\/?>/g)].map((m) => [/\bId="([^"]+)"/.exec(m[1])?.[1], /\bTarget="([^"]+)"/.exec(m[1])?.[1]]))
  const out: NativeChart[] = []
  let root: XNode
  try {
    root = parseXml(drawingXml)
  } catch {
    return []
  }
  // Newer charts stand in an alternate for programs that do not know them.
  const choice = (n: XNode): XNode => (local(n.name) === 'AlternateContent' ? child(n, 'Choice') ?? n : n)
  const framesIn = (n: XNode): XNode[] => n.children.flatMap((c) => {
    const o = local(c.name) === 'AlternateContent' ? choice(c).children[0] : c
    return !o ? [] : local(o.name) === 'graphicFrame' ? [o] : local(o.name) === 'grpSp' ? framesIn(o) : []
  })
  const frames = root.children.flatMap((outer) => {
    const anchor = local(outer.name) === 'AlternateContent' ? choice(outer).children[0] ?? outer : outer
    const kind = local(anchor.name)
    return kind === 'twoCellAnchor' || kind === 'oneCellAnchor' || kind === 'absoluteAnchor' ? framesIn(anchor).map((frame) => ({ anchor, kind, frame })) : []
  })
  for (const { anchor, kind, frame } of frames) {
    const chartEl = findAll(frame, 'chart').find((c) => Object.keys(c.attrs).some((a) => local(a) === 'id'))
    if (!chartEl) continue
    const rid = Object.entries(chartEl.attrs).find(([a]) => local(a) === 'id')![1]
    const target = targets.get(rid)
    if (!target) continue
    const part = resolvePart(drawingPath, target)
    const xml = await zip.file(part)?.async('string')
    if (!xml) continue
    let parsed: ReturnType<typeof readChart>
    try {
      parsed = readChart(xml)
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
    if (kind === 'absoluteAnchor') {
      const ext = child(anchor, 'ext'), pos = child(anchor, 'pos'), px = (v: string | undefined) => Number(v ?? 0) / EMU_PER_PX
      from.dx = px(pos?.attrs.x); from.dy = px(pos?.attrs.y)
      to = { row: 0, col: 0, dx: from.dx + px(ext?.attrs.cx), dy: from.dy + px(ext?.attrs.cy) }
    }
    const props = path(frame, 'nvGraphicFramePr', 'cNvPr')?.attrs ?? {}
    out.push({ def: { ...parsed.def, ...(props.descr ? { alt: props.descr } : {}), ...(props.title ? { altTitle: props.title } : {}), anchor: { from, to } }, nativeName: props.name ?? '', nativeHash: chartFingerprint(xml), rel: rid, part, ...(parsed.pivot ? { pivot: parsed.pivot } : {}) })
  }
  return out
}

export interface NativeChartSheet { name: string; state?: string; chart: NativeChart; props: ChartSheetProps }

/** Chart sheets whose chart the model can hold; the others stay in the file as they are. */
export async function readChartSheets(zip: JSZip, workbookXml: string, wb: Workbook): Promise<NativeChartSheet[]> {
  if (!zip.file(/^xl\/chartsheets\//i).length) return []
  const rels = elements((await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? '', 'Relationship')
  const out: NativeChartSheet[] = []
  for (const s of elements(workbookXml, 'sheet')) {
    const rel = rels.find((r) => r.attrs.Id === s.attrs['r:id'])
    if (!rel || !/\/chartsheet$/.test(rel.attrs.Type ?? '')) continue
    const part = resolvePart('xl/workbook.xml', rel.attrs.Target), xml = await zip.file(part)?.async('string')
    const charts = xml ? await readSheetCharts(zip, part) : []
    // Anything drawn next to the chart would have no place in the model.
    if (charts.length !== 1) continue
    out.push({ name: unescapeXml(s.attrs.name), state: s.attrs.state, chart: charts[0], props: readChartSheet(xml!) })
  }
  return out
}

/** Replace the hidden names newer charts use for their cells by the cells. */
export function mapNativeNames(n: NativeChart, names: ReadonlyMap<string, string>): void {
  n.def = mapChartRefs({ ...n.def, id: '' }, (ref) => names.get(ref.replace(/^=/, '').toLowerCase()) ?? ref)
  n.def.series = n.def.series.map((s) => ({ ...s, name: names.get(s.name?.toLowerCase() ?? '') ?? s.name }))
  delete (n.def as { id?: string }).id
}

/** Cellar-only chart fields kept from the sidecar when a chart was edited in Excel. */
const CELLAR_ONLY: (keyof ChartDef)[] = ['palette', 'z']

/**
 * Combine native charts with sidecar charts (which carry nativeName/nativeHash when Cellar wrote
 * them natively). Sidecar charts written before native export (no nativeName) are kept as-is.
 */
export function mergeCharts(native: NativeChart[], sidecar: (ChartDef & { nativeName?: string; nativeHash?: string })[], newId: () => string): ChartDef[] {
  const legacy = sidecar.filter((c) => !c.nativeName)
  const named = sidecar.filter((c) => c.nativeName)
  const out: ChartDef[] = legacy.map(strip)
  for (const n of native) {
    // Names are free to choose, so several charts may have the same one.
    const at = Math.max(named.findIndex((c) => c.nativeName === n.nativeName && c.nativeHash === n.nativeHash), -1), i = at < 0 ? named.findIndex((c) => c.nativeName === n.nativeName) : at
    const s = i < 0 ? undefined : named.splice(i, 1)[0]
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

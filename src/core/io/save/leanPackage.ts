/**
 * Lean xlsx package writer: every part written by hand — no ExcelJS on the save path. Cell data
 * is always written by the io-host from encoded blocks (every worksheet is a host sheet).
 *
 * Native OOXML follows the schema (element order of CT_Worksheet, Excel semantics). The Cellar
 * sidecar (veryHidden `_Cellar_Metadata` sheet) is written exactly as the classic exporter writes
 * it, with signatures computed over THIS writer's parts, so a Cellar-to-Cellar reopen restores the
 * model exactly and an Excel edit of a feature makes its native XML authoritative.
 *
 * Existing builders are reused: chartsXml.writeSheetCharts (DrawingML charts into the sheet's
 * drawing), sparklinesXml.writeSparklinesXml, printXml.{printAreaNames, spliceBreaks,
 * spliceHeaderFooterFlags, excelPageSetup}. A JSZip instance serves only as the in-memory part map
 * those builders operate on (nothing is compressed here; the io-host zips).
 *
 * Content of an opened file that the model does not hold (Workbook.preserved) is merged in by
 * preserve/save.ts, before the signatures are taken.
 */
import JSZip from 'jszip'
import { scenariosXml } from '../scenariosXml'
import { calcModeToFile } from '../../model/dataTable'
import type { Workbook } from '../../model/workbook'
import type { Sheet } from '../../model/sheet'
import type { CellStyle, ConditionalFormat, ConditionalFormatRule, ImageDef, SheetProps } from '../../model/types'
import { isError } from '../../model/types'
import { colToLetters, formatAddress, formatRange, keyToAddress, parseAddress } from '../../model/address'
import { advancedFilterNames } from '../advancedFilterXml'
import { autoFilterXml, ignoredErrorsXml, outlinePrXml, outlineToFile, sortStateXml, tableXml, watchesXml } from '../tableXml'
import { toFileFormula } from '../../engine/fileformat'
import { BUILTIN_FORMATS } from '../../format'
import { escapeXml } from '../ooxml'
import { encodeXString, splitString } from '../strings'
import { applyFinal, sheetProtectionXml, withBookProtection } from '../protectionXml'
import { digitPixels, pixelsToChars } from '../colWidths'
import { META_MARKER, cloneJson, fingerprint, listSourceToFile, nativeExtrasOf, ruleFormulaToFile, ruleToExcel, sidecarProps, signatures, type HostSheet, type SidecarMetadata, type XlsxPart } from '../xlsx'
import { outlineRowSignature, type NativeRow } from '../sheetWriter'
import { newChartSheet, writeSheetCharts } from '../chartsXml'
import { REL_CHARTSHEET } from '../chartSheetXml'
import { writeSparklinesXml } from '../sparklinesXml'
import { excelPageSetup, printAreaNames, spliceBreaks, spliceHeaderFooterFlags } from '../printXml'
import { themeToXml } from '../themeXml'
import { splitForFile } from '../viewXml'
import { colorAttrs } from '../colorXml'
import { HEAD, MAIN, richTexts, runsXml, StyleSheetWriter } from './styleXml'
import { MERGED_SHEET_ELEMENTS } from '../preserve/claims'
import type { PreservedLoss } from '../preserve/types'
import type { OutPart } from '../preserve/parts'
import { plainDrawing } from '../shapes/plain'
import { isThread } from '../../comments'
import { sheetAxes, type Axes } from '../../shapes/place'
import { LINK_REL, linkPart } from '../linksXml'
import { writeQueries, type QueryPackage } from '../queriesXml'
import { richPackage, type RichPackage } from '../richValuesXml'
import { textPrint } from '../../model/richText'
import { noteAnchor, NOTE_RPR, Persons, REL_PERSON, REL_THREADED, sidecarNotes, threadNote, threadsXml, TYPE_PERSON, TYPE_THREADED } from '../commentsXml'
import { BAG_PART, BAG_REL, BAG_TYPE, BAG_XML } from '../featureBag'
import type { FileFormat, SheetKeeper } from '../preserve/save'
import { findTable } from '../../model/tables'
import { sliceKids } from '../preserve/xml'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const DEFAULT_PAGE = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup orientation="portrait" horizontalDpi="4294967295" verticalDpi="4294967295" scale="100" fitToWidth="1" fitToHeight="1"/>'

type Json = any

/** Why this workbook needs the classic (ExcelJS skeleton) exporter, or null. Every feature is covered now. */
export function leanUnsupported(_wb: Workbook): string | null {
  return null
}

/** styles.xml for every interned style plus the CF dxfs (see StyleSheetWriter). */
export const stylesXml = (wb: Workbook, dxfStyles: CellStyle[] = []): string => new StyleSheetWriter(wb).xml(dxfStyles)

/** Row attributes the skeleton writes for rows with a height / hidden flag / style / outline (1-based). */
function nativeRows(sheet: Sheet, p: Sheet['props'], xf: (id: number) => number): Map<number, NativeRow> {
  const rows = new Map<number, NativeRow>()
  const outline = outlineToFile(sheet).rows
  const all = new Set<number>([...sheet.rowHeights.keys(), ...sheet.hiddenRows, ...sheet.rowStyles.keys(), ...outline.levels.keys(), ...outline.marked])
  for (const r of [...all].sort((a, b) => a - b)) {
    let attrs = ''
    const style = sheet.rowStyles.get(r)
    if (style) attrs += ` s="${xf(style)}" customFormat="1"`
    // Like the classic writer: hidden/styled/outlined rows without their own height get the default.
    const h = sheet.rowHeights.get(r) ?? p.defaultRowHeight
    attrs += ` ht="${h * 3 / 4}" customHeight="1"`
    if (sheet.hiddenRows.has(r)) attrs += ' hidden="1"'
    const lvl = outline.levels.get(r)
    const nr: NativeRow = { attrs }
    if (lvl) { nr.attrs += ` outlineLevel="${lvl}"`; nr.outlineLevel = String(lvl) }
    if (outline.marked.has(r)) { nr.attrs += ' collapsed="1"'; nr.collapsed = '1' }
    rows.set(r + 1, nr)
  }
  return rows
}

function sheetHead(sheet: Sheet, index: number, digit: number, xf: (id: number) => number = (id) => id): string {
  const p = sheet.props
  let views = `<sheetView workbookViewId="0"${index === 0 ? ' tabSelected="1"' : ''} zoomScale="${Math.round(p.zoom * 100)}"${p.showGridlines === false ? ' showGridLines="0"' : ''}${p.showHeaders === false ? ' showRowColHeaders="0"' : ''}${p.rightToLeft ? ' rightToLeft="1"' : ''}`
  if (p.freeze && (p.freeze.rows || p.freeze.cols)) {
    const { rows, cols } = p.freeze
    const pane = rows && cols ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight'
    views += `><pane${cols ? ` xSplit="${cols}"` : ''}${rows ? ` ySplit="${rows}"` : ''} topLeftCell="${formatAddress({ row: rows, col: cols })}" activePane="${pane}" state="frozen"/><selection pane="${pane}"/></sheetView>`
  } else if (p.split) {
    const { xSplit, ySplit, topLeftCell } = splitForFile(p.split), pane = xSplit && ySplit ? 'bottomRight' : ySplit ? 'bottomLeft' : 'topRight'
    views += `><pane${xSplit ? ` xSplit="${xSplit}"` : ''}${ySplit ? ` ySplit="${ySplit}"` : ''} topLeftCell="${topLeftCell}" activePane="${pane}"/><selection pane="${pane}"/></sheetView>`
  } else views += '/>'
  const { rows: rowOutline, cols: outline } = outlineToFile(sheet)
  const rowMax = rowOutline.max
  const cols = new Set<number>([...sheet.colWidths.keys(), ...sheet.hiddenCols, ...sheet.colStyles.keys(), ...outline.levels.keys(), ...outline.marked])
  const colXml = [...cols].sort((a, b) => a - b).map(c => {
    const w = sheet.colWidths.get(c)
    const style = sheet.colStyles.get(c)
    const lvl = outline.levels.get(c)
    return `<col min="${c + 1}" max="${c + 1}"${w !== undefined ? ` width="${pixelsToChars(w, digit)}" customWidth="1"` : ` width="${pixelsToChars(p.defaultColWidth, digit)}"`}${style ? ` style="${xf(style)}"` : ''}${sheet.hiddenCols.has(c) ? ' hidden="1"' : ''}${lvl ? ` outlineLevel="${lvl}"` : ''}${outline.marked.has(c) ? ' collapsed="1"' : ''}/>`
  }).join('')
  const fit = p.print && (p.print.fitToWidth !== undefined || p.print.fitToHeight !== undefined)
  const pr = (p.tabColor ? `<tabColor ${colorAttrs(p.tabColor)}/>` : '') + outlinePrXml(p) + (fit ? '<pageSetUpPr fitToPage="1"/>' : '')
  return `${HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${REL}">${pr || p.advancedFilter ? `<sheetPr${p.advancedFilter ? ' filterMode="1"' : ''}>${pr}</sheetPr>` : ''}<dimension ref="A1"/><sheetViews>${views}</sheetViews><sheetFormatPr defaultRowHeight="${p.defaultRowHeight * 3 / 4}" defaultColWidth="${pixelsToChars(p.defaultColWidth, digit)}"${rowMax ? ` outlineLevelRow="${rowMax}"` : ''}${outline.max ? ` outlineLevelCol="${outline.max}"` : ''}/>${colXml ? `<cols>${colXml}</cols>` : ''}`
}

/** <cfRule> for one model rule (formulas and transforms from the classic ruleToExcel). */
function cfRuleXml(rule: ConditionalFormatRule, ref: string, priority: number, stopIfTrue: boolean, dxf: (s: CellStyle) => number): string {
  const r: Json = ruleToExcel(rule, ref)
  const stop = stopIfTrue ? ' stopIfTrue="1"' : ''
  const dx = r.style ? ` dxfId="${dxf(rule.type !== 'colorScale' && rule.type !== 'dataBar' && rule.type !== 'iconSet' ? (rule as { style: CellStyle }).style : {})}"` : ''
  const formulas = (fs: unknown[] | undefined) => (fs ?? []).map(f => `<formula>${escapeXml(f)}</formula>`).join('')
  const cfvo = (v: Json) => `<cfvo type="${v.type}"${v.value !== undefined ? ` val="${v.value}"` : ''}/>`
  switch (r.type) {
    case 'cellIs': return `<cfRule type="cellIs"${dx} priority="${priority}"${stop} operator="${r.operator}">${formulas(r.formulae)}</cfRule>`
    case 'expression': return `<cfRule type="expression"${dx} priority="${priority}"${stop}>${formulas(r.formulae)}</cfRule>`
    case 'top10': return `<cfRule type="top10"${dx} priority="${priority}"${stop} rank="${r.rank ?? 10}"${r.percent ? ' percent="1"' : ''}${r.bottom ? ' bottom="1"' : ''}/>`
    case 'aboveAverage': return `<cfRule type="aboveAverage"${dx} priority="${priority}"${stop}${r.aboveAverage === false ? ' aboveAverage="0"' : ''}/>`
    case 'colorScale': return `<cfRule type="colorScale" priority="${priority}"${stop}><colorScale>${r.cfvo.map(cfvo).join('')}${(rule as { colors: string[] }).colors.map((c) => `<color ${colorAttrs(c)}/>`).join('')}</colorScale></cfRule>`
    case 'dataBar': return `<cfRule type="dataBar" priority="${priority}"${stop}><dataBar>${r.cfvo.map(cfvo).join('')}<color ${colorAttrs((rule as { color: string }).color)}/></dataBar></cfRule>`
    case 'iconSet': return `<cfRule type="iconSet" priority="${priority}"${stop}><iconSet iconSet="${escapeXml(r.iconSet)}"${r.reverse ? ' reverse="1"' : ''}${r.showValue === false ? ' showValue="0"' : ''}>${r.cfvo.map(cfvo).join('')}</iconSet></cfRule>`
    default: return ''
  }
}

/** <conditionalFormatting> as this writer makes it ('' when no rule can be written). */
export function cfBlockXml(cf: ConditionalFormat, dxf: (s: CellStyle) => number): string {
  if (!cf.ranges.length) return ''
  const ref = formatRange(cf.ranges[0])
  const rules = cf.rules.map((r, k) => cfRuleXml(r, ref, cf.priority + k, !!cf.stopIfTrue, dxf)).join('')
  return rules ? `<conditionalFormatting sqref="${cf.ranges.map(formatRange).join(' ')}">${rules}</conditionalFormatting>` : ''
}

/** The elements the model holds only in part (see preserve/claims.ts), as this writer makes them. */
export function mergedElements(sheet: Sheet, defaultFont: Workbook['props']['defaultFont']): Record<string, string> {
  const p = sheet.props
  const xml = spliceHeaderFooterFlags(sheetHead(sheet, 1, digitPixels(defaultFont)) + (p.autoFilter ? autoFilterXml(p.autoFilter, () => 0) : '') + printXml(sheet) + '</worksheet>', p.print)
  return Object.fromEntries(sliceKids(xml).kids.filter((k) => MERGED_SHEET_ELEMENTS.has(k.tag)).map((k) => [k.tag, k.xml]))
}

function dataValidationsXml(sheet: Sheet): string {
  const items: string[] = []
  // One element per rule; several ranges share it through a space-separated sqref.
  for (const dv of sheet.props.dataValidations) {
    if (!dv.ranges.length) continue
    const formulas = dv.formulas.map(f => dv.type === 'list' ? listSourceToFile(f.trim().startsWith('=') ? ruleFormulaToFile(f.trim()) : f) : /^-?\d+(\.\d+)?$/.test(f) ? f : ruleFormulaToFile(f))
    let a = dv.type === 'any' ? '' : ` type="${dv.type}"`
    if (dv.operator && dv.type !== 'list' && dv.type !== 'custom' && dv.type !== 'any') a += ` operator="${dv.operator}"`
    if (dv.allowBlank) a += ' allowBlank="1"'
    // OOXML showDropDown="1" HIDES the in-cell arrow.
    if (dv.showDropdown !== undefined) a += ` showDropDown="${dv.showDropdown ? 0 : 1}"`
    if (dv.prompt) a += ` showInputMessage="1"${dv.promptTitle ? ` promptTitle="${escapeXml(dv.promptTitle)}"` : ''} prompt="${escapeXml(dv.prompt)}"`
    if (dv.showErrorAlert !== false) a += ' showErrorMessage="1"' // also without a text of its own: Excel has a standard one
    a += `${dv.errorStyle ? ` errorStyle="${dv.errorStyle}"` : ''}${dv.errorTitle ? ` errorTitle="${escapeXml(dv.errorTitle)}"` : ''}${dv.errorMessage ? ` error="${escapeXml(dv.errorMessage)}"` : ''}`
    a += ` sqref="${dv.ranges.map(formatRange).join(' ')}"`
    items.push(`<dataValidation${a}>${formulas.map((f, i) => `<formula${i + 1}>${escapeXml(f)}</formula${i + 1}>`).join('')}</dataValidation>`)
  }
  return items.length ? `<dataValidations count="${items.length}">${items.join('')}</dataValidations>` : ''
}

function printXml(sheet: Sheet): string {
  const q = sheet.props.print
  if (!q) return DEFAULT_PAGE
  const ps = excelPageSetup(q, {})
  const opts = `${q.gridlines ? ' gridLines="1"' : ''}${q.headings ? ' headings="1"' : ''}${q.centerHorizontally ? ' horizontalCentered="1"' : ''}${q.centerVertically ? ' verticalCentered="1"' : ''}`
  const m = q.margins
  let setup = ''
  if (ps.paperSize !== undefined) setup += ` paperSize="${ps.paperSize}"`
  if (ps.scale !== undefined && !ps.fitToPage) setup += ` scale="${ps.scale}"`
  if (q.firstPageNumber !== undefined) setup += ` firstPageNumber="${q.firstPageNumber}"`
  if (ps.fitToPage) setup += ` fitToWidth="${ps.fitToWidth}" fitToHeight="${ps.fitToHeight}"`
  if (q.pageOrder === 'overThenDown') setup += ' pageOrder="overThenDown"'
  if (q.orientation) setup += ` orientation="${q.orientation}"`
  if (q.blackAndWhite) setup += ' blackAndWhite="1"'
  if (q.firstPageNumber !== undefined) setup += ' useFirstPageNumber="1"'
  setup += ' horizontalDpi="4294967295" verticalDpi="4294967295"'
  const hf = ([['oddHeader', q.header], ['oddFooter', q.footer], ['evenHeader', q.evenHeader], ['evenFooter', q.evenFooter], ['firstHeader', q.firstHeader], ['firstFooter', q.firstFooter]] as const).filter(([, v]) => v).map(([t, v]) => `<${t}>${escapeXml(v)}</${t}>`).join('')
  const hfAttrs = `${q.differentOddEven ? ' differentOddEven="1"' : ''}${q.differentFirst ? ' differentFirst="1"' : ''}`
  return `${opts ? `<printOptions${opts}/>` : ''}${m ? `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>` : ''}<pageSetup${setup}/>${hf || hfAttrs ? `<headerFooter${hfAttrs}>${hf}</headerFooter>` : ''}`
}

function printTitlesName(sheet: Sheet, index: number): string {
  const q = sheet.props.print
  if (!q?.printTitlesRows && !q?.printTitlesCols) return ''
  const name = `'${sheet.name.replace(/'/g, "''")}'`
  const parts: string[] = []
  if (q.printTitlesCols) parts.push(`${name}!$${colToLetters(q.printTitlesCols[0])}:$${colToLetters(q.printTitlesCols[1])}`)
  if (q.printTitlesRows) parts.push(`${name}!$${q.printTitlesRows[0] + 1}:$${q.printTitlesRows[1] + 1}`)
  return `<definedName name="_xlnm.Print_Titles" localSheetId="${index}">${escapeXml(parts.join(','))}</definedName>`
}

function commentsXml(wb: Workbook, sheet: Sheet, keep?: SheetKeeper): string {
  const authors: string[] = []
  const authorId = (a: string) => { let i = authors.indexOf(a); if (i < 0) { i = authors.length; authors.push(a) } return i }
  let threads = false
  const list = [...sheet.comments].sort((a, b) => a[0] - b[0]).map(([key, note]) => {
    const ref = formatAddress(keyToAddress(key))
    if (isThread(note)) {
      threads = true
      return `<comment ref="${ref}" authorId="${authorId(`tc=${note.id}`)}" shapeId="0" xr:uid="${escapeXml(note.id)}"><text><t xml:space="preserve">${escapeXml(encodeXString(threadNote(note)))}</t></text></comment>`
    }
    const t = note.text
    const preserve = /^\s|\s$|\n/.test(t) ? ' xml:space="preserve"' : ''
    const text = keep?.noteText(key) ?? (note.rich?.of === textPrint(t) ? `<text>${runsXml(wb, t, note.rich.runs)}</text>` : `<text><r>${NOTE_RPR}<t${preserve}>${escapeXml(encodeXString(t))}</t></r></text>`)
    return `<comment ref="${ref}" authorId="${authorId(note.author ?? 'Mythra Ledger')}">${text}</comment>`
  })
  const root = threads ? ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"' : ''
  return `${HEAD}<comments xmlns="${MAIN}"${root}><authors>${authors.map(a => `<author>${escapeXml(encodeXString(a))}</author>`).join('')}</authors><commentList>${list.join('')}</commentList></comments>`
}

const VML_ROOT = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'

function vmlXml(sheet: Sheet, idmap: number, keep?: SheetKeeper, other?: { root: string; shapes: string; idmaps: number[] }): string {
  let axes: Axes | undefined
  const axesNow = () => (axes ??= sheetAxes(sheet))
  const shapes = [...sheet.comments].sort((a, b) => a[0] - b[0]).map(([key, note], i) => {
    const { row, col } = keyToAddress(key)
    const kept = isThread(note) ? undefined : keep?.noteShape(key, `_x0000_s${idmap * 1024 + 1 + i}`, axesNow)
    if (kept) return kept
    return `<v:shape id="_x0000_s${idmap * 1024 + 1 + i}" type="#_x0000_t202" style="position:absolute; margin-left:105.3pt;margin-top:10.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:${note.visible ? 'visible' : 'hidden'}" fillcolor="${note.fill ?? 'infoBackground [80]'}" strokecolor="none [81]" o:insetmode="auto"><v:fill color2="infoBackground [80]"/><v:shadow color="none [81]" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto" inset="1.3mm,1.3mm,2.5mm,2.5mm"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${noteAnchor(note, row, col, axesNow)}</x:Anchor><x:Locked>True</x:Locked><x:AutoFill>False</x:AutoFill><x:LockText>True</x:LockText><x:Row>${row}</x:Row><x:Column>${col}</x:Column>${note.visible ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`
  })
  const noteType = '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
  const ids = [...(other?.idmaps ?? []), ...(shapes.length || !other ? [idmap] : [])].join(',')
  return `${other?.root ?? VML_ROOT}<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${ids}"/></o:shapelayout>${other?.shapes ?? ''}${(shapes.length || !other) && !other?.shapes.includes('id="_x0000_t202"') ? noteType : ''}${shapes.join('')}</xml>`
}

function base64Bytes(b64: string): Uint8Array {
  const bin = atob(b64)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}

export function pictureAnchor(image: SheetProps['images'][number], n: number, relId: string): string {
  const pt = (a: typeof image.anchor.from, tag: string) => `<xdr:${tag}><xdr:col>${a.col}</xdr:col><xdr:colOff>${Math.round((a.dx ?? 0) * 9525)}</xdr:colOff><xdr:row>${a.row}</xdr:row><xdr:rowOff>${Math.round((a.dy ?? 0) * 9525)}</xdr:rowOff></xdr:${tag}>`
  return `<xdr:twoCellAnchor${image.anchor.ext ? ' editAs="oneCell"' : ''}>${pt(image.anchor.from, 'from')}${pt(image.anchor.to, 'to')}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="${escapeXml(image.name ?? `Picture ${n}`)}"${image.alt ? ` descr="${escapeXml(image.alt)}"` : ''}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${REL}" r:embed="${relId}" cstate="print"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`
}

const relsXml = (rels: { id: string; type: string; target: string; external?: boolean }[]) =>
  `${HEAD}<Relationships xmlns="${PKG_REL}">${rels.map(r => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escapeXml(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`

/** xl/metadata.xml: dynamic arrays (`cm="1"`) and pictures in cells (`vm`). */
function metadataXml(dynamic: boolean, rich: RichPackage | null): string {
  const types = [...(dynamic ? ['<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'] : []), ...(rich ? [rich.metadata.type] : [])]
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="${MAIN}" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="${types.length}">${types.join('')}</metadataTypes>${dynamic ? '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' : ''}${rich?.metadata.future ?? ''}${dynamic ? '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>' : ''}${rich?.metadata.values(types.length) ?? ''}</metadata>`
}

/** Pictures a workbook file can hold as they are (others are turned into PNG when inserted). */
export const IMAGE_SRC = /^data:image\/(png|jpeg|jpg|gif|bmp);base64,/

export interface LeanOptions {
  /** File type to write. Default: .xlsm when the workbook has macros, otherwise .xlsx. */
  format?: FileFormat
  /** Only collect what cannot be written (preserve/losses.ts); the package itself is not usable. */
  losses?: PreservedLoss[]
}

const WORKBOOK_TYPE: Record<FileFormat, string> = { xlsx: `${CT}.sheet.main+xml`, xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml' }
const SIDECAR_REL = (i: number) => `rId${i + 4}`

/**
 * The package (all parts; worksheets' cell data comes from the io-host) + one host sheet per
 * worksheet. `dynamicFor` gives each sheet's dynamic-array anchors/ranges from the save snapshot.
 */
export async function exportLeanParts(wb: Workbook, dynamicFor: (sheetId: string) => { dynamic: Iterable<string>; ranges: Record<string, string>; pictures?: Iterable<string> }, opts: LeanOptions = {}): Promise<{ parts: XlsxPart[]; hostSheets: HostSheet[] }> {
  const format = opts.format ?? (wb.preserved?.macros ? 'xlsm' : 'xlsx')
  const zip = new JSZip() // in-memory part map for the shared builders (charts)
  const types: string[] = []
  const defaults = new Set<string>()
  const hostSheets: HostSheet[] = []
  const styleWriter = new StyleSheetWriter(wb, wb.preserved?.styles)
  const xfOf = (id: number) => styleWriter.xf(id)
  const xf: [number, number][] = wb.styles.all().map((_, id) => [id, xfOf(id)] as [number, number]).filter(([id]) => id)
  const rich = richTexts(wb)
  const dxfStyles: (CellStyle | string)[] = []
  const dxf = (s: CellStyle | string) => { dxfStyles.push(s); return dxfStyles.length - 1 }
  // XML merged with the file's own mixes two numberings of differential formats. Ours are negative
  // (-1 is format 0) until the merge has re-pointed the file's.
  const ownDxf = (s: CellStyle | string) => -1 - dxf(s)
  const settleDxfs = (xml: string) => xml.replace(/\bdxfId="-(\d+)"/g, (_m, i: string) => `dxfId="${Number(i) - 1}"`)
  // Loaded only for files that brought something along and for drawings with more than charts and
  // pictures: plain workbooks never pay for it.
  const keep = wb.preserved || !wb.sheets.every(s => plainDrawing(s.props)) ? new (await import('../preserve/save')).Keeper(wb, { format, dxf, losses: opts.losses ?? [], check: !!opts.losses }) : null
  await keep?.prepare()
  const pivots = wb.sheets.some(s => s.props.pivots?.length) ? await (await import('../pivot/save')).PivotBook.create(wb, { format: code => styleWriter.numFmt(code), keep, losses: opts.losses }) : null
  if (keep && (wb.props.slicers?.length || wb.preserved?.slicers)) keep.slicers = new (await import('../slicers/save')).SlicerBook(keep, pivots)
  const meta: SidecarMetadata = { widths: 1, props: sidecarProps(wb), names: wb.names.map(n => ({ ...n, scopeSheetId: n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name : undefined })), sheets: {} }
  // Pictures and charts own parts in the SAME drawing namespace. A separate range for charts
  // eventually collides with a later picture sheet (and silently overwrites its drawing/rels).
  const chartCounter = { chart: 0, drawing: 0 }
  const counters = { media: 0, comments: 0, table: 0 }
  const cellPictures = new Set<string>()
  const persons = new Persons(wb.preserved?.persons)
  const tableIds = new Set<number>()
  const tableParts = new Map<string, string>()
  const sheetState: { sheet: Sheet; path: string; head: string; tail: string; rows: Map<number, NativeRow>; dynamic: Set<string>; ranges: Record<string, string> }[] = []
  let hasDynamic = false
  const names = wb.names.map(n => `<definedName name="${escapeXml(n.name)}"${n.scopeSheetId ? ` localSheetId="${wb.sheetIndex(n.scopeSheetId)}"` : ''}${n.comment ? ` comment="${escapeXml(n.comment)}"` : ''}${n.hidden ? ' hidden="1"' : ''}${keep?.nameAttrs(n.name, n.scopeSheetId) ?? ''}>${escapeXml(toFileFormula(n.formula))}</definedName>`).join('')
  const titles = wb.sheets.map((s, i) => printTitlesName(s, i)).join('')
  const builtins = printAreaNames(titles, wb.sheets.map(s => ({ name: s.name, print: s.props.print })))
  /** Store a picture's bitmap; returns the relationship target. */
  const writeMedia = (im: Pick<ImageDef, 'src'>): string => {
    const ext = IMAGE_SRC.exec(im.src)![1].replace('jpg', 'jpeg')
    const media = `image${++counters.media}.${ext}`
    zip.file(`xl/media/${media}`, base64Bytes(im.src.slice(im.src.indexOf(',') + 1)))
    defaults.add(ext)
    return `../media/${media}`
  }

  /** Parts of chart sheets, by sheet. */
  const chartSheets = new Map<string, string>()
  for (const [i, sheet] of wb.sheets.entries()) {
    const p = sheet.props
    if (p.chartSheet && p.charts.length) {
      const target = `xl/chartsheets/sheet${chartSheets.size + 1}.xml`, own = () => ++chartCounter.chart, drawing = () => `xl/drawings/drawing${++chartCounter.drawing}.xml`
      chartSheets.set(sheet.id, keep ? await keep.chartSheet(sheet, target, own, drawing) : target)
      if (!keep) for (const c of newChartSheet(wb, sheet, target, own(), drawing())) {
        zip.file(c.name, c.data)
        if (c.type) types.push(`<Override PartName="/${c.name}" ContentType="${c.type}"/>`)
      }
      continue
    }
    const kept = keep?.sheet(sheet.id)
    const path = `xl/worksheets/sheet${i + 1}.xml`
    const rels: { id: string; type: string; target: string; external?: boolean }[] = []
    const original = nativeExtrasOf(sheet)
    const dynamic = new Set<string>(original?.dynamic ?? [])
    const ranges: Record<string, string> = { ...(original?.dynamicRanges ?? {}) }
    const d = dynamicFor(sheet.id)
    for (const a of d.dynamic) dynamic.add(a)
    Object.assign(ranges, d.ranges)
    for (const p of d.pictures ?? []) cellPictures.add(p)
    // Anchors from the save snapshot are dynamic by construction (the live sheet may have moved on).
    for (const _ of d.dynamic) { hasDynamic = true; break }
    for (const a of dynamic) { const at = parseAddress(a), c = at && sheet.getCell(at.row, at.col); if (c?.formula !== undefined && !c.arrayRange) hasDynamic = true }

    // ---- tail, in CT_Worksheet order ----
    let tail = sheetProtectionXml(p) + scenariosXml(p)
    if (p.autoFilter) tail += autoFilterXml(p.autoFilter, kept ? ownDxf : dxf)
    if (p.sortState) tail += sortStateXml(p.sortState, dxf)
    if (p.merges.length) tail += `<mergeCells count="${p.merges.length}">${p.merges.map(m => `<mergeCell ref="${formatRange(m)}"/>`).join('')}</mergeCells>`
    for (const cf of p.conditionalFormats) tail += kept?.conditionalFormat(cf, () => cfBlockXml(cf, dxf)) ?? cfBlockXml(cf, dxf)
    tail += dataValidationsXml(sheet)
    if (sheet.hyperlinks.size) {
      let n = 0
      const links: string[] = []
      for (const [key, link] of sheet.hyperlinks) {
        const ref = formatAddress(keyToAddress(key)), id = `rIdCellarLink${n++}`
        links.push(`<hyperlink ref="${ref}"${link.target.startsWith('#') ? ` location="${escapeXml(link.target.slice(1))}"` : ` r:id="${id}"`}${link.tooltip ? ` tooltip="${escapeXml(link.tooltip)}"` : ''}/>`)
        if (!link.target.startsWith('#')) rels.push({ id, type: `${REL}/hyperlink`, target: link.target, external: true })
      }
      tail += `<hyperlinks>${links.join('')}</hyperlinks>`
    }
    tail += printXml(sheet) + watchesXml(p) + ignoredErrorsXml(p)
    // Pictures (charts join this drawing below).
    const pictures = p.images.filter(im => IMAGE_SRC.test(im.src))
    const imageMeta: { hash: string; z?: number; name?: string; alt?: string }[] = pictures.map(im => ({ hash: fingerprint(im.src.slice(im.src.indexOf(',') + 1)), z: im.z, name: im.name, alt: im.alt }))
    if (pictures.length < p.images.length && opts.losses) opts.losses.push({ kind: 'picture', message: 'Pictures in a format Excel files cannot hold (WebP, SVG)', count: p.images.length - pictures.length, sheets: [sheet.name] })
    let chartsMeta: Json = p.charts
    const withNative = (byId: Map<string, { nativeName: string; nativeHash: string }>) => p.charts.map(c => ({ ...cloneJson(c), nativeName: byId.get(c.id)?.nativeName, nativeHash: byId.get(c.id)?.nativeHash }))
    if (kept) {
      // One drawing for everything, in stacking order.
      if (kept.hasDrawing || pictures.length || p.charts.length || p.shapes?.length) {
        const dn = ++chartCounter.drawing
        const drawn = await kept.drawing(`xl/drawings/drawing${dn}.xml`, { writable: src => IMAGE_SRC.test(src), write: writeMedia }, () => ++chartCounter.chart)
        if (drawn) {
          chartsMeta = withNative(drawn)
          rels.push({ id: 'rIdCellarPictures', type: `${REL}/drawing`, target: `../drawings/drawing${dn}.xml` })
          tail += '<drawing r:id="rIdCellarPictures"/>'
        }
      }
    } else if (pictures.length) {
      const dn = ++chartCounter.drawing
      const drawingPath = `xl/drawings/drawing${dn}.xml`
      const drels: { id: string; type: string; target: string }[] = []
      const anchors = pictures.map((im, j) => {
        drels.push({ id: `rId${j + 1}`, type: `${REL}/image`, target: writeMedia(im) })
        return pictureAnchor({ ...im, name: undefined }, j + 1, `rId${j + 1}`)
      })
      zip.file(drawingPath, `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`)
      zip.file(`xl/drawings/_rels/drawing${dn}.xml.rels`, relsXml(drels))
      types.push(`<Override PartName="/${drawingPath}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`)
      rels.push({ id: 'rIdCellarPictures', type: `${REL}/drawing`, target: `../drawings/drawing${dn}.xml` })
      tail += '<drawing r:id="rIdCellarPictures"/>'
    }
    if (sheet.comments.size || kept?.hasVml) {
      const cn = ++counters.comments
      const vmlPart = `xl/drawings/vmlDrawing${cn}.vml`
      const other = await kept?.vml(vmlPart)
      zip.file(vmlPart, vmlXml(sheet, keep ? keep.nextIdmap() : cn, kept, other))
      if (other?.rels.length) zip.file(`xl/drawings/_rels/vmlDrawing${cn}.vml.rels`, relsXml(other.rels))
      defaults.add('vml')
      if (sheet.comments.size) {
        zip.file(`xl/comments${cn}.xml`, commentsXml(wb, sheet, kept))
        types.push(`<Override PartName="/xl/comments${cn}.xml" ContentType="${CT}.comments+xml"/>`)
        rels.push({ id: 'rIdCellarComments', type: `${REL}/comments`, target: `../comments${cn}.xml` })
        const threads = threadsXml(sheet, persons)
        if (threads) {
          zip.file(`xl/threadedComments/threadedComment${cn}.xml`, threads)
          types.push(`<Override PartName="/xl/threadedComments/threadedComment${cn}.xml" ContentType="${TYPE_THREADED}"/>`)
          rels.push({ id: 'rIdCellarThreads', type: REL_THREADED, target: `../threadedComments/threadedComment${cn}.xml` })
        }
      }
      rels.push({ id: 'rIdCellarNotes', type: `${REL}/vmlDrawing`, target: `../drawings/vmlDrawing${cn}.vml` })
      tail += '<legacyDrawing r:id="rIdCellarNotes"/>'
    }
    if (p.tables.length) {
      const ids: string[] = []
      for (const [k, t] of p.tables.entries()) {
        const tn = ++counters.table
        const partName = `xl/tables/table${tn}.xml`
        let xml = tableXml(t, tn, kept ? ownDxf : dxf)
        if (kept) {
          const merged = await kept.table(t.id, xml, tableIds, partName)
          xml = settleDxfs(merged.xml)
          if (merged.rels.length) zip.file(`xl/tables/_rels/table${tn}.xml.rels`, relsXml(merged.rels))
        }
        zip.file(partName, xml)
        tableParts.set(t.id, partName)
        types.push(`<Override PartName="/${partName}" ContentType="${CT}.table+xml"/>`)
        rels.push({ id: `rIdCellarTable${k + 1}`, type: `${REL}/table`, target: `../tables/table${tn}.xml` })
        ids.push(`<tablePart r:id="rIdCellarTable${k + 1}"/>`)
      }
      tail += `<tableParts count="${ids.length}">${ids.join('')}</tableParts>`
    }
    rels.push(...(pivots?.sheetRels(sheet.id) ?? []))
    tail += '</worksheet>'
    const head = sheetHead(sheet, i, digitPixels(wb.props.defaultFont), xfOf)
    const relsPath = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`
    if (rels.length && !kept) zip.file(relsPath, relsXml(rels))
    // Shared builders on the whole sheet (cell data stands in as <sheetData/>).
    let xml = spliceBreaks(spliceHeaderFooterFlags(head + '<sheetData/>' + tail, p.print), p.print)
    if (p.charts.length && !kept) {
      zip.file('[Content_Types].xml', `<Types>${types.join('')}</Types>`)
      const res = await writeSheetCharts(zip, path, xml, wb, sheet.id, p.charts, imageMeta.map(m => m.z), chartCounter)
      xml = res.xml
      chartsMeta = withNative(new Map(res.written.map(w => [w.id, w])))
      // writeSheetCharts adds its content types to the map: keep them.
      types.splice(0, types.length, ...((await zip.file('[Content_Types].xml')!.async('string')).match(/<Override\b[^>]*\/>/g) ?? []))
    }
    if (p.sparklines?.length) xml = writeSparklinesXml(xml, p.sparklines)
    if (kept) {
      xml = settleDxfs(await kept.worksheet(xml, rels, path))
      if (rels.length) zip.file(relsPath, relsXml(rels))
    }
    const at = xml.indexOf('<sheetData/>')
    const unsupported: Json = { charts: chartsMeta, rowGroups: p.rowGroups, colGroups: p.colGroups, dataValidations: p.dataValidations, tables: p.tables, conditionalFormats: p.conditionalFormats, print: p.print }
    if (p.autoFilter) unsupported.autoFilter = p.autoFilter
    if (p.pivots?.length) unsupported.pivots = p.pivots.map(pv => ({ ...cloneJson(pv), native: pivots?.written.get(pv.id), source: { ...cloneJson(pv.source), sheetId: wb.getSheet(pv.source.sheetId)?.name ?? '', table: pv.source.table && findTable(wb, pv.source.table)?.table.name } }))
    ;(meta.sheets as Json)[sheet.name] = { props: unsupported, comments: sidecarNotes(sheet), links: [...sheet.hyperlinks], native: original, ...(imageMeta.some(m => m.z !== undefined || m.name || m.alt) ? { imageMeta } : {}) }
    sheetState.push({ sheet, path, head: xml.slice(0, at), tail: xml.slice(at + '<sheetData/>'.length), rows: nativeRows(sheet, p, xfOf), dynamic, ranges })
  }

  // ---- workbook-level parts ----
  let sidecarName = '_Cellar_Metadata', suffix = 1
  while (wb.getSheetByName(sidecarName)) sidecarName = `_Cellar_Metadata_${suffix++}`
  const n = wb.sheets.length
  const tabs = [
    ...wb.sheets.map((s, i) => ({ id: s.id, name: s.name, state: s.props.hidden ? (nativeExtrasOf(s)?.state === 'veryHidden' ? 'veryHidden' : 'hidden') : 'visible', rid: SIDECAR_REL(i) })),
    { id: '', name: sidecarName, state: 'veryHidden', rid: SIDECAR_REL(n) }
  ]
  const it = wb.props.iterativeCalc
  const calc = `<calcPr calcId="171027" calcMode="${calcModeToFile(wb.props.calcMode)}" fullCalcOnLoad="${wb.props.calcMode === 'manual' ? 0 : 1}"${it ? ` iterate="${it.enabled ? 1 : 0}" iterateCount="${it.maxIterations}" iterateDelta="${it.maxChange}"` : ''}/>`
  const allNames = names + builtins + advancedFilterNames(wb)
  // Checkboxes in cells: formats refer to this part. A file's own bag gets an entry for them instead.
  const newBag = !wb.preserved?.styles?.bag && wb.styles.all().some(s => s.checkbox)
  if (newBag) { zip.file(BAG_PART, BAG_XML); types.push(`<Override PartName="/${BAG_PART}" ContentType="${BAG_TYPE}"/>`) }
  if (persons.size) { zip.file('xl/persons/person.xml', persons.xml()); types.push(`<Override PartName="/xl/persons/person.xml" ContentType="${TYPE_PERSON}"/>`) }
  const inCells = richPackage([...cellPictures], wb.online.pictures)
  for (const p of inCells?.parts ?? []) zip.file(p.name, p.data)
  for (const t of inCells?.types ?? []) types.push(`<Override PartName="/${t.name}" ContentType="${t.type}"/>`)
  for (const e of inCells?.extensions ?? []) defaults.add(e)
  const hasMetadata = hasDynamic || !!inCells
  let wbRels: { id: string; type: string; target: string; external?: boolean }[] = [
    { id: 'rId1', type: `${REL}/theme`, target: 'theme/theme1.xml' },
    { id: 'rId2', type: `${REL}/styles`, target: 'styles.xml' },
    ...(inCells?.rels ?? []),
    ...(hasMetadata ? [{ id: 'rId3', type: `${REL}/sheetMetadata`, target: 'metadata.xml' }] : []),
    ...(persons.size ? [{ id: 'rIdCellarPersons', type: REL_PERSON, target: 'persons/person.xml' }] : []),
    ...(newBag ? [{ id: 'rIdCellarBag', type: BAG_REL, target: BAG_PART.slice(3) }] : []),
    ...tabs.map((t, i) => (chartSheets.has(t.id) ? { id: t.rid, type: REL_CHARTSHEET, target: chartSheets.get(t.id)!.slice(3) } : { id: t.rid, type: `${REL}/worksheet`, target: `worksheets/sheet${i + 1}.xml` })),
    ...(pivots?.bookRels() ?? [])
  ]
  const rootRels: typeof wbRels = [{ id: 'rId1', type: `${REL}/officeDocument`, target: 'xl/workbook.xml' }, { id: 'rId2', type: `${PKG_REL}/metadata/core-properties`, target: 'docProps/core.xml' }, { id: 'rId3', type: `${REL}/extended-properties`, target: 'docProps/app.xml' }]
  // Links to other workbooks, in the order of their numbers in the formulas.
  const externals = wb.links.map((l, i) => {
    if (l.other) return { part: l.other.part }
    const name = `xl/externalLinks/externalLink${i + 1}.xml`, { xml, rels } = linkPart(l, wb.folder)
    zip.file(name, xml)
    zip.file(`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`, relsXml(rels))
    types.push(`<Override PartName="/${name}" ContentType="${CT}.externalLink+xml"/>`)
    wbRels.push({ id: `rIdCellarLink${i + 1}`, type: LINK_REL, target: name.slice(3) })
    return { rid: `rIdCellarLink${i + 1}` }
  })
  let workbook = `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><workbookPr${wb.props.updateLinks ? ` updateLinks="${wb.props.updateLinks}"` : ''} defaultThemeVersion="164011"/><bookViews><workbookView/></bookViews><sheets>${tabs.map((t, i) => `<sheet sheetId="${i + 1}" name="${escapeXml(t.name)}" state="${t.state}" r:id="${t.rid}"/>`).join('')}</sheets>${externals.length ? `<externalReferences>${externals.map(e => `<externalReference r:id="${e.rid}"/>`).join('')}</externalReferences>` : ''}${allNames ? `<definedNames>${allNames}</definedNames>` : ''}${calc}${pivots?.bookEntries() ? `<pivotCaches>${pivots.bookEntries()}</pivotCaches>` : ''}</workbook>`
  let theme: { xml: string | Uint8Array; rels: typeof wbRels } = { xml: themeToXml(wb.theme), rels: [] }
  if (keep) {
    const book = await keep.workbook({ sheets: tabs, names: allNames, calc, rels: wbRels, pivotCaches: pivots?.bookEntries(), externals })
    workbook = HEAD + book.xml
    wbRels = book.rels
    rootRels.push(...book.root)
    theme = await keep.theme() ?? theme
  }
  workbook = withBookProtection(workbook, wb.props)
  // Last, when every differential format is known.
  const styles = styleWriter.xml(dxfStyles, keep?.tableStyles())
  // Remaining parts from the map; tables in number order (their concatenation is signed).
  const natural = (a: string, b: string) => a.localeCompare(b, 'en', { numeric: true })
  const enc = new TextEncoder()
  const part = (name: string, data: string | Uint8Array): XlsxPart => ({ name, data: typeof data === 'string' ? enc.encode(data) : data, ...(/\.(png|jpe?g|gif|webp)$/i.test(name) ? { store: true } : {}) })
  const others: XlsxPart[] = []
  for (const name of Object.keys(zip.files).filter(f => !zip.files[f].dir && f !== '[Content_Types].xml')) others.push(part(name, /\.(png|jpe?g|gif|bmp|webp|ico)$/i.test(name) ? await zip.file(name)!.async('uint8array') : await zip.file(name)!.async('string')))
  const keptParts: OutPart[] = [...(keep?.out.parts ?? []), ...(pivots?.parts ?? [])]
  for (const k of keptParts) others.push({ name: k.name, data: k.data, ...(k.store ? { store: true } : {}) })
  if (wb.props.queries || keep) {
    const pack: QueryPackage = { parts: others as QueryPackage['parts'], workbook, wbRels, types, typed: keptParts, tables: tableParts }
    await writeQueries(wb, pack)
    workbook = pack.workbook
  }
  others.sort((a, b) => natural(a.name, b.name))
  const dec = new TextDecoder()
  const finalTables = others.filter(o => /^xl\/tables\/[^/]+\.xml$/.test(o.name)).map(o => dec.decode(o.data as Uint8Array)).join('')

  // ---- signatures (over this writer's final XML) and the sidecar ----
  for (const st of sheetState) {
    const sig = signatures(st.head + st.tail, finalTables, styles, workbook)
    sig.rowGroups = fingerprint(outlineRowSignature(st.rows).join('|'))
    ;(meta.sheets as Json)[st.sheet.name].signatures = sig
  }
  const json = JSON.stringify(meta)
  const inline = (row: number, text: string) => `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(encodeXString(text))}</t></is></c></row>`
  const metaRows = [inline(1, META_MARKER)]
  splitString(json).forEach((text, i) => metaRows.push(inline(i + 2, text)))
  const sidecarXml = `${HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><dimension ref="A1:A${metaRows.length}"/><sheetData>${metaRows.join('')}</sheetData>${DEFAULT_PAGE}</worksheet>`

  const mediaTypes: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', ico: 'image/x-icon', vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing' }
  const contentTypes = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...defaults].sort().map(e => `<Default Extension="${e}" ContentType="${mediaTypes[e]}"/>`).join('')}<Override PartName="/xl/workbook.xml" ContentType="${WORKBOOK_TYPE[format]}"/>${tabs.map((t, i) => (chartSheets.has(t.id) ? '' : `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`)).join('')}<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>${hasMetadata ? `<Override PartName="/xl/metadata.xml" ContentType="${CT}.sheetMetadata+xml"/>` : ''}${types.join('')}${keptParts.filter(k => k.contentType).map(k => `<Override PartName="/${escapeXml(k.name)}" ContentType="${escapeXml(k.contentType)}"/>`).join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z')
  const ownCore = wb.preserved?.core ?? []
  const created = ownCore.some(x => x.startsWith('<dcterms:created')) ? '' : `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>`
  const core = `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>${escapeXml(wb.props.author ?? 'Mythra Ledger')}</dc:creator><dc:title>${escapeXml(wb.props.title ?? '')}</dc:title>${ownCore.join('')}${created}<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`
  const sheetTitles = tabs.filter(t => !chartSheets.has(t.id)).map(t => t.name), chartTitles = tabs.filter(t => chartSheets.has(t.id)).map(t => t.name), titlesOf = [...sheetTitles, ...chartTitles]
  const pair = (kind: string, n: number) => (n ? `<vt:variant><vt:lpstr>${kind}</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>` : '')
  const app = `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Mythra Ledger</Application><HeadingPairs><vt:vector size="${chartTitles.length ? 4 : 2}" baseType="variant">${pair('Worksheets', sheetTitles.length)}${pair('Charts', chartTitles.length)}</vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="${titlesOf.length}" baseType="lpstr">${titlesOf.map(t => `<vt:lpstr>${escapeXml(t)}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts>${(wb.preserved?.app ?? []).join('')}</Properties>`

  const parts: XlsxPart[] = [part('[Content_Types].xml', contentTypes), part('_rels/.rels', relsXml(rootRels)), part('docProps/core.xml', core), part('docProps/app.xml', app), part('xl/workbook.xml', workbook), part('xl/_rels/workbook.xml.rels', relsXml(wbRels)), part('xl/styles.xml', styles), part('xl/theme/theme1.xml', theme.xml)]
  if (theme.rels.length) parts.push(part('xl/theme/_rels/theme1.xml.rels', relsXml(theme.rels)))
  for (const st of sheetState) {
    parts.push({ name: st.path, data: [], hostSheet: st.sheet.id })
    hostSheets.push({ sheetId: st.sheet.id, sheetName: st.sheet.name, path: st.path, head: st.head, tail: st.tail, xf, nativeRows: [...st.rows], dynamic: [...st.dynamic], dynamicRanges: st.ranges, ...(rich ? { rich } : {}), ...(inCells ? { pictures: inCells.vm } : {}) })
  }
  parts.push(part(`xl/worksheets/sheet${n + 1}.xml`, sidecarXml), ...others)
  if (hasMetadata) parts.push(part('xl/metadata.xml', metadataXml(hasDynamic, inCells)))
  return { parts: applyFinal(parts, !!wb.props.final), hostSheets }
}

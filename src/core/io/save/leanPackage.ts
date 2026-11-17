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
 */
import JSZip from 'jszip'
import type { Workbook } from '../../model/workbook'
import type { Sheet } from '../../model/sheet'
import type { CellStyle, ConditionalFormatRule, SheetProps } from '../../model/types'
import { isError } from '../../model/types'
import { colToLetters, formatAddress, formatRange, keyToAddress, parseAddress } from '../../model/address'
import { toFileFormula } from '../../engine/fileformat'
import { BUILTIN_FORMATS } from '../../format'
import { escapeXml } from '../ooxml'
import { encodeXString, splitString } from '../strings'
import { META_MARKER, cloneJson, fingerprint, listSourceToFile, nativeExtrasOf, pixelsToChars, ruleFormulaToFile, ruleToExcel, signatures, type HostSheet, type SidecarMetadata, type XlsxPart } from '../xlsx'
import { outlineRowSignature, type NativeRow } from '../sheetWriter'
import { writeSheetCharts } from '../chartsXml'
import { writeSparklinesXml } from '../sparklinesXml'
import { excelPageSetup, printAreaNames, spliceBreaks, spliceHeaderFooterFlags } from '../printXml'
import { THEME1_XML } from './theme1'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const DEFAULT_PAGE = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup orientation="portrait" horizontalDpi="4294967295" verticalDpi="4294967295" scale="100" fitToWidth="1" fitToHeight="1"/>'

type Json = any

/** Why this workbook needs the classic (ExcelJS skeleton) exporter, or null. Every feature is covered now. */
export function leanUnsupported(_wb: Workbook): string | null {
  return null
}

const argb = (hex: string) => `FF${hex.replace('#', '').slice(-6).toUpperCase()}`
const color = (tag: string, hex: string | undefined) => (hex ? `<${tag} rgb="${argb(hex)}"/>` : '')

function fontXml(f: NonNullable<CellStyle['font']>, differential = false): string {
  let x = '<font>'
  const flag = (tag: string, v: boolean | undefined) => v === undefined ? '' : v ? `<${tag}/>` : differential ? `<${tag} val="0"/>` : ''
  x += flag('b', f.bold) + flag('i', f.italic)
  if (f.underline) x += f.underline === 'single' ? '<u/>' : `<u val="${f.underline}"/>`
  x += color('color', f.color)
  if (f.vertAlign) x += `<vertAlign val="${f.vertAlign}"/>`
  x += flag('strike', f.strike)
  if (f.size !== undefined) x += `<sz val="${f.size}"/>`
  if (f.name) x += `<name val="${escapeXml(f.name)}"/>`
  return x + '</font>'
}
function fillXml(f: NonNullable<CellStyle['fill']>, dxf = false): string {
  const pattern = f.pattern ?? 'solid'
  // In differential formats Excel takes a solid fill's colour from bgColor; fgColor is kept for
  // readers that use the cell-fill convention.
  const bg = dxf && pattern === 'solid' ? f.patternColor ?? f.color : f.patternColor
  return `<fill><patternFill patternType="${escapeXml(pattern)}">${color('fgColor', f.color)}${color('bgColor', bg)}</patternFill></fill>`
}
function borderXml(b: NonNullable<CellStyle['border']>): string {
  const edge = (tag: string, e: { style: string; color?: string } | undefined) => (e?.style ? `<${tag} style="${e.style}">${color('color', e.color)}</${tag}>` : `<${tag}/>`)
  return `<border${b.diagonal?.style ? ' diagonalUp="1"' : ''}>${edge('left', b.left)}${edge('right', b.right)}${edge('top', b.top)}${edge('bottom', b.bottom)}${edge('diagonal', b.diagonal)}</border>`
}
function alignmentXml(a: NonNullable<CellStyle['alignment']>, differential = false): string {
  let x = ''
  if (a.horizontal && (differential || a.horizontal !== 'general')) x += ` horizontal="${a.horizontal}"`
  if (a.vertical) x += ` vertical="${a.vertical === 'middle' ? 'center' : a.vertical}"`
  if (a.wrapText !== undefined && (differential || a.wrapText)) x += ` wrapText="${a.wrapText ? 1 : 0}"`
  if (a.shrinkToFit !== undefined && (differential || a.shrinkToFit)) x += ` shrinkToFit="${a.shrinkToFit ? 1 : 0}"`
  if (a.indent !== undefined && (differential || a.indent > 0)) x += ` indent="${Math.trunc(a.indent)}"`
  const tr = a.textRotation
  if (tr === 255) x += ' textRotation="255"'
  else if (tr !== undefined && (differential || tr !== 0) && tr >= -90 && tr <= 90) x += ` textRotation="${Math.round(tr) >= 0 ? Math.round(tr) : 90 - Math.round(tr)}"`
  return x ? `<alignment${x}/>` : ''
}

const BUILTIN_IDS = new Map(Object.entries(BUILTIN_FORMATS).map(([id, code]) => [code, Number(id)]))

/** CT_Dxf order: font, numFmt, fill, alignment, border, protection, extLst. */
function dxfXml(s: CellStyle, customFmtId: (code: string) => number): string {
  let x = '<dxf>'
  if (s.font && Object.values(s.font).some(v => v !== undefined)) x += fontXml(s.font, true)
  if (s.numberFormat) {
    const id = BUILTIN_IDS.get(s.numberFormat) ?? customFmtId(s.numberFormat)
    x += `<numFmt numFmtId="${id}" formatCode="${escapeXml(s.numberFormat)}"/>`
  }
  if (s.fill) x += fillXml(s.fill, true)
  if (s.alignment) x += alignmentXml(s.alignment, true)
  if (s.border && Object.values(s.border).some(Boolean)) x += borderXml(s.border)
  if (s.protection && (s.protection.locked !== undefined || s.protection.hidden !== undefined)) x += `<protection${s.protection.locked !== undefined ? ` locked="${s.protection.locked ? 1 : 0}"` : ''}${s.protection.hidden !== undefined ? ` hidden="${s.protection.hidden ? 1 : 0}"` : ''}/>`
  return x + '</dxf>'
}

/** styles.xml for every interned style (style id i is cellXfs index i) plus the CF dxfs. */
export function stylesXml(wb: Workbook, dxfStyles: CellStyle[] = []): string {
  const styles = wb.styles.all()
  const fonts: string[] = [`<font><sz val="${wb.props.defaultFont.size}"/><name val="${escapeXml(wb.props.defaultFont.name)}"/><family val="2"/></font>`]
  const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
  const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
  const numFmts: string[] = []
  const fontIx = new Map<string, number>(), fillIx = new Map<string, number>(), borderIx = new Map<string, number>(), fmtIx = new Map<string, number>()
  const intern = (list: string[], index: Map<string, number>, xml: string) => {
    let i = index.get(xml)
    if (i === undefined) { i = list.length; list.push(xml); index.set(xml, i) }
    return i
  }
  const customFmt = (code: string) => {
    let custom = fmtIx.get(code)
    if (custom === undefined) { custom = 164 + numFmts.length; fmtIx.set(code, custom); numFmts.push(`<numFmt numFmtId="${custom}" formatCode="${escapeXml(code)}"/>`) }
    return custom
  }
  const xfs = styles.map((s, id) => {
    if (id === 0) return '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    const fontId = s.font && Object.values(s.font).some(v => v !== undefined) ? intern(fonts, fontIx, fontXml(s.font)) : 0
    const fillId = s.fill ? intern(fills, fillIx, fillXml(s.fill)) : 0
    const borderId = s.border && Object.values(s.border).some(Boolean) ? intern(borders, borderIx, borderXml(s.border)) : 0
    const numFmtId = s.numberFormat && s.numberFormat !== 'General' ? BUILTIN_IDS.get(s.numberFormat) ?? customFmt(s.numberFormat) : 0
    const align = s.alignment ? alignmentXml(s.alignment) : ''
    const prot = s.protection && (s.protection.locked !== undefined || s.protection.hidden !== undefined) ? `<protection${s.protection.locked !== undefined ? ` locked="${s.protection.locked ? 1 : 0}"` : ''}${s.protection.hidden !== undefined ? ` hidden="${s.protection.hidden ? 1 : 0}"` : ''}/>` : ''
    const apply = `${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${align ? ' applyAlignment="1"' : ''}${prot ? ' applyProtection="1"' : ''}`
    const body = align + prot
    return `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"${apply}${body ? `>${body}</xf>` : '/>'}`
  })
  const dxfs = dxfStyles.map(s => dxfXml(s, customFmt))
  return `${HEAD}<styleSheet xmlns="${MAIN}">${numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts>` : ''}<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`
}

/** Outline level per line from groups (the innermost / last group wins, as the classic writer). */
function outlineLevels(groups: SheetProps['rowGroups']): { level: Map<number, number>; collapsed: Set<number>; max: number } {
  const level = new Map<number, number>(), collapsed = new Set<number>()
  let max = 0
  for (const g of groups) for (let i = g.start; i <= g.end; i++) {
    level.set(i, g.level)
    if (g.collapsed) collapsed.add(i)
    else collapsed.delete(i)
    if (g.level > max) max = g.level
  }
  return { level, collapsed, max }
}

/** Row attributes the skeleton writes for rows with a height / hidden flag / style / outline (1-based). */
function nativeRows(sheet: Sheet, p: Sheet['props']): Map<number, NativeRow> {
  const rows = new Map<number, NativeRow>()
  const outline = outlineLevels(p.rowGroups)
  const all = new Set<number>([...sheet.rowHeights.keys(), ...sheet.hiddenRows, ...sheet.rowStyles.keys(), ...outline.level.keys()])
  for (const r of [...all].sort((a, b) => a - b)) {
    let attrs = ''
    const style = sheet.rowStyles.get(r)
    if (style) attrs += ` s="${style}" customFormat="1"`
    // Like the classic writer: hidden/styled/outlined rows without their own height get the default.
    const h = sheet.rowHeights.get(r) ?? p.defaultRowHeight
    attrs += ` ht="${h * 3 / 4}" customHeight="1"`
    if (sheet.hiddenRows.has(r)) attrs += ' hidden="1"'
    const lvl = outline.level.get(r)
    const nr: NativeRow = { attrs }
    if (lvl) { nr.attrs += ` outlineLevel="${lvl}"`; nr.outlineLevel = String(lvl) }
    if (outline.collapsed.has(r)) { nr.attrs += ' collapsed="1"'; nr.collapsed = '1' }
    rows.set(r + 1, nr)
  }
  return rows
}

function sheetHead(sheet: Sheet, index: number): string {
  const p = sheet.props
  let views = `<sheetView workbookViewId="0"${index === 0 ? ' tabSelected="1"' : ''} zoomScale="${Math.round(p.zoom * 100)}"${p.showGridlines === false ? ' showGridLines="0"' : ''}${p.showHeaders === false ? ' showRowColHeaders="0"' : ''}${p.rightToLeft ? ' rightToLeft="1"' : ''}`
  if (p.freeze && (p.freeze.rows || p.freeze.cols)) {
    const { rows, cols } = p.freeze
    const pane = rows && cols ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight'
    views += `><pane${cols ? ` xSplit="${cols}"` : ''}${rows ? ` ySplit="${rows}"` : ''} topLeftCell="${formatAddress({ row: rows, col: cols })}" activePane="${pane}" state="frozen"/><selection pane="${pane}"/></sheetView>`
  } else views += '/>'
  const outline = outlineLevels(p.colGroups)
  const rowMax = outlineLevels(p.rowGroups).max
  const cols = new Set<number>([...sheet.colWidths.keys(), ...sheet.hiddenCols, ...sheet.colStyles.keys(), ...outline.level.keys()])
  const colXml = [...cols].sort((a, b) => a - b).map(c => {
    const w = sheet.colWidths.get(c)
    const style = sheet.colStyles.get(c)
    const lvl = outline.level.get(c)
    return `<col min="${c + 1}" max="${c + 1}"${w !== undefined ? ` width="${pixelsToChars(w)}" customWidth="1"` : ' width="9"'}${style ? ` style="${style}"` : ''}${sheet.hiddenCols.has(c) ? ' hidden="1"' : ''}${lvl ? ` outlineLevel="${lvl}"` : ''}${outline.collapsed.has(c) ? ' collapsed="1"' : ''}/>`
  }).join('')
  const fit = p.print && (p.print.fitToWidth !== undefined || p.print.fitToHeight !== undefined)
  const pr = (p.tabColor ? `<tabColor rgb="${argb(p.tabColor)}"/>` : '') + (fit ? '<pageSetUpPr fitToPage="1"/>' : '')
  return `${HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${REL}">${pr ? `<sheetPr>${pr}</sheetPr>` : ''}<dimension ref="A1"/><sheetViews>${views}</sheetViews><sheetFormatPr defaultRowHeight="${p.defaultRowHeight * 3 / 4}" defaultColWidth="${pixelsToChars(p.defaultColWidth)}"${rowMax ? ` outlineLevelRow="${rowMax}"` : ''}${outline.max ? ` outlineLevelCol="${outline.max}"` : ''}/>${colXml ? `<cols>${colXml}</cols>` : ''}`
}

const LOCKED_BY_DEFAULT = [['formatCells', 'allowFormatCells'], ['insertRows', 'allowInsertRows'], ['deleteRows', 'allowDeleteRows'], ['sort', 'allowSort'], ['autoFilter', 'allowAutoFilter']] as const

function protectionXml(sheet: Sheet): string {
  const q = sheet.props.protection
  if (!q?.enabled) return ''
  const native = nativeExtrasOf(sheet) ?? {}
  const hash = native.protection ?? {}
  let x = '<sheetProtection'
  if (native.protectionAttributes?.password) x += ` password="${escapeXml(native.protectionAttributes.password)}"`
  for (const k of ['algorithmName', 'hashValue', 'saltValue', 'spinCount']) if (hash[k] !== undefined) x += ` ${k}="${escapeXml(hash[k])}"`
  x += ' sheet="1"'
  // selectLockedCells defaults to allowed; the others default to protected ("0" = allowed).
  if (q.allowSelectLockedCells === false) x += ' selectLockedCells="1"'
  for (const [attr, key] of LOCKED_BY_DEFAULT) if (q[key]) x += ` ${attr}="0"`
  return x + '/>'
}

function autoFilterXml(f: NonNullable<SheetProps['autoFilter']>): string {
  // Same rendering as the classic exporter's autoFilter rewrite.
  const columns = Object.entries(f.columns).map(([index, filter]) => `<filterColumn colId="${Number(index) - f.range.start.col}">${filter.values ? `<filters>${filter.values.map(v => `<filter val="${escapeXml(isError(v) ? v.code : v ?? '')}"/>`).join('')}</filters>` : ''}${filter.custom ? `<customFilters>${filter.custom.map(c => `<customFilter operator="${escapeXml(c.operator)}" val="${escapeXml(c.value)}"/>`).join('')}</customFilters>` : ''}${filter.top10 ? `<top10 top="${filter.top10.top ? 1 : 0}" percent="${filter.top10.percent ? 1 : 0}" val="${filter.top10.value}"/>` : ''}</filterColumn>`).join('')
  const sort = f.sort?.length ? `<sortState ref="${formatRange(f.range)}">${f.sort.map(s => `<sortCondition ref="${formatRange({ start: { row: f.range.start.row, col: s.col }, end: { row: f.range.end.row, col: s.col } })}" descending="${s.descending ? 1 : 0}"/>`).join('')}</sortState>` : ''
  return `<autoFilter ref="${formatRange(f.range)}">${columns}${sort}</autoFilter>`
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
    case 'colorScale': return `<cfRule type="colorScale" priority="${priority}"${stop}><colorScale>${r.cfvo.map(cfvo).join('')}${r.color.map((c: Json) => `<color rgb="${c.argb}"/>`).join('')}</colorScale></cfRule>`
    case 'dataBar': return `<cfRule type="dataBar" priority="${priority}"${stop}><dataBar>${r.cfvo.map(cfvo).join('')}<color rgb="${r.color.argb}"/></dataBar></cfRule>`
    case 'iconSet': return `<cfRule type="iconSet" priority="${priority}"${stop}><iconSet iconSet="${escapeXml(r.iconSet)}"${r.reverse ? ' reverse="1"' : ''}${r.showValue === false ? ' showValue="0"' : ''}>${r.cfvo.map(cfvo).join('')}</iconSet></cfRule>`
    default: return ''
  }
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
    if (dv.errorMessage) a += ` showErrorMessage="1"${dv.errorStyle ? ` errorStyle="${dv.errorStyle}"` : ''}${dv.errorTitle ? ` errorTitle="${escapeXml(dv.errorTitle)}"` : ''} error="${escapeXml(dv.errorMessage)}"`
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

function commentsXml(sheet: Sheet): string {
  const authors: string[] = []
  const authorId = (a: string) => { let i = authors.indexOf(a); if (i < 0) { i = authors.length; authors.push(a) } return i }
  const list = [...sheet.comments].sort((a, b) => a[0] - b[0]).map(([key, note]) => {
    const t = note.text
    const preserve = /^\s|\s$|\n/.test(t) ? ' xml:space="preserve"' : ''
    return `<comment ref="${formatAddress(keyToAddress(key))}" authorId="${authorId(note.author ?? 'Mythra Ledger')}"><text><r><t${preserve}>${escapeXml(encodeXString(t))}</t></r></text></comment>`
  })
  return `${HEAD}<comments xmlns="${MAIN}"><authors>${authors.map(a => `<author>${escapeXml(encodeXString(a))}</author>`).join('')}</authors><commentList>${list.join('')}</commentList></comments>`
}

function vmlXml(sheet: Sheet, idmap: number): string {
  const shapes = [...sheet.comments.keys()].sort((a, b) => a - b).map((key, i) => {
    const { row, col } = keyToAddress(key)
    return `<v:shape id="_x0000_s${idmap * 1024 + 1 + i}" type="#_x0000_t202" style="position:absolute; margin-left:105.3pt;margin-top:10.5pt;width:97.8pt;height:59.1pt;z-index:${i + 1};visibility:hidden" fillcolor="infoBackground [80]" strokecolor="none [81]" o:insetmode="auto"><v:fill color2="infoBackground [80]"/><v:shadow color="none [81]" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto" inset="1.3mm,1.3mm,2.5mm,2.5mm"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${col + 1}, 6, ${Math.max(0, row - 1)}, 14, ${col + 3}, 2, ${row + 3}, 16</x:Anchor><x:Locked>True</x:Locked><x:AutoFill>False</x:AutoFill><x:LockText>True</x:LockText><x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`
  })
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idmap}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`
}

function tableXml(t: SheetProps['tables'][number], id: number): string {
  const filterRef = formatRange({ start: t.range.start, end: { row: t.range.end.row - (t.totalsRow ? 1 : 0), col: t.range.end.col } })
  const cols = t.columns.map((c, i) => {
    let a = ` id="${i + 1}" name="${escapeXml(c.name)}"`
    let body = ''
    if (c.totalsFormula) { a += ' totalsRowFunction="custom"'; body += `<totalsRowFormula>${escapeXml(toFileFormula(c.totalsFormula.replace(/^=/, '')))}</totalsRowFormula>` }
    else if (c.totalsFunction && c.totalsFunction !== 'none') a += ` totalsRowFunction="${escapeXml(c.totalsFunction)}"`
    if (c.calculatedFormula) body = `<calculatedColumnFormula>${escapeXml(toFileFormula(c.calculatedFormula.replace(/^=/, '')))}</calculatedColumnFormula>` + body
    return `<tableColumn${a}${body ? `>${body}</tableColumn>` : '/>'}`
  }).join('')
  const style = `<tableStyleInfo name="${escapeXml(t.styleName ?? 'TableStyleMedium2')}" showFirstColumn="${t.showFirstColumn ? 1 : 0}" showLastColumn="${t.showLastColumn ? 1 : 0}" showRowStripes="${t.showBandedRows ? 1 : 0}" showColumnStripes="${t.showBandedColumns ? 1 : 0}"/>`
  const head = ` headerRowCount="${t.headerRow === false ? 0 : 1}"`
  const totals = t.totalsRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"'
  return `${HEAD}<table xmlns="${MAIN}" id="${id}" name="${escapeXml(t.name)}" displayName="${escapeXml(t.name)}" ref="${formatRange(t.range)}"${head}${totals}>${t.headerRow === false ? '' : `<autoFilter ref="${filterRef}"/>`}<tableColumns count="${t.columns.length}">${cols}</tableColumns>${style}</table>`
}

function base64Bytes(b64: string): Uint8Array {
  const bin = atob(b64)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}

function pictureAnchor(image: SheetProps['images'][number], n: number, relId: string): string {
  const pt = (a: typeof image.anchor.from, tag: string) => `<xdr:${tag}><xdr:col>${a.col}</xdr:col><xdr:colOff>${Math.round((a.dx ?? 0) * 9525)}</xdr:colOff><xdr:row>${a.row}</xdr:row><xdr:rowOff>${Math.round((a.dy ?? 0) * 9525)}</xdr:rowOff></xdr:${tag}>`
  return `<xdr:twoCellAnchor editAs="oneCell">${pt(image.anchor.from, 'from')}${pt(image.anchor.to, 'to')}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="${escapeXml(image.name ?? `Picture ${n}`)}"${image.alt ? ` descr="${escapeXml(image.alt)}"` : ''}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${REL}" r:embed="${relId}" cstate="print"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`
}

const relsXml = (rels: { id: string; type: string; target: string; external?: boolean }[]) =>
  `${HEAD}<Relationships xmlns="${PKG_REL}">${rels.map(r => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escapeXml(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`

const METADATA_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'

const IMAGE_SRC = /^data:image\/(png|jpeg|jpg|gif);base64,/

/**
 * The package (all parts; worksheets' cell data comes from the io-host) + one host sheet per
 * worksheet. `dynamicFor` gives each sheet's dynamic-array anchors/ranges from the save snapshot.
 */
export async function exportLeanParts(wb: Workbook, dynamicFor: (sheetId: string) => { dynamic: Iterable<string>; ranges: Record<string, string> }): Promise<{ parts: XlsxPart[]; hostSheets: HostSheet[] }> {
  const zip = new JSZip() // in-memory part map for the shared builders (charts)
  const types: string[] = []
  const defaults = new Set<string>()
  const hostSheets: HostSheet[] = []
  const xf: [number, number][] = wb.styles.all().map((_, id) => [id, id] as [number, number]).filter(([id]) => id)
  const dxfStyles: CellStyle[] = []
  const dxf = (s: CellStyle) => { dxfStyles.push(s); return dxfStyles.length - 1 }
  const meta: SidecarMetadata = { props: cloneJson(wb.props), names: wb.names.map(n => ({ ...n, scopeSheetId: n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name : undefined })), sheets: {} }
  // Pictures and charts own parts in the SAME drawing namespace. A separate range for charts
  // eventually collides with a later picture sheet (and silently overwrites its drawing/rels).
  const chartCounter = { chart: 0, drawing: 0 }
  const counters = { media: 0, comments: 0, table: 0 }
  const tableParts: string[] = []
  const sheetState: { sheet: Sheet; path: string; head: string; tail: string; rows: Map<number, NativeRow>; dynamic: Set<string>; ranges: Record<string, string> }[] = []
  let hasDynamic = false
  const names = wb.names.map(n => `<definedName name="${escapeXml(n.name)}"${n.scopeSheetId ? ` localSheetId="${wb.sheetIndex(n.scopeSheetId)}"` : ''}${n.comment ? ` comment="${escapeXml(n.comment)}"` : ''}>${escapeXml(toFileFormula(n.formula))}</definedName>`).join('')
  const titles = wb.sheets.map((s, i) => printTitlesName(s, i)).join('')
  const builtins = printAreaNames(titles, wb.sheets.map(s => ({ name: s.name, print: s.props.print })))

  for (const [i, sheet] of wb.sheets.entries()) {
    const p = sheet.props
    const path = `xl/worksheets/sheet${i + 1}.xml`
    const rels: { id: string; type: string; target: string; external?: boolean }[] = []
    const original = nativeExtrasOf(sheet)
    const dynamic = new Set<string>(original?.dynamic ?? [])
    const ranges: Record<string, string> = { ...(original?.dynamicRanges ?? {}) }
    const d = dynamicFor(sheet.id)
    for (const a of d.dynamic) dynamic.add(a)
    Object.assign(ranges, d.ranges)
    // Anchors from the save snapshot are dynamic by construction (the live sheet may have moved on).
    for (const _ of d.dynamic) { hasDynamic = true; break }
    for (const a of dynamic) { const at = parseAddress(a), c = at && sheet.getCell(at.row, at.col); if (c?.formula !== undefined && !c.arrayRange) hasDynamic = true }

    // ---- tail, in CT_Worksheet order ----
    let tail = protectionXml(sheet)
    if (p.autoFilter) tail += autoFilterXml(p.autoFilter)
    if (p.merges.length) tail += `<mergeCells count="${p.merges.length}">${p.merges.map(m => `<mergeCell ref="${formatRange(m)}"/>`).join('')}</mergeCells>`
    for (const cf of p.conditionalFormats) {
      const ref = formatRange(cf.ranges[0])
      const rules = cf.rules.map((r, k) => cfRuleXml(r, ref, cf.priority + k, !!cf.stopIfTrue, dxf)).join('')
      if (rules) tail += `<conditionalFormatting sqref="${cf.ranges.map(formatRange).join(' ')}">${rules}</conditionalFormatting>`
    }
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
    tail += printXml(sheet)
    // Pictures (charts join this drawing below).
    const imageMeta: { hash: string; z?: number; name?: string; alt?: string }[] = []
    const pictures = p.images.filter(im => IMAGE_SRC.test(im.src))
    if (pictures.length) {
      const dn = ++chartCounter.drawing
      const drawingPath = `xl/drawings/drawing${dn}.xml`
      const drels: { id: string; type: string; target: string }[] = []
      const anchors = pictures.map((im, j) => {
        const ext = IMAGE_SRC.exec(im.src)![1].replace('jpg', 'jpeg')
        const b64 = im.src.slice(im.src.indexOf(',') + 1)
        imageMeta.push({ hash: fingerprint(b64), z: im.z, name: im.name, alt: im.alt })
        const media = `image${++counters.media}.${ext}`
        zip.file(`xl/media/${media}`, base64Bytes(b64))
        defaults.add(ext)
        drels.push({ id: `rId${j + 1}`, type: `${REL}/image`, target: `../media/${media}` })
        return pictureAnchor({ ...im, name: undefined }, j + 1, `rId${j + 1}`)
      })
      zip.file(drawingPath, `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`)
      zip.file(`xl/drawings/_rels/drawing${dn}.xml.rels`, relsXml(drels))
      types.push(`<Override PartName="/${drawingPath}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`)
      rels.push({ id: 'rIdCellarPictures', type: `${REL}/drawing`, target: `../drawings/drawing${dn}.xml` })
      tail += '<drawing r:id="rIdCellarPictures"/>'
    }
    if (sheet.comments.size) {
      const cn = ++counters.comments
      zip.file(`xl/comments${cn}.xml`, commentsXml(sheet))
      zip.file(`xl/drawings/vmlDrawing${cn}.vml`, vmlXml(sheet, cn))
      defaults.add('vml')
      types.push(`<Override PartName="/xl/comments${cn}.xml" ContentType="${CT}.comments+xml"/>`)
      rels.push({ id: 'rIdCellarComments', type: `${REL}/comments`, target: `../comments${cn}.xml` }, { id: 'rIdCellarNotes', type: `${REL}/vmlDrawing`, target: `../drawings/vmlDrawing${cn}.vml` })
      tail += '<legacyDrawing r:id="rIdCellarNotes"/>'
    }
    if (p.tables.length) {
      const ids = p.tables.map((t, k) => {
        const tn = ++counters.table
        const partName = `xl/tables/table${tn}.xml`
        const xml = tableXml(t, tn)
        zip.file(partName, xml)
        tableParts.push(xml)
        types.push(`<Override PartName="/${partName}" ContentType="${CT}.table+xml"/>`)
        rels.push({ id: `rIdCellarTable${k + 1}`, type: `${REL}/table`, target: `../tables/table${tn}.xml` })
        return `<tablePart r:id="rIdCellarTable${k + 1}"/>`
      })
      tail += `<tableParts count="${ids.length}">${ids.join('')}</tableParts>`
    }
    tail += '</worksheet>'
    const head = sheetHead(sheet, i)
    if (rels.length) zip.file(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relsXml(rels))
    // Shared builders on the whole sheet (cell data stands in as <sheetData/>).
    let xml = spliceBreaks(spliceHeaderFooterFlags(head + '<sheetData/>' + tail, p.print), p.print)
    zip.file('[Content_Types].xml', `<Types>${types.join('')}</Types>`)
    let chartsMeta: Json = p.charts
    if (p.charts.length) {
      const res = await writeSheetCharts(zip, path, xml, wb, sheet.id, p.charts, imageMeta.map(m => m.z), chartCounter)
      xml = res.xml
      const byId = new Map(res.written.map(w => [w.id, w]))
      chartsMeta = p.charts.map(c => ({ ...cloneJson(c), nativeName: byId.get(c.id)?.nativeName, nativeHash: byId.get(c.id)?.nativeHash }))
      // writeSheetCharts adds its content types to the map: keep them.
      types.splice(0, types.length, ...((await zip.file('[Content_Types].xml')!.async('string')).match(/<Override\b[^>]*\/>/g) ?? []))
    }
    if (p.sparklines?.length) xml = writeSparklinesXml(xml, p.sparklines)
    const at = xml.indexOf('<sheetData/>')
    const unsupported: Json = { charts: chartsMeta, rowGroups: p.rowGroups, colGroups: p.colGroups, dataValidations: p.dataValidations, tables: p.tables, conditionalFormats: p.conditionalFormats, protection: p.protection, print: p.print }
    if (p.autoFilter) unsupported.autoFilter = p.autoFilter
    if (p.pivots?.length) unsupported.pivots = p.pivots.map(pv => ({ ...cloneJson(pv), source: { ...cloneJson(pv.source), sheetId: wb.getSheet(pv.source.sheetId)?.name ?? '' } }))
    ;(meta.sheets as Json)[sheet.name] = { props: unsupported, comments: [...sheet.comments], links: [...sheet.hyperlinks], native: original, ...(imageMeta.some(m => m.z !== undefined || m.name || m.alt) ? { imageMeta } : {}) }
    sheetState.push({ sheet, path, head: xml.slice(0, at), tail: xml.slice(at + '<sheetData/>'.length), rows: nativeRows(sheet, p), dynamic, ranges })
  }

  // ---- workbook-level parts ----
  let sidecarName = '_Cellar_Metadata', suffix = 1
  while (wb.getSheetByName(sidecarName)) sidecarName = `_Cellar_Metadata_${suffix++}`
  const n = wb.sheets.length
  const sheetsXml = wb.sheets.map((s, i) => {
    const state = s.props.hidden ? (nativeExtrasOf(s)?.state === 'veryHidden' ? 'veryHidden' : 'hidden') : 'visible'
    return `<sheet sheetId="${i + 1}" name="${escapeXml(s.name)}" state="${state}" r:id="rId${i + 4}"/>`
  }).join('') + `<sheet sheetId="${n + 1}" name="${escapeXml(sidecarName)}" state="veryHidden" r:id="rId${n + 4}"/>`
  const it = wb.props.iterativeCalc
  const calc = `<calcPr calcId="171027" calcMode="${wb.props.calcMode === 'manual' ? 'manual' : 'auto'}" fullCalcOnLoad="${wb.props.calcMode === 'manual' ? 0 : 1}"${it ? ` iterate="${it.enabled ? 1 : 0}" iterateCount="${it.maxIterations}" iterateDelta="${it.maxChange}"` : ''}/>`
  const allNames = names + builtins
  const workbook = `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><workbookPr defaultThemeVersion="164011"/><bookViews><workbookView/></bookViews><sheets>${sheetsXml}</sheets>${allNames ? `<definedNames>${allNames}</definedNames>` : ''}${calc}</workbook>`
  const styles = stylesXml(wb, dxfStyles)
  const finalTables = tableParts.join('')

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

  const wbRels = relsXml([
    { id: 'rId1', type: `${REL}/theme`, target: 'theme/theme1.xml' },
    { id: 'rId2', type: `${REL}/styles`, target: 'styles.xml' },
    ...(hasDynamic ? [{ id: 'rId3', type: `${REL}/sheetMetadata`, target: 'metadata.xml' }] : []),
    ...[...wb.sheets, null].map((_, i) => ({ id: `rId${i + 4}`, type: `${REL}/worksheet`, target: `worksheets/sheet${i + 1}.xml` }))
  ])
  const mediaTypes: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing' }
  const contentTypes = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...defaults].sort().map(e => `<Default Extension="${e}" ContentType="${mediaTypes[e]}"/>`).join('')}<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>${[...wb.sheets, null].map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`).join('')}<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>${hasDynamic ? `<Override PartName="/xl/metadata.xml" ContentType="${CT}.sheetMetadata+xml"/>` : ''}${types.join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`
  const rootRels = relsXml([{ id: 'rId1', type: `${REL}/officeDocument`, target: 'xl/workbook.xml' }, { id: 'rId2', type: `${PKG_REL}/metadata/core-properties`, target: 'docProps/core.xml' }, { id: 'rId3', type: `${REL}/extended-properties`, target: 'docProps/app.xml' }])
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z')
  const core = `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>${escapeXml(wb.props.author ?? 'Mythra Ledger')}</dc:creator><dc:title>${escapeXml(wb.props.title ?? '')}</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`
  const titlesOf = [...wb.sheets.map(s => s.name), sidecarName]
  const app = `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Mythra Ledger</Application><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${titlesOf.length}</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="${titlesOf.length}" baseType="lpstr">${titlesOf.map(t => `<vt:lpstr>${escapeXml(t)}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts></Properties>`

  const enc = new TextEncoder()
  const part = (name: string, data: string | Uint8Array): XlsxPart => ({ name, data: typeof data === 'string' ? enc.encode(data) : data, ...(/\.(png|jpe?g|gif)$/i.test(name) ? { store: true } : {}) })
  const parts: XlsxPart[] = [part('[Content_Types].xml', contentTypes), part('_rels/.rels', rootRels), part('docProps/core.xml', core), part('docProps/app.xml', app), part('xl/workbook.xml', workbook), part('xl/_rels/workbook.xml.rels', wbRels), part('xl/styles.xml', styles), part('xl/theme/theme1.xml', THEME1_XML)]
  for (const st of sheetState) {
    parts.push({ name: st.path, data: [], hostSheet: st.sheet.id })
    hostSheets.push({ sheetId: st.sheet.id, sheetName: st.sheet.name, path: st.path, head: st.head, tail: st.tail, xf, nativeRows: [...st.rows], dynamic: [...st.dynamic], dynamicRanges: st.ranges })
  }
  parts.push(part(`xl/worksheets/sheet${n + 1}.xml`, sidecarXml))
  // Remaining parts from the map, tables in number order (their concatenation is signed).
  const natural = (a: string, b: string) => a.localeCompare(b, 'en', { numeric: true })
  for (const name of Object.keys(zip.files).filter(f => !zip.files[f].dir && f !== '[Content_Types].xml').sort(natural)) {
    parts.push(part(name, /\.(png|jpe?g|gif)$/i.test(name) ? await zip.file(name)!.async('uint8array') : await zip.file(name)!.async('string')))
  }
  if (hasDynamic) parts.push(part('xl/metadata.xml', METADATA_XML))
  return { parts, hostSheets }
}

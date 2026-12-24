// The self-contained browser distribution includes its own Buffer shim; never import
// exceljs's Node entry here (it pulls fs/stream into the renderer).
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import JSZip from 'jszip'
import { applyFinal, readBookProtection, readFinal, readSheetProtection, sheetProtectionXml, withBookProtection } from './protectionXml'
import { Workbook, newId } from '../model/workbook'
import { Sheet } from '../model/sheet'
import { MAX_COLS, cellKey, keyToAddress, formatAddress, formatRange, parseRange, iterateRange, parseAddress, type RangeAddress } from '../model/address'
import { applyFileTables, calcModeFromFile, calcModeToFile, tableFromFile, tableToFile, type FileTable } from '../model/dataTable'
import { jsDateToSerial } from '../model/dates'
import { BUILTIN_FORMATS } from '../format'
import { isError, type CellValue, type ErrorCode, type CellStyle, type ConditionalFormatRule, type RowColGroup, type SheetProps } from '../model/types'
import { openXml, unprefixMain, forExcelJS, elements, escapeXml, unescapeXml, attributes } from './ooxml'
import './sheetNames'
import { fileError } from './fileErrors'
import { encodeXString, decodeXString, splitString } from './strings'
import { ZERO_HEIGHT } from './fast/sheetScanner'
import { decodeText, parseSharedStrings, runText } from './fast/xmlText'
import { materializeDefaultXf, materializeDefaultReferences } from './defaultXf'
import { readCentralDirectory } from './fast/zipReader'
import { fromStrict } from './strict'
import { sparklinesFromXml, writeSparklinesXml } from './sparklinesXml'
import { openDrawing, readDrawing, themeFormats, type DrawingSource } from './shapes/read'
import { isPlainNote, NOTE_FONT } from '../comments'
import { importLinks } from './linksXml'
import { readTableStyles } from './tableStylesXml'
import { importActionsPart } from './actionsXml'
import { importQueries, savedQueries } from './queriesXml'
import { importRichValues, richCells, type RichCell } from './richValuesXml'
import { sheetAxes, type Axes } from '../shapes/place'
import { readComments, settleNote, sidecarNotes, type FileNote } from './commentsXml'
import { plainDrawing } from './shapes/plain'
import { mapNativeNames, mergeCharts, readChartSheets, readSheetCharts, writeSheetCharts, type NativeChart } from './chartsXml'
import { Cooperative, exportLimits, concatParts, injectEmptyCells, nativeRowsFrom, outlineRowSignature, snapshotCells, writeSheetData, type CellSnapshot, type NativeRow } from './sheetWriter'
import type { RichTexts } from './save/richTexts'
import { StyleSource } from './preserve/styles'
import { BAG_PART } from './featureBag'
import { NO_BASE, attrColor, cellFill, defaultFontFrom, diagonalFlags, modelColor, modelFont, richStyleId, type StyleBase } from './styleParts'
import { argb } from './colorXml'
import { charsToPixels, digitPixels, oldCharsToPixels, pixelsToChars, standardPixels } from './colWidths'
import { defaultFontXml, fullFont, type FontBase } from './save/styleXml'
import { isOldDefault, sameTheme, themeFromXml, themeToXml } from './themeXml'
import { splitForFile, splitFromFile, spliceView, viewFromFile, windowsFromFile } from './viewXml'
import { customSheetViewsFrom, customViewNames, customViewsFrom } from './customViewsXml'
import { DEFAULT_THEME, THEME_SLOTS, parseThemeRef } from '../model/theme'
import { richInline, richSharedStrings } from './preserve/richSst'
import type { Capture } from './preserve/capture'
import { hasRuns } from './fast/xmlText'
import { fromFileFormula, toFileFormula } from '../engine/fileformat'
import { META_MARKER, dynamicByDefault, fileFormulas, modelFormulas, sidecarStart, type FileFormulas } from './fileFormulas'
import { heightFromFile, heightInPoints } from '../model/rowHeight'
import { outlineLevels } from '../model/outline'
import { advancedFilterFrom, advancedFilterNames, withFilterMode } from './advancedFilterXml'
import { addDxfs, autoFilterFrom, autoFilterXml, dxfColors, fixCollapsed, fixRowHeights, hideOtherRows, hideTableFilters, ignoredErrorsFrom, ignoredErrorsXml, outlineToFile, readOutline, rowsWithOwnHeight, sortStateFrom, sortStateXml, spliceSheetState, tableFrom, tableXml, watchesFrom, watchesXml, type AddDxf } from './tableXml'
import { addLoadFormulaGroupHint } from '../engine'
import { sanitizePivotDef } from '../pivot/validate'
import { linkPivotCharts } from '../charts/pivotChart'
import { findTable } from '../model/tables'
import { scenariosFrom, scenariosXml } from './scenariosXml'
import { PRINT_XML_TAGS, excelHeaderFooter, excelPageSetup, printAreaNames, printFromSheet, spliceBreaks, spliceCellComments, spliceHeaderFooterFlags } from './printXml'

// ExcelJS's public declarations omit loaded XML models (CF, images, protection,
// tables). Keep the unavoidable untyped adapter boundary confined to this file.
type Xml = any
const nativeExtras = new WeakMap<Sheet, Xml>()
/** Carry a sheet's preserved native OOXML details to a save snapshot's stand-in sheet. */
/** Preserved native OOXML details of a sheet (veryHidden state, dynamic-array anchors …). */
export const nativeExtrasOf = (sheet: Sheet): Xml => nativeExtras.get(sheet)
/** Spill ranges as the file had them, for a workbook that was never calculated (an engine knows better). */
export const knownSpills = (wb: Workbook, sheet: Sheet): Record<string, string> => (wb.engine ? undefined : nativeExtras.get(sheet)?.dynamicRanges) ?? {}

/**
 * Whether an imported workbook's cached formula values can be trusted on open (engine load hint):
 * Cellar-written files always (Cellar writes fullCalcOnLoad=1 only for Excel's sake); other files
 * unless they ask for a full recalculation or some formula has no cached value.
 */
const trusted = new WeakMap<Workbook, boolean>()
export function cachedValuesTrusted(wb: Workbook): boolean { return trusted.get(wb) === true }
export function setImportTrust(wb: Workbook, info: { cellar: boolean; fullCalcOnLoad: boolean; uncachedFormulas: number }): void {
  trusted.set(wb, info.cellar || (!info.fullCalcOnLoad && info.uncachedFormulas === 0))
}
// Workbooks saved before the rename say "Cellar"; both names mark a file this app wrote.
const isCellarApp = (appXml: string | undefined) => !!appXml && /<Application>\s*(?:Cellar|Mythra Ledger)\s*<\/Application>/.test(appXml)
export async function cellarWritten(zip: JSZip, x: Xml): Promise<boolean> {
  return !!metadata(x) || isCellarApp(await zip.file('docProps/app.xml')?.async('string'))
}
const fullCalcRequested = (workbookXml: string) => { const v = elements(workbookXml, 'calcPr')[0]?.attrs.fullCalcOnLoad; return v === '1' || v === 'true' }
export function copyNativeExtras(from: Sheet, to: Sheet): void {
  const v = nativeExtras.get(from)
  if (v) nativeExtras.set(to, v)
}
const clone = <T>(v: T): T => v === undefined ? v : JSON.parse(JSON.stringify(v))
const excelColor = (c: string | undefined): Xml => {
  if (!c) return undefined
  const ref = parseThemeRef(c)
  return ref ? { theme: THEME_SLOTS.indexOf(ref.slot), ...(ref.tint ? { tint: ref.tint } : {}) } : { argb: argb(c) }
}

/** `base`: the theme and default font of the file. Differential formats have no default font. */
/** The library has no formatting for entry 0: that is the look of cells without a style. */
const hasLook = (s: Xml): boolean => !!s && typeof s === 'object' && Object.keys(s).length > 0

export function fromExcelStyle(s: Xml, base: StyleBase = NO_BASE): CellStyle {
  if (!s) return {}
  const out: CellStyle = {}
  if (s.font) {
    const { name, size, bold, italic, strike, vertAlign, underline, scheme } = s.font
    out.font = modelFont({ name, scheme, size, bold, italic, strike, vertAlign, underline: underline === true ? 'single' : underline || undefined, color: modelColor(s.font.color) }, base)
  }
  // A cell without a fill says so in the file; only a differential format means something by it.
  if (s.fill?.type === 'pattern' && (s.fill.pattern !== 'none' || !base.font.name)) out.fill = cellFill({ color: modelColor(s.fill.fgColor), pattern: s.fill.pattern, patternColor: modelColor(s.fill.bgColor) })
  else if (s.fill?.type === 'gradient' && s.fill.stops?.length) {
    const stops = s.fill.stops.map((x: Xml) => ({ position: x.position ?? 0, color: modelColor(x.color) ?? '#000000' })), c = s.fill.center
    out.fill = { gradient: s.fill.gradient === 'path' ? { type: 'path', ...(c?.left ? { left: c.left, right: c.left } : {}), ...(c?.top ? { top: c.top, bottom: c.top } : {}), stops } : { type: 'linear', ...(s.fill.degree ? { degree: s.fill.degree } : {}), stops } }
  }
  if (s.border) {
    out.border = {}
    for (const k of ['top', 'right', 'bottom', 'left', 'diagonal'] as const) {
      const edge = s.border[k]
      if (edge?.style) out.border[k] = { style: edge.style, color: modelColor(edge.color) }
    }
    if (out.border.diagonal) Object.assign(out.border, diagonalFlags(s.border.diagonal.up, s.border.diagonal.down))
  }
  if (s.alignment) out.alignment = { ...s.alignment, textRotation: s.alignment.textRotation === 'vertical' ? 255 : s.alignment.textRotation }
  // (a differential format has it as { id, formatCode })
  const numFmt = s.numFmt as string | { formatCode?: string } | undefined, code = typeof numFmt === 'object' ? numFmt?.formatCode : numFmt
  if (code) out.numberFormat = code
  if (s.protection) out.protection = clone(s.protection)
  return out
}

/** `base`: spell the whole font out (cells); without it only what the style says (differential formats). */
export function toExcelStyle(s: CellStyle, base?: FontBase): Xml {
  const out: Xml = {}
  if (s.font) { const f = base ? fullFont(s.font, base) : s.font; out.font = { ...f, color: excelColor(f.color) } }
  if (s.fill?.gradient) {
    const g = s.fill.gradient, stops = g.stops.map(x => ({ position: x.position, color: excelColor(x.color) }))
    out.fill = g.type === 'path' ? { type: 'gradient', gradient: 'path', center: { left: g.left ?? 0, top: g.top ?? 0 }, stops } : { type: 'gradient', gradient: 'angle', degree: g.degree ?? 0, stops }
  } else if (s.fill) out.fill = { type: 'pattern', pattern: s.fill.pattern ?? 'solid', fgColor: excelColor(s.fill.color), bgColor: excelColor(s.fill.patternColor) }
  if (s.border) {
    out.border = {}
    const { diagonalUp, diagonalDown, ...edges } = s.border
    for (const [k, edge] of Object.entries(edges)) if (edge) out.border[k] = { style: edge.style, color: excelColor(edge.color), ...(k === 'diagonal' ? { up: !!diagonalUp || !diagonalDown, down: !!diagonalDown } : {}) }
  }
  if (s.alignment) out.alignment = { ...s.alignment, horizontal: s.alignment.horizontal === 'general' ? undefined : s.alignment.horizontal, textRotation: s.alignment.textRotation === 255 ? 'vertical' : s.alignment.textRotation }
  if (s.numberFormat) out.numFmt = s.numberFormat
  if (s.protection) out.protection = clone(s.protection)
  return out
}

function scalar(v: Xml): CellValue {
  if (v === null || v === undefined) return null
  if (v instanceof Date) return jsDateToSerial(v)
  if (typeof v !== 'object') return v
  if (v.error) return { type: 'error', code: v.error }
  if (v.richText) return v.richText.map((t: Xml) => t.text).join('')
  if (v.hyperlink) return v.text ?? v.hyperlink
  return scalar(v.result)
}
const excelValue = (v: CellValue, formula = false): Xml => isError(v) ? (fileError(v.code, formula) ? { error: fileError(v.code, formula) } : null) : typeof v === 'string' ? encodeXString(v) : v
// Future functions (_xlfn./_xlws.) and LET/LAMBDA parameters (_xlpm.) are rewritten on tokens,
// so strings and quoted sheet names are never touched. Without `_xlfn.` Excel shows #NAME? for
// e.g. XLOOKUP/IFS/TEXTJOIN written by us.
const modelFormula = (formula: string) => fromFileFormula(formula)
const excelFormula = (formula: string) => toFileFormula(formula)
/** Rule/validation formulas: like cell formulas, but keep an optional leading "=" and leave plain numbers alone. */
const keepEq = (f: string, conv: (x: string) => string) => /^-?\d+(\.\d+)?$/.test(f.trim()) ? f : f.startsWith('=') ? '=' + conv(f.slice(1)) : conv(f)
const ruleFormulaToFile = (f: string) => keepEq(f, toFileFormula)
const ruleFormulaFromFile = (f: string) => keepEq(f, fromFileFormula)
const ranges = (s: string) => s.split(/\s+/).map(parseRange).filter((r): r is NonNullable<typeof r> => !!r)
const stopFromExcel = (s: Xml) => `${s.type}${s.value === undefined ? '' : ':' + s.value}`
const stopToExcel = (s: string) => { const [type, value] = s.split(':'); return { type, ...(value === undefined ? {} : { value: Number(value) }) } }
/** ExcelJS leaves out which text a rule looks for: the rule's formula has it too. A formula with a cell in its place stays one. */
function textRule(r: Xml, operator: Extract<ConditionalFormatRule, { type: 'containsText' }>['operator'], style: CellStyle): ConditionalFormatRule {
  const formula = r.formulae?.[0] === undefined ? undefined : String(r.formulae[0]), text = r.text ?? (formula === undefined ? '' : /"((?:[^"]|"")*)"/.exec(formula)?.[1].replace(/""/g, '"'))
  return text === undefined ? { type: 'expression', formula: ruleFormulaFromFile(formula!), style } : { type: 'containsText', operator, text, style }
}
function ruleFromExcel(r: Xml, base: StyleBase): ConditionalFormatRule | undefined {
  const style = fromExcelStyle(r.style, { theme: base.theme, font: NO_BASE.font })
  // A differential (CF) solid fill keeps its colour in bgColor (Excel) or fgColor (older writers):
  // either one is the fill colour, not a pattern colour.
  if (style.fill && (style.fill.pattern ?? 'solid') === 'solid' && style.fill.patternColor !== undefined) {
    style.fill = { ...style.fill, color: style.fill.color ?? style.fill.patternColor }
    delete style.fill.patternColor
  }
  switch (r.type) {
    case 'cellIs': return { type: 'cellIs', operator: r.operator, values: (r.formulae ?? []).map((v: unknown) => ruleFormulaFromFile(String(v))), style }
    case 'expression': return { type: 'expression', formula: ruleFormulaFromFile(String(r.formulae?.[0] ?? '')), style }
    case 'beginsWith': case 'endsWith': case 'notContainsText':
      return textRule(r, r.type === 'notContainsText' ? 'notContains' : r.type, style)
    case 'containsText':
      if (r.operator === 'containsBlanks' || r.operator === 'notContainsBlanks') return { type: 'blanks', not: r.operator === 'notContainsBlanks', style }
      return textRule(r, ({ containsText: 'contains', notContains: 'notContains', beginsWith: 'beginsWith', endsWith: 'endsWith' } as Xml)[r.operator] ?? 'contains', style)
    case 'top10': return { type: 'top10', rank: r.rank ?? 10, percent: r.percent, bottom: r.bottom, style }
    case 'aboveAverage': return { type: 'aboveAverage', below: r.aboveAverage === false, style }
    case 'duplicateValues': case 'uniqueValues': return { type: 'duplicateValues', unique: r.type === 'uniqueValues', style }
    case 'containsBlanks': case 'notContainsBlanks': return { type: 'blanks', not: r.type === 'notContainsBlanks', style }
    case 'colorScale': return { type: 'colorScale', colors: (r.color ?? []).map((c: Xml) => modelColor(c) ?? '#FFFFFF'), stops: (r.cfvo ?? []).map(stopFromExcel) }
    case 'dataBar': return { type: 'dataBar', color: modelColor(r.color) ?? '#638EC6', gradient: r.gradient }
    case 'iconSet': return { type: 'iconSet', iconSet: r.iconSet ?? '3TrafficLights', reverse: r.reverse, showValue: r.showValue }
    default: return undefined
  }
}
function ruleToExcel(r: ConditionalFormatRule, ref = 'A1'): Xml {
  const style = 'style' in r ? toExcelStyle(r.style) : undefined
  // Excel shows a differential solid fill in its bgColor; without one the rule has no colour there.
  if (style?.fill?.pattern === 'solid' && !style.fill.bgColor) style.fill.bgColor = style.fill.fgColor
  switch (r.type) {
    case 'cellIs': return { type: r.type, operator: r.operator, formulae: r.values.map(ruleFormulaToFile), style }
    case 'expression': return { type: r.type, formulae: [ruleFormulaToFile(r.formula)], style }
    case 'containsText': {
      const text = `"${r.text.replace(/"/g, '""')}"`, cell = ref.split(':')[0]
      const f = r.operator === 'beginsWith' ? `LEFT(${cell},LEN(${text}))=${text}` : r.operator === 'endsWith' ? `RIGHT(${cell},LEN(${text}))=${text}` : `${r.operator === 'notContains' ? '' : 'NOT('}ISERROR(SEARCH(${text},${cell}))${r.operator === 'notContains' ? '' : ')'}`
      return { type: 'expression', formulae: [f], style }
    }
    case 'top10': return { ...r, style }
    case 'aboveAverage': return { type: r.type, aboveAverage: !r.below, style }
    case 'duplicateValues': return { type: 'expression', formulae: [`COUNTIF(${ref.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')},${ref.split(':')[0]})${r.unique ? '=1' : '>1'}`], style }
    case 'blanks': return { type: 'expression', formulae: [`LEN(TRIM(${ref.split(':')[0]}))${r.not ? '>0' : '=0'}`], style }
    case 'colorScale': return { type: r.type, color: r.colors.map(excelColor), cfvo: r.stops.map(stopToExcel) }
    case 'dataBar': return { type: r.type, color: excelColor(r.color), gradient: r.gradient, cfvo: [{ type: 'min' }, { type: 'max' }] }
    case 'iconSet': {
      const count = Number(r.iconSet[0]) || 3
      return { ...r, cfvo: Array.from({ length: count }, (_, i) => ({ type: 'percent', value: i * 100 / count })) }
    }
  }
}
/** Collect flat runs of outline levels; `readOutline` turns them into groups. */
export function addGroup(groups: RowColGroup[], index: number, level: number) {
  if (!level) return
  const prev = groups.at(-1)
  if (prev && prev.end === index - 1 && prev.level === level) prev.end = index
  else groups.push({ start: index, end: index, level })
}
function bytesBase64(bytes: Uint8Array): string {
  // No Node Buffer/global polyfill required in the renderer.
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
  let out = ''
  for (let i = 0; i < bytes.length; i += 3) {
    const n = (bytes[i] << 16) | ((bytes[i + 1] ?? 0) << 8) | (bytes[i + 2] ?? 0)
    out += alphabet[n >>> 18] + alphabet[(n >>> 12) & 63] + (i + 1 < bytes.length ? alphabet[(n >>> 6) & 63] : '=') + (i + 2 < bytes.length ? alphabet[n & 63] : '=')
  }
  return out
}

// ExcelJS cannot write arbitrary/scoped names, threaded comments, charts,
// filter predicates, or all model settings. A versioned veryHidden sidecar keeps
// those Cellar-only fields round-trippable, without replacing native cell data.
/** `widths`: column widths are as Excel counts them (colWidths.ts). */
interface Metadata { widths?: 1; props: Workbook['props']; names: Workbook['names']; sheets: Record<string, Xml> }
function fingerprint(s: string): string {
  let hash = 2166136261
  for (let i = 0; i < s.length; i++) hash = Math.imul(hash ^ s.charCodeAt(i), 16777619)
  return (hash >>> 0).toString(16)
}
function signatures(xml: string, tableXml: string, styleXml: string, workbookXml: string): Record<string, string> {
  const tags: Record<string, string> = { conditionalFormats: 'conditionalFormatting', dataValidations: 'dataValidations', autoFilter: 'autoFilter', protection: 'sheetProtection' }
  const result = Object.fromEntries(Object.entries(tags).map(([key, tag]) => [key, fingerprint(elements(xml, tag).map(e => e.source).join('') + (key === 'conditionalFormats' ? styleXml : ''))]))
  result.tables = fingerprint(tableXml)
  // Only rows carrying outline attributes: the signature must not depend on which rows hold cells
  // (the background save builds the package skeleton without the cell data).
  result.rowGroups = fingerprint(elements(xml, 'row').filter(e => e.attrs.outlineLevel !== undefined || e.attrs.collapsed !== undefined).map(e => [e.attrs.r, e.attrs.outlineLevel, e.attrs.collapsed].join(':')).join('|'))
  result.colGroups = fingerprint(elements(xml, 'col').map(e => [e.attrs.min, e.attrs.max, e.attrs.outlineLevel, e.attrs.collapsed].join(':')).join('|'))
  result.print = fingerprint(PRINT_XML_TAGS.flatMap(tag => elements(xml, tag).map(e => e.source)).join('') + elements(workbookXml, 'definedName').filter(n => n.attrs.name.startsWith('_xlnm.Print_')).map(n => n.source).join(''))
  return result
}
function metadata(x: Xml): Metadata | undefined {
  const sheet = x.worksheets.find((s: Xml) => s.state === 'veryHidden' && s.getCell('A1').value === META_MARKER)
  if (!sheet) return undefined
  let json = ''
  for (let r = 2; r <= sheet.rowCount; r++) json += sheet.getCell(r, 1).text
  try { const v = JSON.parse(json); return v && v.sheets && v.props && Array.isArray(v.names) ? v : undefined } catch { return undefined }
}

// Built-in number formats that ExcelJS's own table gets wrong (14 -> "mm-dd-yy",
// 22 -> 'm/d/yy "h":mm') or lacks (5-8 currency, 37-44 accounting, 45-49 incl. [h]:mm:ss
// and Text "@"). Excel stores these by id only, so declare them explicitly before ExcelJS
// parses styles.xml; otherwise dates show as 01-05-24 and accounting cells become General.
const PATCHED_BUILTIN_NUMFMTS = [5, 6, 7, 8, 14, 22, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49]
export function declareBuiltinNumFmts(xml: string): string {
  // The library drops the backslashes of number formats (0\h would read as hours): it eats one of two.
  const styles = xml.replace(/<(?:[\w.-]+:)?numFmt\b[^>]*>/g, m => m.replace(/\\/g, '\\\\'))
  const open = /<((?:[\w.-]+:)?)styleSheet\b[^>]*>/.exec(styles)
  if (!open) return styles
  const prefix = open[1]
  const declared = new Set(elements(elements(styles, 'numFmts')[0]?.body ?? '', 'numFmt').map(n => Number(n.attrs.numFmtId)))
  const used = new Set([...styles.matchAll(/<(?:[\w.-]+:)?xf\b[^>]*?\bnumFmtId="(\d+)"/g)].map(m => Number(m[1])))
  const add = PATCHED_BUILTIN_NUMFMTS.filter(id => used.has(id) && !declared.has(id) && BUILTIN_FORMATS[id])
  if (!add.length) return styles
  const entries = add.map(id => `<${prefix}numFmt numFmtId="${id}" formatCode="${escapeXml(BUILTIN_FORMATS[id].replace(/\\/g, '\\\\'))}"/>`).join('')
  const count = declared.size + add.length
  const empty = new RegExp(`<${prefix}numFmts\\b[^>]*/>`)
  if (empty.test(styles)) return styles.replace(empty, () => `<${prefix}numFmts count="${count}">${entries}</${prefix}numFmts>`)
  const existing = new RegExp(`<${prefix}numFmts\\b[^>]*>`)
  if (existing.test(styles)) return styles.replace(existing, () => `<${prefix}numFmts count="${count}">${entries}`)
  return styles.replace(open[0], () => `${open[0]}<${prefix}numFmts count="${count}">${entries}</${prefix}numFmts>`)
}

/** Where a sheet's cells come from: ExcelJS's object model (classic path) or the fast scanner. */
export interface SheetCellSource {
  /** Worksheet XML for the non-cell features (fast path: everything outside <sheetData>). */
  rawXml: string
  /** Cells carrying a `cm` (dynamic array) attribute, with their formula's spill `ref`. */
  dynamic: { address: string; ref?: string }[]
  /** Cells that point at a rich value (a picture in the cell). */
  rich?: RichCell[]
  /** Already-created sheet (progressive open); otherwise one is created. */
  sheet?: Sheet
  /** Load rows + cells (inside the import transaction). */
  loadCells(sheet: Sheet): void
  /** External hyperlink target of a cell (for <hyperlink r:id> elements). */
  linkTarget(ref: string): string | undefined
  /** Fingerprint of the <row> elements (r:outlineLevel:collapsed), when rawXml has no rows. */
  rowSignature?: string
  /** Rows with the outline `collapsed` mark, when rawXml has no rows (filled by loadCells). */
  markedRows?: Set<number>
  /** Fast importer strips merges from ExcelJS's skeleton to prevent rectangle materialization. */
  merges?: RangeAddress[]
  /** Comments and notes. */
  notes?: FileNote[]
}

/** Everything import needs besides the cells. */
export interface ImportContext {
  x: Xml
  source: { zip: JSZip; workbook: string; sheets: { name: string; state?: string; path?: string }[] }
  stylesXml: string
  tableXml: string
  /** The file's theme and default font. */
  base: StyleBase
  sheetXml: Map<string, string>
  sharedStrings: string[]
  wb: Workbook
  formulas: FileFormulas
  /** The file, for what the model does not hold (io/preserve). */
  bytes: Uint8Array
  styleSource?: StyleSource
  /** cellXfs entries with formatting beyond the model, and the model style of every entry. */
  nativeStyles?: { ids: Set<number>; styleOf: ArrayLike<number> }
}

/** Theme + table and sheet XML: the shared prelude of both import paths. */
export async function importContext(x: Xml, source: ImportContext['source'], stylesXml: string, wb: Workbook, sheetXmlOverride?: Map<string, string>): Promise<ImportContext> {
  const tableXml = (await Promise.all(source.zip.file(/^xl\/tables\/[^/]+\.xml$/).map(f => f.async('string')))).join('')
  const themeXml = await source.zip.file('xl/theme/theme1.xml')?.async('string') ?? ''
  const base = styleBase(themeXml, stylesXml, source.workbook)
  const sheetXml = sheetXmlOverride ?? new Map(await Promise.all(source.sheets.filter(s => s.path).map(async s => [s.name, await source.zip.file(s.path!)!.async('string')] as const)))
  const sharedStrings = parseSharedStrings(await source.zip.file('xl/sharedStrings.xml')?.async('string') ?? '')
  const asTheyAre = source.sheets.some(s => s.state === 'veryHidden' && dynamicByDefault(sheetXml.get(s.name) ?? ''))
  return { x, source, stylesXml, tableXml, base, sheetXml, sharedStrings, wb, formulas: fileFormulas(source.workbook, asTheyAre), bytes: new Uint8Array(0) }
}

/** Theme and default font of a file. */
export function styleBase(themeXml: string, stylesXml: string, workbookXml: string): StyleBase {
  // Older versions of this app wrote one fixed theme part, whatever colours they showed.
  const theme = isOldDefault(themeXml) && workbookXml.includes('_Cellar_Metadata') ? DEFAULT_THEME : themeFromXml(themeXml)
  return { theme, font: defaultFontFrom(unprefixMain(stylesXml), theme) }
}

/**
 * Test hook (set by src/core/io/fast/diffSetup.ts via globalThis, so no test pays for importing
 * this module): the differential suite compares every classic import with the fast importer.
 */
type ImportHook = (bytes: Uint8Array, wb: Workbook) => Promise<void>
const importHook = (): ImportHook | undefined => (globalThis as { __cellarAfterClassicImport?: ImportHook }).__cellarAfterClassicImport

export async function importXlsx(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
  const x: Xml = new ExcelJS.Workbook()
  const bytes = await fromStrict(data instanceof Uint8Array ? data : new Uint8Array(data))
  const hook = importHook()
  const original = hook ? bytes.slice() : bytes
  readCentralDirectory(bytes) // bounds and resource caps also apply to the classic fallback
  const source = await openXml(bytes, true)
  const stylesXml = await source.zip.file('xl/styles.xml')?.async('string') ?? ''
  const normal = materializeDefaultXf(stylesXml)
  // Keep the source package untouched: sidecar signatures and numeric caches use original XML.
  const loadZip = normal.index === undefined ? source.zip : await JSZip.loadAsync(bytes)
  if (normal.index !== undefined) for (const entry of source.sheets) if (entry.path) {
    const xml = await loadZip.file(entry.path)?.async('string')
    if (xml) loadZip.file(entry.path, materializeDefaultReferences(xml, normal.index))
  }
  const patchedStyles = declareBuiltinNumFmts(normal.styles)
  if (patchedStyles !== stylesXml) loadZip.file('xl/styles.xml', patchedStyles)
  const { probeStyles, linkTargets } = await import('./fastImport')
  const notes = new Map<string, FileNote[]>()
  const links = new Map<string, Map<string, string>>()
  for (const s of source.sheets) if (s.path) { notes.set(s.name, await readComments(source.zip, s.path)); links.set(s.name, await linkTargets(source.zip, s.path)) }
  // A copy for the library; our own readers go on using source.zip.
  const forLibrary = await forExcelJS(loadZip)
  await hideTableFilters(forLibrary)
  await x.xlsx.load(await forLibrary.generateAsync({ type: 'uint8array', compression: 'STORE' }))
  const wb = new Workbook({ empty: true })
  const ctx = await importContext(x, source, stylesXml, wb)
  ctx.bytes = bytes
  const bag = /\bType="[^"]*\/FeaturePropertyBag"/.test(await source.zip.file('xl/_rels/workbook.xml.rels')?.async('string') ?? '') ? BAG_PART : undefined
  ctx.styleSource = StyleSource.of(stylesXml, bag && await source.zip.file(bag)?.async('string'))
  // Formatting beyond the model hangs on cellXfs entries, which ExcelJS does not tell us.
  if (ctx.styleSource.normal(ctx.base) || ctx.styleSource.special()) {
    const probed = await probeStyles(wb, { workbookXml: source.workbook, workbookRels: '', stylesXml, themeXml: await source.zip.file('xl/theme/theme1.xml')?.async('string') ?? '' }, ctx.base, ctx.styleSource)
    ctx.nativeStyles = { ids: probed.native, styleOf: probed.styleOf }
  }
  const richStrings = richSharedStrings(await source.zip.file('xl/sharedStrings.xml')?.async('string') ?? '')
  // ExcelJS hands the same style model object to cells sharing an xf: convert + intern it once.
  const styleIds = new WeakMap<object, number>()
  const styleIdFor = (style: Xml): number => {
    if (!hasLook(style)) return 0
    let id = styleIds.get(style)
    if (id === undefined) styleIds.set(style, (id = wb.styles.intern(fromExcelStyle(style, ctx.base))))
    return id
  }
  await buildImportedWorkbook(ctx, (ws: Xml) => exceljsCells(ws, ctx, styleIdFor, { richStrings, notes, links }))
  wb.clearHistory()
  let uncached = 0
  for (const s of wb.sheets) for (const c of s.cells.values()) if (c.formula !== undefined && c.value === null) uncached++
  setImportTrust(wb, { cellar: await cellarWritten(source.zip, x), fullCalcOnLoad: fullCalcRequested(source.workbook), uncachedFormulas: uncached })
  wb.engine?.rebuild()
  if (hook) await hook(original, wb)
  return wb
}

/** Classic cell source: ExcelJS's parsed cells (one object per cell; fine for small files). */
function exceljsCells(ws: Xml, ctx: ImportContext, styleIdFor: (style: Xml) => number, side: { richStrings: Map<number, string>; notes: Map<string, FileNote[]>; links: Map<string, Map<string, string>> }): SheetCellSource {
  const { richStrings } = side
  const { x, wb, base } = ctx
  const rawXml = ctx.sheetXml.get(ws.name) ?? ''
  const plain = ctx.formulas.read(ctx.source.sheets.findIndex(s => s.name === ws.name))
  // Raw <c> elements matter only for a few cases (date caches, "" formula results, array and
  // dynamic-array formulas). Index them lazily: regex-parsing every cell of a 4M-cell sheet up
  // front (plus a RegExp per cell) cost seconds on large imports.
  let rawIndex: Map<string, { a: string; body: string }> | null = null
  const indexRaw = () => {
    // One pass, no per-element attribute parsing: keep each <c>'s attribute text + body.
    const m = new Map<string, { a: string; body: string }>()
    for (const c of rawXml.matchAll(/<(?:[\w.-]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?c\s*>)/g)) {
      const a = c[1], i = a.indexOf('r="')
      if (i >= 0 && (i === 0 || /\s/.test(a[i - 1]))) m.set(a.slice(i + 3, a.indexOf('"', i + 3)), { a, body: c[2] ?? '' })
    }
    return m
  }
  const rawCell = (address: string) => {
    const hit = (rawIndex ??= indexRaw()).get(address)
    return hit && { attrs: attributes(hit.a), body: hit.body }
  }
  const dynamic = rawXml.includes(' cm="') ? [...rawXml.matchAll(/<c\b(?=[^>]*\bcm=")([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)].map(m => { const attrs = attributes(m[1]); return { address: attrs.r, ref: elements(m[2] ?? '', 'f')[0]?.attrs.ref } }) : []
  const dynamicAt = new Set(dynamic.map(d => d.address))
  const formulaLinks = new Map<string, { target: string; tooltip?: string }>()
  let ids: Map<string, string> | undefined
  const linkIds = () => (ids ??= new Map(elements(rawXml, 'hyperlink').filter(h => h.attrs['r:id']).map(h => [h.attrs.ref, h.attrs['r:id']])))
  // ExcelJS changes formula cells with hyperlink relationships into its
  // HyperlinkValue type. Restore their formula model before shared-formula
  // translation, retaining links independently (as the Cellar model does).
  for (const row of ws._rows) if (row) for (const c of row._cells) if (c?.hyperlink && (c.model.formula || c.model.sharedFormula)) {
    const model = c.model, value = c.value
    formulaLinks.set(c.address, { target: c.hyperlink, tooltip: value.tooltip })
    c.value = { ...(model.formula ? { formula: model.formula } : { sharedFormula: model.sharedFormula }), result: value.text, shareType: model.shareType, ref: model.ref }
  }
  return {
    rawXml,
    dynamic,
    rich: richCells(rawXml),
    notes: side.notes.get(ws.name),
    // ExcelJS only knows links of cells that have content.
    linkTarget: ref => formulaLinks.get(ref)?.target ?? ws.getCell(ref).hyperlink ?? side.links.get(ws.name)?.get(linkIds().get(ref) ?? ''),
    loadCells(sheet) {
      const p = sheet.props
      // A cell element at default formatting (no s, or an xf that is the default) inside a
      // formatted row or column overrides that line style: store the explicit-default style.
      const merges = (ws.model?.merges ?? []).map(parseRange).filter(Boolean) as RangeAddress[]
      const mergeSlave = (r: number, c: number) => merges.some(m => r >= m.start.row && r <= m.end.row && c >= m.start.col && c <= m.end.col && (r !== m.start.row || c !== m.start.col))
      // Iterate only allocated sparse rows/cells, including null styled cells.
      // eachRow skips empty rows with height/hidden/style; includeEmpty expands
      // a million rows for a single XFD1048576 cell. Neither is appropriate here.
      if (ZERO_HEIGHT.test(rawXml)) hideOtherRows(wb, sheet, [...rawXml.matchAll(/<(?:[\w.-]+:)?row\b([^>]*)>/g)].map(m => attributes(m[1])).filter(a => a.r && a.hidden !== '1' && a.hidden !== 'true').map(a => Number(a.r) - 1))
      const ownHeights = rowsWithOwnHeight(rawXml)
      ws._rows.forEach((row: Xml) => {
        if (!row) return
        const n = row.number
        if (row.height !== undefined) wb.setRowHeight(sheet.id, n - 1, heightFromFile(row.height, ownHeights.has(n)))
        if (row.hidden) wb.setRowHidden(sheet.id, n - 1, true)
        const sid = hasLook(row.style) ? wb.styles.intern(fromExcelStyle(row.style, base)) : 0; if (sid) wb.setRowStyle(sheet.id, n - 1, sid)
        addGroup(p.rowGroups, n - 1, row.outlineLevel)
        row._cells.forEach((c: Xml) => {
          if (!c) return
          const col = c.col
          if (c.type === ExcelJS.ValueType.Merge) return
          const v = c.value, formula = c.formula
          let value = scalar(v)
          // ExcelJS's JS Date conversion collapses serial 60 and misinterprets
          // pre-March-1900 dates. Read numeric caches directly from OOXML.
          const isDate = v instanceof Date || v?.result instanceof Date
          const raw = isDate || typeof value === 'string' || value === null || v?.shareType === 'array' ? rawCell(c.address) : undefined
          // ExcelJS decodes only uppercase escapes and formula string caches differently from
          // shared strings. Read the original text once, never decode an already-decoded literal.
          if (raw?.attrs.t === 's') value = ctx.sharedStrings[Number(elements(raw.body, 'v')[0]?.body)] ?? null
          else if (raw?.attrs.t === 'inlineStr') value = decodeXString(runText(raw.body))
          else if (raw?.attrs.t === 'str') value = decodeXString(decodeText(elements(raw.body, 'v')[0]?.body ?? ''))
          const numeric = isDate && raw ? elements(raw.body, 'v')[0]?.body : undefined
          if (isDate && numeric !== undefined) value = Number(numeric) + (x.properties.date1904 ? 1462 : 0)
          // ExcelJS drops an empty string cache (<c t="str"><f>…</f><v></v></c>) of a formula
          // returning "", which would otherwise read back as blank/0.
          if (formula && value === null && raw?.attrs.t === 'str') value = ''
          // (and the results 0 and FALSE)
          if (formula && value === null && raw && (raw.attrs.t === undefined || raw.attrs.t === 'n' || raw.attrs.t === 'b')) {
            const kept = elements(raw.body, 'v')[0]?.body.trim()
            if (kept) value = raw.attrs.t === 'b' ? kept === '1' || kept === 'true' : Number.isFinite(Number(kept)) ? Number(kept) : null
          }
          const read = v?.shareType === 'array' || dynamicAt.has(c.address) ? modelFormula : plain
          wb.setCell(sheet.id, n - 1, col - 1, { value, formula: formula ? read(formula) : undefined,
            arrayRange: v?.shareType === 'array' && v.ref && !raw?.attrs.cm ? parseRange(v.ref) ?? undefined : undefined,
            styleId: wb.ownStyleId(sheet, n - 1, col - 1, styleIdFor(c.style)) || undefined })
          // Shared-formula master: a group hint for the engine's first rebuild (text stays expanded).
          if (v?.shareType === 'shared' && v.ref && formula) { const range = parseRange(v.ref); if (range) addLoadFormulaGroupHint(wb, sheet.id, { row: n - 1, col: col - 1 }, range, plain(formula)) }
          if (c.hyperlink) wb.setHyperlink(sheet.id, n - 1, col - 1, { target: c.hyperlink, tooltip: v?.tooltip })
          else if (formulaLinks.has(c.address)) wb.setHyperlink(sheet.id, n - 1, col - 1, formulaLinks.get(c.address))
        })
      })
      // ExcelJS drops allocated inline/shared empty strings entirely. They are text, not blank
      // cells (COUNTA, ISBLANK and string comparisons depend on the distinction).
      if (/t="inlineStr"/.test(rawXml) || ctx.sharedStrings.includes('')) {
        for (const [ref, raw] of (rawIndex ??= indexRaw())) {
          const a = attributes(raw.a)
          const empty = a.t === 'inlineStr' ? runText(raw.body) === '' : a.t === 's' && ctx.sharedStrings[Number(elements(raw.body, 'v')[0]?.body)] === ''
          const at = empty ? parseAddress(ref) : null
          if (!at || mergeSlave(at.row, at.col)) continue
          const cell = sheet.getCell(at.row, at.col)
          if (!cell || (cell.value === null && cell.formula === undefined)) wb.setCell(sheet.id, at.row, at.col, { ...cell, value: '' })
        }
      }
      if (rawXml.includes('"dataTable"')) {
        const tables: FileTable[] = []
        for (const [ref, raw] of (rawIndex ??= indexRaw())) {
          const f = raw.body.includes('"dataTable"') ? elements(raw.body, 'f')[0]?.attrs : undefined
          const formula = f?.t === 'dataTable' ? tableFromFile(f) : null, at = formula && parseAddress(ref)
          if (!formula || !at) continue
          tables.push({ ref: f!.ref, formula })
          // (ExcelJS keeps no result for this kind of formula)
          const v = decodeText(elements(raw.body, 'v')[0]?.body ?? ''), t = attributes(raw.a).t
          const value: CellValue = t === 'str' ? decodeXString(v) : v === '' ? null : t === 'b' ? v !== '0' : t === 'e' ? { type: 'error', code: v as ErrorCode } : Number(v)
          wb.setCell(sheet.id, at.row, at.col, { ...sheet.getCell(at.row, at.col), formula: undefined, value })
        }
        applyFileTables(tables, sheet)
      }
      // Formatting ExcelJS cannot express, by the original cellXfs index.
      const native = ctx.nativeStyles
      if (native?.ids.size) for (const m of rawXml.matchAll(/<(?:[\w.-]+:)?row\b([^>]*)>/g)) {
        const a = attributes(m[1])
        if (a.r && native.ids.has(Number(a.s))) wb.setRowStyle(sheet.id, Number(a.r) - 1, native.styleOf[Number(a.s)])
      }
      if (native?.ids.size || richStrings.size || hasRuns(rawXml)) for (const [ref, raw] of (rawIndex ??= indexRaw())) {
        const a = attributes(raw.a), at = parseAddress(ref)
        const runs = a.t === 's' ? richStrings.get(Number(elements(raw.body, 'v')[0]?.body)) : a.t === 'inlineStr' && hasRuns(raw.body) ? richInline(elements(raw.body, 'is')[0]?.body ?? '') : undefined
        const own = native?.ids.has(Number(a.s))
        if (!at || (!own && !runs) || mergeSlave(at.row, at.col)) continue
        const cell = sheet.getCell(at.row, at.col)
        let styleId = own ? native!.styleOf[Number(a.s)] : cell?.styleId ?? 0
        if (wb.styles.isExplicitDefault(styleId)) styleId = 0
        if (runs && typeof cell?.value === 'string' && cell.formula === undefined) styleId = richStyleId(wb, styleId, cell.value, runs, base)
        if (styleId) wb.setCell(sheet.id, at.row, at.col, { value: null, ...cell, styleId })
      }
      // ExcelJS's row model drops empty <c> elements without a style; inside a formatted row or
      // column they override the line style, so read them from the sheet XML.
      if (sheet.rowStyles.size || sheet.colStyles.size) {
        for (const [ref, raw] of (rawIndex ??= indexRaw())) {
          if (raw.body.trim() || /(?:^|\s)s="(?!0")/.test(raw.a)) continue
          const at = parseAddress(ref)
          if (!at || sheet.cells.has(cellKey(at.row, at.col)) || mergeSlave(at.row, at.col)) continue
          const own = wb.ownStyleId(sheet, at.row, at.col, 0)
          if (own) wb.setCell(sheet.id, at.row, at.col, { value: null, styleId: own })
        }
      }
    }
  }
}

/** What the model does not hold is kept on the side; trouble with that never fails the open. */
async function openCapture(ctx: ImportContext): Promise<{ sheet(...a: Parameters<Capture['sheet']>): void; chartSheet(...a: Parameters<Capture['chartSheet']>): void; finish(): void }> {
  const module = await import('./preserve/capture')
  let capture: Capture | null = null, failure: unknown
  const attempt = (fn: () => void) => { if (!failure) try { fn() } catch (e) { failure = e; console.warn('Could not keep all content of the opened file:', e) } }
  try { capture = await module.Capture.open(ctx.bytes, ctx.source, ctx.styleSource ?? StyleSource.of(ctx.stylesXml), ctx.formulas) } catch (e) { failure = e }
  return {
    sheet: (...a) => attempt(() => capture!.sheet(...a)),
    chartSheet: (...a) => attempt(() => capture!.chartSheet(...a)),
    finish: () => { attempt(() => capture!.finish(ctx.wb)); if (failure) module.Capture.unreadable(ctx.wb) }
  }
}

/**
 * Build (or finish building) the workbook from an ExcelJS model of the package plus a cell source
 * per worksheet. Shared by the classic importer and the fast/progressive one.
 */
export async function buildImportedWorkbook(ctx: ImportContext, cellsFor: (ws: Xml) => SheetCellSource): Promise<void> {
  const { x, source, stylesXml, tableXml, base, wb } = ctx
  const keep = await openCapture(ctx)
  const cellStyles = (ctx.styleSource ?? StyleSource.of(stylesXml)).cellStyles(base).map(s => s.builtinId === 0 ? { ...s, style: clone(wb.styles.get(0)) } : s)
  const calc = elements(source.workbook, 'calcPr')[0]?.attrs ?? {}
  const meta = metadata(x)
  const digit = digitPixels(base.font)
  const toPixels = meta && !meta.widths ? oldCharsToPixels : (width: number) => charsToPixels(width, digit)
  const dxfs = dxfColors(stylesXml, a => attrColor(a))
  // Table parts by name (names are unique in a workbook).
  const tables = new Map(elements(tableXml, 'table').flatMap(t => { const def = tableFrom(t.source, dxfs, ctx.formulas.read(-1)); return def ? [[def.name.toLowerCase(), def] as const] : [] }))
  // Native charts (DrawingML) per sheet name; merged with the sidecar's chart definitions below.
  const nativeCharts = new Map<string, NativeChart[]>()
  for (const s of source.sheets) if (s.path) { const list = await readSheetCharts(source.zip, s.path).catch(() => []); if (list.length) nativeCharts.set(s.name, list) }
  const formats = themeFormats(await source.zip.file('xl/theme/theme1.xml')?.async('string') ?? '')
  const drawings = new Map<string, DrawingSource>()
  for (const s of source.sheets) if (s.path) { const d = await openDrawing(source.zip, s.path, formats).catch(() => null); if (d) drawings.set(s.name, d) }
  const chartSheets = await readChartSheets(source.zip, source.workbook, wb).catch(() => [])
  // Newer charts name their cells by way of hidden names.
  const chartNames = new Map(elements(source.workbook, 'definedName').filter(n => /^_xlchart\./i.test(n.attrs.name)).map(n => [n.attrs.name.toLowerCase(), unescapeXml(n.body)]))
  if (chartNames.size) for (const n of [...nativeCharts.values()].flat().concat(chartSheets.map(s => s.chart))) mapNativeNames(n, chartNames)
  // Cellar PivotTable definitions (sidecar), resolved once every sheet exists.
  const pendingPivots: { sheet: Sheet; pivots: Xml[] }[] = []
  /** Definitions that were also written as real PivotTables: id -> how (see pivotHash). */
  const pivotMarks = new Map<string, string>()
  /** Charts of PivotTables by the names in the file: chart id -> table. */
  const pivotCharts = new Map<string, { sheet: string; name: string }>()
  const richLists: { sheetId: string; list: RichCell[] }[] = []
  const customViews = customViewsFrom(source.workbook)
  /** <sheetViews> by sheet. */
  const sheetViews = new Map<string, string>()
  const final = readFinal(await source.zip.file('docProps/custom.xml')?.async('string'))
  // Fresh workbook: bounded rollback (a failed import throws PartialLoadError and is discarded).
  wb.loadWithoutRollback(() => {
    wb.setWorkbookProps({ ...wb.props, ...readBookProtection(source.workbook), ...(final ? { final } : {}), title: x.title || undefined, author: x.creator || undefined, defaultFont: base.font, ...(sameTheme(base.theme, DEFAULT_THEME) ? {} : { theme: base.theme }), ...(cellStyles.length ? { cellStyles } : {}), calcMode: calcModeFromFile(calc.calcMode), ...(calc.iterate ? { iterativeCalc: { enabled: calc.iterate === '1' || calc.iterate === 'true', maxIterations: Number(calc.iterateCount ?? 100), maxChange: Number(calc.iterateDelta ?? 0.001) } } : {}) })
    for (const ws of x.worksheets as Xml[]) {
      if (meta && ws.state === 'veryHidden' && ws.getCell('A1').value === META_MARKER) continue
      const extra = meta?.sheets[ws.name]
      const cells = cellsFor(ws)
      // Custom views repeat page settings and filters of their own: never read those as the sheet's.
      const rawXml = cells.rawXml.includes('customSheetViews') ? cells.rawXml.replace(/<((?:[\w.-]+:)?)customSheetViews\b[\s\S]*?<\/\1customSheetViews>/, '') : cells.rawXml
      const dynamicCells = cells.dynamic
      const sheet = cells.sheet ?? new Sheet(newId('sheet'), ws.name)
      nativeExtras.set(sheet, { state: ws.state, dynamic: dynamicCells.map(c => c.address), dynamicRanges: Object.fromEntries(dynamicCells.map(c => [c.address, c.ref])), ...(extra?.native ?? {}), protection: undefined, protectionAttributes: undefined })
      if (!cells.sheet) wb.insertSheet(sheet)
      if (customViews) customSheetViewsFrom(customViews, sheet.id, cells.rawXml, dxfs)
      const view = ws.views?.[0] ?? {}, viewsXml = elements(rawXml, 'sheetViews')[0]?.source
      let p = sheet.props
      if (viewsXml) sheetViews.set(sheet.id, viewsXml)
      p.hidden = ws.state !== 'visible'; p.tabColor = modelColor(ws.properties.tabColor)
      p.defaultColWidth = ws.properties.defaultColWidth ? toPixels(ws.properties.defaultColWidth) : meta ? 64 : standardPixels(digit)
      p.defaultRowHeight = (ws.properties.defaultRowHeight ?? 15) * 4 / 3
      p.zoom = (view.zoomScale ?? 100) / 100
      p.showGridlines = view.showGridLines !== false; p.showHeaders = view.showRowColHeaders !== false; p.rightToLeft = view.rightToLeft
      Object.assign(p, viewFromFile(elements(rawXml, 'sheetView')[0]?.attrs ?? {}))
      if (/^(0|false)$/.test(elements(rawXml, 'sheetView')[0]?.attrs.showOutlineSymbols ?? '')) p.hideOutline = true
      if (view.state === 'frozen') p.freeze = { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 }
      else if (view.state === 'split' && (view.xSplit || view.ySplit)) p.split = splitFromFile(view.xSplit, view.ySplit, view.topLeftCell)
      // Columns with formatting the library does not know get theirs below.
      const special = ctx.nativeStyles?.ids.size ? elements(rawXml, 'col').filter(c => ctx.nativeStyles!.ids.has(Number(c.attrs.style))) : []
      const isSpecial = (i: number) => special.some(c => i >= Number(c.attrs.min) - 1 && i < Number(c.attrs.max))
      // Widths Excel fitted to a number, not set by hand.
      const fitted = elements(rawXml, 'col').filter(c => /^(1|true)$/.test(c.attrs.bestFit ?? '') || !/^(1|true)$/.test(c.attrs.customWidth ?? ''))
      for (const c of ws.columns ?? []) {
        const i = c.number - 1
        // Columns listed for their formatting only repeat the default width; hidden ones may say 0.
        const px = c.width === undefined ? p.defaultColWidth : toPixels(c.width)
        if (px !== p.defaultColWidth && !(c.width === 0 && c.hidden)) wb.setColWidth(sheet.id, i, px, fitted.some(f => i >= Number(f.attrs.min) - 1 && i < Number(f.attrs.max)))
        if (c.hidden) wb.setColHidden(sheet.id, i, true)
        const sid = (special.length && isSpecial(i)) || !hasLook(c.style) ? 0 : wb.styles.intern(fromExcelStyle(c.style, base)); if (sid) wb.setColStyle(sheet.id, i, sid)
        addGroup(p.colGroups, i, c.outlineLevel)
      }
      for (const c of special) {
        for (let i = Number(c.attrs.min) - 1; i < Math.min(MAX_COLS, Number(c.attrs.max)); i++) wb.setColStyle(sheet.id, i, ctx.nativeStyles!.styleOf[Number(c.attrs.style)])
      }
      cells.loadCells(sheet)
      readOutline(sheet, rawXml, cells.markedRows)
      // Rows hidden to the end of the sheet are a property, and setting one makes a new object of them.
      p = sheet.props
      let axes: Axes | undefined
      for (const n of cells.notes ?? []) wb.setComment(sheet.id, n.row, n.col, settleNote(n, base, () => (axes ??= sheetAxes(sheet))))
      // Excel caches dynamic-array spill results as plain values. Mark them as
      // engine-owned spill cells so the anchor formula re-spills instead of
      // reporting #SPILL! against its own cached output.
      for (const rc of dynamicCells) {
        const address = rc.address
        if (!address) continue
        const anchor = parseAddress(address)
        const spill = parseRange(rc.ref ?? '')
        if (!anchor || !spill) continue
        for (const a of iterateRange(spill)) {
          if (a.row === anchor.row && a.col === anchor.col) continue
          const cell = sheet.getCell(a.row, a.col)
          if (cell && cell.formula === undefined) cell.spillParent = anchor
        }
      }
      for (const link of elements(rawXml, 'hyperlink')) {
        const range = parseRange(link.attrs.ref)
        if (!range) continue
        const ref = formatAddress(range.start)
        // A place inside another document has both a relationship and a location.
        const file = link.attrs['r:id'] ? cells.linkTarget(ref) : undefined
        const target = link.attrs.location !== undefined ? (file ?? '') + '#' + link.attrs.location : file ?? cells.linkTarget(ref)
        if (target) for (const a of iterateRange(range)) wb.setHyperlink(sheet.id, a.row, a.col, { target, tooltip: link.attrs.tooltip })
      }
      p.merges = cells.merges ?? (ws.model.merges ?? []).map(parseRange).filter(Boolean)
      p.conditionalFormats = (ws.conditionalFormattings ?? []).map((cf: Xml) => ({ id: newId('cf'), ranges: ranges(cf.ref), rules: cf.rules.map((r: Xml) => ruleFromExcel(r, base)).filter(Boolean), priority: cf.rules[0]?.priority ?? 1, stopIfTrue: cf.rules[0]?.stopIfTrue }))
      const rawCF = elements(rawXml, 'conditionalFormatting')
      p.conditionalFormats.forEach((cf, i) => {
        const rules = rawCF[i] ? elements(rawCF[i].body, 'cfRule') : []
        cf.stopIfTrue = rules[0]?.attrs.stopIfTrue === '1'
        if (!cf.rules.length) cf.rules = rules.map(r => ruleFromExcel(r.attrs, base)).filter((r): r is ConditionalFormatRule => !!r)
      })
      p.dataValidations = elements(rawXml, 'dataValidation').map(v => {
        const d = v.attrs
        // Rules that refer to other sheets may live in the x14 extension: <xm:sqref>, <xm:f>.
        const sqref = d.sqref ?? elements(v.body, 'sqref')[0]?.body ?? ''
        return { id: newId('dv'), ranges: ranges(sqref), type: (!d.type || d.type === 'none' ? 'any' : d.type) as SheetProps['dataValidations'][number]['type'], operator: d.operator as SheetProps['dataValidations'][number]['operator'], formulas: ['formula1', 'formula2'].flatMap(tag => { const f = elements(v.body, tag).map(e => elements(e.body, 'f')[0] ?? e)[0]; return f ? [d.type === 'list' ? ((s: string) => s.startsWith('=') ? ruleFormulaFromFile(s) : s)(listSourceFromFile(unescapeXml(f.body))) : ruleFormulaFromFile(unescapeXml(f.body))] : [] }), allowBlank: d.allowBlank === '1' || d.allowBlank === 'true', showDropdown: d.showDropDown === undefined ? undefined : d.showDropDown !== '1', errorTitle: d.errorTitle, errorMessage: d.error, errorStyle: d.errorStyle as SheetProps['dataValidations'][number]['errorStyle'], promptTitle: d.promptTitle, prompt: d.prompt, ...(d.showErrorMessage === '1' || d.showErrorMessage === 'true' || d.error ? {} : { showErrorAlert: false }) }
      }).filter(dv => dv.ranges.length)
      const af = autoFilterFrom(rawXml, dxfs)
      if (af) p.autoFilter = af
      const advanced = advancedFilterFrom(rawXml, source.workbook, source.sheets.findIndex(s => s.name === ws.name))
      if (advanced) p.advancedFilter = advanced
      const sorted = sortStateFrom(rawXml, dxfs)
      if (sorted) p.sortState = sorted
      const ignored = ignoredErrorsFrom(rawXml)
      if (ignored) p.ignoredErrors = ignored
      const watches = watchesFrom(rawXml)
      if (watches) p.watches = watches
      const scenarios = scenariosFrom(rawXml)
      if (scenarios) p.scenarios = scenarios
      p.tables = ws.getTables().flatMap((table: Xml) => {
        const t = tables.get(String(table.table.displayName ?? table.table.name).toLowerCase())
        return t ? [t] : []
      })
      Object.assign(p, readSheetProtection(rawXml))
      p.print = printFromSheet(ws.pageSetup, ws.headerFooter, rawXml, { xml: source.workbook, sheetIndex: source.sheets.findIndex(s => s.name === ws.name) })
      if (extra) {
        // Sidecar contains only fields ExcelJS cannot faithfully express. Native
        // cells/layout remain authoritative when edited by another application.
        const actual = signatures(cells.rawXml, tableXml, stylesXml, source.workbook)
        if (cells.rowSignature !== undefined) actual.rowGroups = cells.rowSignature
        const allowed = new Set(['charts', 'rowGroups', 'colGroups', 'dataValidations', 'tables', 'conditionalFormats', 'autoFilter', 'print'])
        for (const [k, v] of Object.entries(extra.props ?? {})) if (allowed.has(k) && (!extra.signatures?.[k] || extra.signatures[k] === actual[k])) (p as Xml)[k] = clone(v)
        if (Array.isArray(extra.props?.pivots)) pendingPivots.push({ sheet, pivots: extra.props.pivots })
        for (const [key, comment] of extra.comments ?? []) { const c = sheet.comments.get(key); if (c && !c.id && !comment.id && c.text === comment.text) sheet.comments.set(key, { ...comment, ...(c.rich ? { rich: c.rich } : {}), ...(c.box ? { box: c.box } : {}), ...(c.visible ? { visible: true } : {}), ...(c.fill ? { fill: c.fill } : {}) }) }
        for (const [key, link] of extra.links ?? []) if (sheet.hyperlinks.get(key)?.target === link.target) sheet.hyperlinks.set(key, link)
      }
      // Charts: native parts are authoritative for position (and content when edited in Excel).
      const native = nativeCharts.get(ws.name) ?? []
      if (native.length || p.charts.some(c => (c as Xml).nativeName)) p.charts = mergeCharts(native, p.charts as Xml[], () => newId('chart'))
      p.charts.slice(p.charts.length - native.length).forEach((c, i) => { if (native[i].pivot && !c.pivot?.id) pivotCharts.set(c.id, native[i].pivot!) })
      // Shapes, pictures and where charts stand: the drawing says it all.
      const inFile = p.charts.slice(p.charts.length - native.length), drawingOf = drawings.get(ws.name)
      const drawn = drawingOf ? readDrawing(drawingOf, sheet, base.theme, native.map((n, i) => ({ rel: n.rel, id: inFile[i].id })), rawXml) : null
      if (drawn) {
        // Without shapes the order is the sidecar's, unless the file turns out to have more (capture.ts).
        const place = <T extends { z?: number }>({ z, ...o }: T) => (drawn.shapes.length ? { ...o, z } : o)
        p.images = drawn.images.map(im => place(im) as SheetProps['images'][number])
        if (drawn.shapes.length) p.shapes = drawn.shapes
        p.charts = p.charts.map(c => ({ ...c, ...(drawn.charts.has(c.id) ? place(drawn.charts.get(c.id)!) : {}) }))
      }
      // Cellar-only picture metadata (stacking order, name, alt text) rides in the sidecar, matched
      // to the native drawing by its bytes: pictures replaced or added in Excel keep their own state,
      // and native anchors stay authoritative.
      if (Array.isArray(extra?.imageMeta) && p.images.length) {
        const used = new Set<number>()
        const hashes = p.images.map(im => fingerprint(im.src.slice(im.src.indexOf(',') + 1)))
        extra.imageMeta.forEach((m: Xml, i: number) => {
          const k = hashes[i] === m?.hash && !used.has(i) ? i : hashes.findIndex((h, j) => h === m?.hash && !used.has(j))
          if (k < 0 || !m) return
          used.add(k)
          const im = p.images[k]
          if (typeof m.z === 'number') im.z = m.z
          if (typeof m.name === 'string') im.name = m.name
          if (typeof m.alt === 'string') im.alt = m.alt

        })
      }
      // Sparklines: native x14 worksheet extension.
      const sparks = sparklinesFromXml(rawXml, attrColor)
      if (sparks.length) p.sparklines = sparks
      wb.setSheetProp(sheet.id, 'merges', [...p.merges])
      // mergeCharts puts the native ones last, in file order.
      const charts = p.charts.slice(p.charts.length - native.length)
      if (cells.rich?.length) richLists.push({ sheetId: sheet.id, list: cells.rich })
      keep.sheet(sheet, { xml: cells.rawXml, charts: native.map((n, i) => ({ native: n, id: charts[i].id })), drawing: drawn }, wb.props.defaultFont)
    }
    // Chart sheets, at their place among the tabs.
    for (const c of chartSheets) {
      const before = source.sheets.slice(0, source.sheets.findIndex(s => s.name === c.name)).reverse().find(s => wb.getSheetByName(s.name))
      const index = before ? wb.sheetIndex(wb.getSheetByName(before.name)!.id) + 1 : 0
      const sheet = new Sheet(newId('sheet'), c.name)
      Object.assign(sheet.props, c.props, { chartSheet: true, hidden: !!c.state && c.state !== 'visible', charts: [{ ...c.chart.def, id: newId('chart') }] })
      wb.insertSheet(sheet, index)
      if (c.chart.pivot) pivotCharts.set(sheet.props.charts[0].id, c.chart.pivot)
      keep.chartSheet(sheet, index, c.chart)
    }
    // Pivot sources are saved by sheet name; map them back to the new sheet ids.
    for (const { sheet, pivots } of pendingPivots) {
      // Each saved definition is validated on its own; a malformed one is skipped, not fatal.
      const list = pivots.flatMap((pv) => {
        const def = sanitizePivotDef(pv, (name) => wb.getSheetByName(name)?.id)
        if (!def) console.warn('Skipping an invalid PivotTable definition in the Mythra Ledger metadata of', sheet.name)
        if (def?.source.table) def.source.table = findTable(wb, def.source.table)?.table.id ?? def.source.table
        if (def && typeof pv.native === 'string') pivotMarks.set(def.id, pv.native)
        return def ? [def] : []
      })
      if (list.length) wb.setSheetProp(sheet.id, 'pivots', list)
    }
    if (!wb.sheets.length) wb.insertSheet(new Sheet(newId('sheet'), 'Sheet1'))
    const windows = windowsFromFile(elements(source.workbook, 'bookViews')[0]?.source, elements(source.workbook, 'sheet').map(s => wb.getSheetByName(unescapeXml(s.attrs.name ?? ''))?.id), sheetViews, wb.sheets.find(s => !s.props.hidden)?.id)
    wb.setWindows(windows)
    const nativeNames = elements(source.workbook, 'definedName').filter(n => !/^_xl(nm|chart)\./i.test(n.attrs.name)).map(n => ({ name: n.attrs.name, formula: modelFormula(unescapeXml(n.body).replace(/^=/, '')), scopeSheetId: n.attrs.localSheetId === undefined ? undefined : wb.getSheetByName(source.sheets[Number(n.attrs.localSheetId)]?.name)?.id, comment: n.attrs.comment, ...(n.attrs.hidden === '1' || n.attrs.hidden === 'true' ? { hidden: true } : {}) }))
    wb.setNames(customViews ? customViewNames(customViews, nativeNames) : nativeNames)
    if (customViews) {
      const tabs = new Map(elements(source.workbook, 'sheet').map(s => [s.attrs.sheetId, wb.getSheetByName(unescapeXml(s.attrs.name ?? ''))?.id]))
      wb.setWorkbookProps({ ...wb.props, customViews: customViews.views.map((v, i) => { const id = tabs.get(customViews.sheetIds[i]); return id ? { ...v, sheetId: id } : v }) })
    }
    keep.finish()
  })
  await importRichValues(wb, source.zip, richLists).catch(e => console.warn('Could not read the pictures in cells:', e))
  if (wb.preserved) { readTableStyles(wb); await importLinks(wb) }
  await importQueries(wb, meta?.props?.queries)
  await importActionsPart(wb)
  // PivotTables of the file: their parts are kept above, these are the live definitions.
  if (wb.preserved || pivotMarks.size) await (await import('./pivot/read')).addNativePivots(wb, ctx.styleSource ?? StyleSource.of(stylesXml), pivotMarks)
  linkPivotCharts(wb, pivotCharts)
  if (wb.preserved) await (await import('./slicers/read')).addNativeSlicers(wb)
}

/** One OOXML package part, uncompressed (big sheet data stays split into chunks). */
export interface XlsxPart {
  name: string
  data: Uint8Array | Uint8Array[]
  store?: boolean
  /** Host mode: this worksheet's <sheetData> is written by the io-host (data is empty here). */
  hostSheet?: string
}

/** A worksheet whose cell data the io-host writes: the skeleton around <sheetData> + mappings. */
export interface HostSheet {
  sheetId: string
  sheetName?: string
  path: string
  /** XML before <sheetData> (its <dimension> is replaced by the host) and after </sheetData>. */
  head: string
  tail: string
  /** Model style id -> cellXfs index. */
  xf: [number, number][]
  /** Row attributes the skeleton wrote (1-based row). */
  nativeRows: [number, NativeRow][]
  dynamic: string[]
  dynamicRanges: Record<string, string>
  /** Texts with formatting inside them (only in workbooks that have any). */
  rich?: RichTexts
  /** Pictures in cells: the value (errorText) -> number of its rich value. */
  pictures?: [string, number][]
}

export interface HostModeOptions {
  /** Sheet ids whose cells the io-host writes (their cells are never read here). */
  hostSheets: Set<string>
  /** Dynamic-array anchors/ranges of a host sheet, from the save snapshot. */
  dynamicFor(sheetId: string): { dynamic: Iterable<string>; ranges: Record<string, string>; hasDynamic: boolean; pictures?: Iterable<string> }
  out: HostSheet[]
}

/** Save as an xlsx file (bytes). Prefer exportXlsxParts + a native zip writer for big workbooks. */
export async function exportXlsx(wb: Workbook, opts: { format?: 'xlsx' | 'xlsm' } = {}): Promise<Uint8Array> {
  const parts = await exportXlsxParts(wb, opts)
  const zip = new JSZip()
  for (const p of parts) zip.file(p.name, Array.isArray(p.data) ? concatParts(new Uint8Array(0), p.data, new Uint8Array(0)) : p.data, { compression: p.store ? 'STORE' : 'DEFLATE' })
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

/** Formatting the library cannot write. */
const needsLean = (wb: Workbook): boolean => wb.sheets.some(s => s.props.hiddenFrom !== undefined || s.props.hideOutline) || wb.online.pictures.size > 0 || !!wb.links.length || !!wb.props.updateLinks || !!wb.props.queries?.length || !!wb.props.actions?.length || !!wb.props.cellStyles?.length || !!wb.props.customViews?.length || !!wb.props.windows || wb.styles.all().some(s => s.rich || s.checkbox || s.named !== undefined || s.native || s.fill?.gradient?.type === 'path')

/** Workbook settings for the sidecar: what the file holds natively stays out of it. */
export function sidecarProps(wb: Workbook): Workbook['props'] {
  const { queries, theme: _t, cellStyles: _c, protection: _p, fileSharing: _s, final: _f, updateLinks: _u, actions: _a, slicers: _l, slicerStyles: _y, tableStyles: _b, defaultStyles: _d, customViews: _v, windows: _w, ...rest } = wb.props
  return clone(queries ? { ...rest, queries: savedQueries(wb) as typeof queries } : rest)
}

const STORED_MEDIA = /.(?:png|jpe?g|gif)$/i
/**
 * The workbook as uncompressed package parts in zip order. The caller zips them (main process /
 * io-host: parallel native deflate), so no DEFLATE runs in the renderer.
 */
export async function exportXlsxParts(wb: Workbook, opts: { host?: HostModeOptions; format?: 'xlsx' | 'xlsm' } = {}): Promise<XlsxPart[]> {
  wb.endTrial()
  // Only the lean writer can put back what the model does not hold, and write .xlsm.
  if ((wb.preserved || opts.format === 'xlsm' || needsLean(wb) || wb.sheets.some(s => s.props.pivots?.length || s.props.chartSheet || !plainDrawing(s.props) || [...s.comments.values()].some(c => !isPlainNote(c)))) && !opts.host) return (await import('./save/prepare')).exportLeanPackage(wb, undefined, opts.format)
  const host = opts.host
  const hostSet = new Set<Sheet>()
  const write = modelFormulas(wb), dynamicCells = new Map<Sheet, Set<string>>()
  const x: Xml = new ExcelJS.Workbook()
  /** Big sheets' streamed XML, kept as chunks (never concatenated into one buffer). */
  const chunked = new Map<string, Uint8Array[]>()
  // One ExcelJS style model per distinct style (ExcelJS itself shares them between cells).
  const excelStyles = new Map<number, Xml>()
  const excelStyle = (id: number): Xml => {
    let st = excelStyles.get(id)
    if (!st) excelStyles.set(id, (st = toExcelStyle(wb.styles.get(id), wb.props)))
    return st
  }
  x.creator = wb.props.author ?? 'Mythra Ledger'; x.title = wb.props.title ?? ''
  x.calcProperties = { calcMode: calcModeToFile(wb.props.calcMode), fullCalcOnLoad: wb.props.calcMode !== 'manual', ...(wb.props.iterativeCalc ? { iterate: wb.props.iterativeCalc.enabled, iterateCount: wb.props.iterativeCalc.maxIterations, iterateDelta: wb.props.iterativeCalc.maxChange } : {}) }
  const bigSheets = new Map<Sheet, CellSnapshot>()
  const imageZOf = new Map<Sheet, (number | undefined)[]>()
  const chartCounter = { chart: 0, drawing: 100 }
  const exportCo = new Cooperative()
  const tableRefs = new Map<string, SheetProps['tables'][number]>()
  const digit = digitPixels(wb.props.defaultFont)
  const meta: Metadata = { widths: 1, props: sidecarProps(wb), names: wb.names.map(n => ({ ...n, scopeSheetId: n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name : undefined })), sheets: {} }
  for (const sheet of wb.sheets) {
    const p = sheet.props
    const ws = x.addWorksheet(sheet.name, { state: p.hidden ? 'hidden' : 'visible', properties: { defaultRowHeight: p.defaultRowHeight * 3 / 4, defaultColWidth: pixelsToChars(p.defaultColWidth, digit), tabColor: excelColor(p.tabColor) } })
    ws.views = [{ ...(p.split && !p.freeze ? { state: 'split' as const, ...splitForFile(p.split) } : { state: p.freeze ? 'frozen' as const : 'normal' as const, xSplit: p.freeze?.cols, ySplit: p.freeze?.rows }), zoomScale: Math.round(p.zoom * 100), showGridLines: p.showGridlines, showRowColHeaders: p.showHeaders, rightToLeft: p.rightToLeft }]
    for (const i of new Set([...sheet.hiddenCols, ...sheet.colStyles.keys(), ...outlineLevels(p.colGroups).keys()])) ws.getColumn(i + 1).width = pixelsToChars(p.defaultColWidth, digit)
    for (const [i, width] of sheet.colWidths) ws.getColumn(i + 1).width = pixelsToChars(width, digit)
    for (const [i, height] of sheet.rowHeights) ws.getRow(i + 1).height = heightInPoints(height)
    for (const i of sheet.hiddenCols) ws.getColumn(i + 1).hidden = true
    for (const i of sheet.hiddenRows) ws.getRow(i + 1).hidden = true
    for (const [i, sid] of sheet.colStyles) ws.getColumn(i + 1).style = toExcelStyle(wb.styles.get(sid), wb.props)
    for (const [i, sid] of sheet.rowStyles) ws.getRow(i + 1).style = toExcelStyle(wb.styles.get(sid), wb.props)
    for (const [i, level] of outlineLevels(p.rowGroups)) ws.getRow(i + 1).outlineLevel = level
    for (const [i, level] of outlineLevels(p.colGroups)) ws.getColumn(i + 1).outlineLevel = level
    const outline = outlineToFile(sheet)
    if (outline.rows.max) ws.properties.outlineLevelRow = outline.rows.max
    if (outline.cols.max) ws.properties.outlineLevelCol = outline.cols.max
    if (p.summaryAbove || p.summaryLeft) ws.properties.outlineProperties = { summaryBelow: !p.summaryAbove, summaryRight: !p.summaryLeft }
    for (const i of outline.rows.marked) ws.getRow(i + 1)
    // ExcelJS otherwise omits empty rows containing only hidden/style/outline.
    for (const row of ws._rows) if (row && !row.height && (row.hidden || row.outlineLevel || outline.rows.marked.has(row.number - 1) || Object.keys(row.style).length)) row.height = p.defaultRowHeight * 3 / 4
    // Large sheets: no ExcelJS cell objects (they need ~1 KB each and ran out of memory at 4M
    // cells). Capture a consistent snapshot now; <sheetData> is streamed after writeBuffer.
    const isHost = !!host?.hostSheets.has(sheet.id)
    const big = isHost || sheet.cells.size > exportLimits.largeSheetCells
    if (isHost) hostSet.add(sheet)
    else if (big) bigSheets.set(sheet, snapshotCells(sheet))
    if (!big) for (const [key, cell] of sheet.cells) {
      const a = keyToAddress(key), c = ws.getCell(a.row + 1, a.col + 1)
      let formula = cell.formula
      if (formula !== undefined && !cell.arrayRange) {
        const w = write(formula, sheet.id)
        formula = w.text
        if (w.dynamic) dynamicCells.set(sheet, (dynamicCells.get(sheet) ?? new Set()).add(formatAddress(a)))
      }
      c.value = formula !== undefined ? { formula: excelFormula(formula), result: excelValue(cell.value, true) ?? undefined, ...(cell.arrayRange ? { shareType: 'array', ref: formatRange(cell.arrayRange) } : {}) } : excelValue(cell.value)
      c.style = excelStyle(sheet.styleIdAt(a.row, a.col))
    }
    for (const [key, note] of sheet.comments) {
      const a = keyToAddress(key)
      ws.getCell(a.row + 1, a.col + 1).note = { texts: [{ font: { ...NOTE_FONT, family: 2, color: { indexed: 81 } }, text: encodeXString(note.text) }], author: encodeXString(note.author ?? 'Mythra Ledger') }
    }
    if (!big) for (const [key, link] of sheet.hyperlinks) {
      const a = keyToAddress(key), c = ws.getCell(a.row + 1, a.col + 1)
      if (!sheet.getCell(a.row, a.col)?.formula) c.value = { text: c.value === null ? encodeXString(link.target) : String(scalar(c.value)), hyperlink: link.target, tooltip: link.tooltip }
    }
    for (const merge of p.merges) ws.mergeCells(formatRange(merge))
    for (const cf of p.conditionalFormats) ws.addConditionalFormatting({ ref: cf.ranges.map(formatRange).join(' '), rules: cf.rules.map((r, i) => ({ ...ruleToExcel(r, formatRange(cf.ranges[0])), priority: cf.priority + i, stopIfTrue: cf.stopIfTrue })) })
    for (const dv of p.dataValidations) for (const range of dv.ranges) ws.dataValidations.add(formatRange(range), { type: dv.type === 'any' ? 'none' : dv.type, operator: dv.operator, formulae: dv.formulas.map(f => dv.type === 'list' ? listSourceToFile(f.trim().startsWith('=') ? ruleFormulaToFile(f.trim()) : f) : /^-?\d+(\.\d+)?$/.test(f) ? Number(f) : ruleFormulaToFile(f).replace(/^=/, '')), allowBlank: dv.allowBlank, showErrorMessage: dv.showErrorAlert !== false, error: dv.errorMessage, errorTitle: dv.errorTitle, errorStyle: dv.errorStyle, showInputMessage: !!dv.prompt, promptTitle: dv.promptTitle, prompt: dv.prompt })
    if (p.autoFilter) ws.autoFilter = formatRange(p.autoFilter.range)
    for (const t of p.tables) {
      // The library only registers the part (with one data row, and without a total row, whose cells
      // it would overwrite); tableXml writes it below.
      const start = t.range.start, row = start.row + (t.headerRow ? 1 : 0)
      const first = Array.from({ length: t.range.end.col - start.col + 1 }, (_, c) => (big ? null : ws.getCell(row + 1, start.col + c + 1).value))
      tableRefs.set(t.name, t)
      ws.addTable({ name: t.name, ref: formatAddress(start), headerRow: t.headerRow, totalsRow: false, columns: t.columns.map(c => ({ name: c.name })), rows: [first], style: {} })
    }
    if (p.print) {
      const q = p.print
      ws.pageSetup = excelPageSetup(q, ws.pageSetup)
      ws.headerFooter = excelHeaderFooter(q)
    }
    const imageMeta: { hash: string; z?: number; name?: string; alt?: string }[] = []
    for (const image of p.images) {
      const match = /^data:image\/(png|jpeg|jpg|gif);base64,/.exec(image.src)
      if (!match) continue
      imageMeta.push({ hash: fingerprint(image.src.slice(image.src.indexOf(',') + 1)), z: image.z, name: image.name, alt: image.alt })
      const id = x.addImage({ base64: image.src, extension: match[1] === 'jpg' ? 'jpeg' : match[1] })
      const anchor = (a: typeof image.anchor.from) => ({ nativeCol: a.col, nativeRow: a.row, nativeColOff: Math.round((a.dx ?? 0) * 9525), nativeRowOff: Math.round((a.dy ?? 0) * 9525) })
      ws.addImage(id, { tl: anchor(image.anchor.from), br: anchor(image.anchor.to), editAs: 'twoCell' })
    }
    const unsupported: Partial<SheetProps> = { charts: p.charts, rowGroups: p.rowGroups, colGroups: p.colGroups, dataValidations: p.dataValidations, tables: p.tables, conditionalFormats: p.conditionalFormats, print: p.print }
    if (p.autoFilter) unsupported.autoFilter = p.autoFilter
    // PivotTable reports are written as values; the definition rides in the sidecar (source by sheet name).
    if (p.pivots?.length) (unsupported as Xml).pivots = p.pivots.map((pv) => ({ ...clone(pv), source: { ...clone(pv.source), sheetId: wb.getSheet(pv.source.sheetId)?.name ?? '' } }))
    imageZOf.set(sheet, imageMeta.map(m => m.z))
    meta.sheets[sheet.name] = { props: unsupported, comments: sidecarNotes(sheet), links: [...sheet.hyperlinks], native: nativeExtras.get(sheet), ...(imageMeta.some(m => m.z !== undefined || m.name || m.alt) ? { imageMeta } : {}) }
  }
  // Range names are native; formula/scoped names are retained in the sidecar.
  for (const n of wb.names) if (!n.scopeSheetId && /!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?$/i.test(n.formula)) x.definedNames.add(n.formula, n.name)
  let name = '_Cellar_Metadata', suffix = 1
  while (x.getWorksheet(name)) name = `_Cellar_Metadata_${suffix++}`
  const sidecar = x.addWorksheet(name, { state: 'veryHidden' })
  sidecar.getCell('A1').value = META_MARKER
  const json = JSON.stringify(meta)
  for (let i = 0; i < json.length; i += 30000) sidecar.getCell(2 + Math.floor(i / 30000), 1).value = json.slice(i, i + 30000)
  // Probe every interned style (a few dozen) rather than scanning 4M cells for the ones in use.
  const probeStyles = bigSheets.size || hostSet.size ? wb.styles.all().map((_, id) => id).filter(id => id) : []
  probeStyles.forEach((id, i) => { const c = sidecar.getCell(i + 1, 2); c.value = 0; c.style = excelStyle(id) })
  const output = await openXml(new Uint8Array(await x.xlsx.writeBuffer()))
  // style id -> cellXfs index, read back from the probe cells
  const xfOf = new Map<number, number>([[0, 0]])
  if (probeStyles.length) {
    const sidecarXml = await output.zip.file(output.sheets.find(s => s.name === name)!.path)!.async('string')
    for (const m of sidecarXml.matchAll(/<c\b[^>]*\br="B(\d+)"[^>]*>/g)) {
      const id = probeStyles[Number(m[1]) - 1]
      if (id !== undefined) xfOf.set(id, Number(/\bs="(\d+)"/.exec(m[0])?.[1] ?? 0))
    }
  }
  const stylesPath = 'xl/styles.xml', nativeStyles = await output.zip.file(stylesPath)!.async('string')
  // Colours of filters and sorts are differential formats after the library's own.
  const filterDxfs: string[] = []
  const firstDxf = elements(elements(nativeStyles, 'dxfs')[0]?.body ?? '', 'dxf').length
  const dxf: AddDxf = x => firstDxf + filterDxfs.push(x) - 1
  const filterXml = new Map(wb.sheets.map(s => [s, { autoFilter: s.props.autoFilter && autoFilterXml(s.props.autoFilter, dxf), sortState: s.props.sortState ? sortStateXml(s.props.sortState, dxf) : '' }]))
  for (const file of tableRefs.size ? output.zip.file(/^xl\/tables\/[^/]+\.xml$/) : []) {
    const attrs = attributes(/<table\b([^>]*)>/.exec(await file.async('string'))?.[1] ?? '')
    const t = tableRefs.get(attrs.name ?? '')
    if (t) output.zip.file(file.name, tableXml(t, Number(attrs.id), dxf, f => write(f, '')))
  }
  const finalStyles = addDxfs(nativeStyles, filterDxfs).replace(/(<fonts\b[^>]*>\s*)<font>[\s\S]*?<\/font>/, (_m, open: string) => open + defaultFontXml(wb.props.defaultFont))
  output.zip.file('xl/theme/theme1.xml', themeToXml(wb.theme))
  output.zip.file(stylesPath, finalStyles)
  const finalTables = (await Promise.all(output.zip.file(/^xl\/tables\/[^/]+\.xml$/).map(f => f.async('string')))).join('')
  let hasDynamic = false
  const nativeNames = wb.names.map(n => `<definedName name="${escapeXml(n.name)}"${n.scopeSheetId ? ` localSheetId="${wb.sheetIndex(n.scopeSheetId)}"` : ''}${n.comment ? ` comment="${escapeXml(n.comment)}"` : ''}${n.hidden ? ' hidden="1"' : ''}>${escapeXml(excelFormula(n.formula))}</definedName>`).join('')
  // One _xlnm.Print_Area per sheet listing every area of a multi-area print range.
  const builtins = printAreaNames(elements(output.workbook, 'definedName').filter(n => n.attrs.name.startsWith('_xlnm.')).map(n => n.source).join(''), wb.sheets.map(s => ({ name: s.name, print: s.props.print }))) + advancedFilterNames(wb)
  let bookXml = output.workbook.replace(/<definedNames\b[^>]*>[\s\S]*?<\/definedNames>/g, '').replace(/<definedNames\s*\/>/g, '')
  // Function replacers throughout: user text such as "$"&A1 escapes to $&quot;, i.e. contains
  // the special `$&` replacement pattern, which would splice in the matched XML.
  if (nativeNames || builtins) bookXml = bookXml.replace(/<calcPr\b|<\/workbook>/, m => `<definedNames>${nativeNames}${builtins}</definedNames>${m}`)
  const iteration = wb.props.iterativeCalc
  bookXml = bookXml.replace(/<calcPr\b[^>]*\/>/, `<calcPr calcId="171027" calcMode="${calcModeToFile(wb.props.calcMode)}" fullCalcOnLoad="${wb.props.calcMode === 'manual' ? 0 : 1}"${iteration ? ` iterate="${iteration.enabled ? 1 : 0}" iterateCount="${iteration.maxIterations}" iterateDelta="${iteration.maxChange}"` : ''}/>`)
  bookXml = withBookProtection(bookXml, wb.props)
  output.zip.file('xl/workbook.xml', bookXml)
  for (const entry of output.sheets) {
    const sheet = wb.getSheetByName(entry.name)
    if (!sheet || !entry.path) continue
    let xml = await output.zip.file(entry.path)!.async('string')
    // Hyperlinks are relationships, not cell values. ExcelJS's convenience
    // value coerces linked numbers to strings and cannot link formula cells.
    if (sheet.hyperlinks.size) {
      const relPath = entry.path.replace(/([^/]+)$/, '_rels/$1.rels')
      const oldRels = await output.zip.file(relPath)?.async('string') ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      let relationships = oldRels.replace(/<Relationship\b[^>]*Type="[^"]*\/hyperlink"[^>]*\/>/g, '')
      const links: string[] = [], rels: string[] = []
      let i = 0
      for (const [key, link] of sheet.hyperlinks) {
        const a = keyToAddress(key), ref = formatAddress(a), id = `rIdCellarLink${i++}`
        links.push(`<hyperlink ref="${ref}"${link.target.startsWith('#') ? ` location="${escapeXml(link.target.slice(1))}"` : ` r:id="${id}"`}${link.tooltip ? ` tooltip="${escapeXml(link.tooltip)}"` : ''}/>`)
        if (!link.target.startsWith('#')) rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXml(link.target)}" TargetMode="External"/>`)
      }
      relationships = relationships.replace('</Relationships>', () => rels.join('') + '</Relationships>')
      output.zip.file(relPath, relationships)
      const block = `<hyperlinks>${links.join('')}</hyperlinks>`
      if (/<hyperlinks\b/.test(xml)) xml = xml.replace(/<hyperlinks\b[^>]*>[\s\S]*?<\/hyperlinks>/, () => block)
      else xml = xml.replace(/<printOptions\b|<pageMargins\b|<pageSetup\b|<headerFooter\b|<drawing\b|<legacyDrawing\b|<tableParts\b|<extLst\b|<\/worksheet>/, m => block + m)
      xml = xml.replace(/<c\b([^>]*)>([\s\S]*?)<\/c>/g, (cellXml, attrs: string) => {
        const ref = /\br="([^"]+)"/.exec(attrs)?.[1], a = ref ? parseRange(ref)?.start : undefined
        if (!a || !sheet.hyperlinks.has(cellKey(a.row, a.col))) return cellXml
        const cell = sheet.getCell(a.row, a.col)
        if (!cell || cell.formula || typeof cell.value === 'string' || cell.value === null) return cellXml
        const type = isError(cell.value) ? 'e' : typeof cell.value === 'boolean' ? 'b' : 'n'
        const value = isError(cell.value) ? fileError(cell.value.code, false)! : typeof cell.value === 'boolean' ? Number(cell.value) : cell.value
        return `<c${attrs.replace(/\s+t="[^"]*"/, '')} t="${type}"><v>${escapeXml(value)}</v></c>`
      })
    }
    xml = xml.replace(/<dataValidation\b([^>]*?)(\/?>)/g, (tag, attrs: string, close: string) => {
      const ref = /\bsqref="([^"]*)"/.exec(attrs)?.[1]
      const dv = sheet.props.dataValidations.find(d => d.ranges.some(r => formatRange(r) === ref))
      return dv?.showDropdown === undefined ? tag : `<dataValidation${attrs} showDropDown="${dv.showDropdown ? 0 : 1}"${close}`
    })
    // ExcelJS takes the limits of dates for JavaScript dates; they are numbers and formulas like any other.
    xml = xml.replace(/(<dataValidation\b[^>]*\btype="date"[^>]*>)[\s\S]*?<\/dataValidation>/g, (whole, tag: string) => {
      const ref = /\bsqref="([^"]*)"/.exec(tag)?.[1]
      const dv = sheet.props.dataValidations.find(d => d.type === 'date' && d.ranges.some(r => formatRange(r) === ref))
      return dv ? `${tag}${dv.formulas.map((f, i) => `<formula${i + 1}>${escapeXml(ruleFormulaToFile(f).replace(/^=/, ''))}</formula${i + 1}>`).join('')}</dataValidation>` : whole
    })
    const original = nativeExtras.get(sheet)
    if (sheet.props.hidden && original?.state === 'veryHidden') bookXml = bookXml.replace(new RegExp(`(<sheet\\b[^>]*name="${escapeXml(sheet.name).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*state=")hidden("[^>]*>)`), '$1veryHidden$2')
    const locks = sheetProtectionXml(sheet.props)
    if (locks) xml = xml.replace(/<\/sheetData>|<sheetData\s*\/>/, m => m + locks)
    const dynamic = dynamicCells.get(sheet) ?? new Set<string>()
    const dynamicRanges: Record<string, string> = { ...knownSpills(wb, sheet) }
    const snap = bigSheets.get(sheet)
    const isHost = hostSet.has(sheet)
    if (isHost) {
      const d = host!.dynamicFor(sheet.id)
      for (const a of d.dynamic) dynamic.add(a)
      Object.assign(dynamicRanges, d.ranges)
      if (d.hasDynamic) hasDynamic = true
    }
    if (!snap && !isHost) for (const [key, cell] of sheet.cells) if (cell.spillParent) {
      const a = keyToAddress(key), parent = formatAddress(cell.spillParent), prior = dynamicRanges[parent] ? parseRange(dynamicRanges[parent]) : null
      dynamic.add(parent)
      dynamicRanges[parent] = formatRange({ start: cell.spillParent, end: { row: Math.max(a.row, prior?.end.row ?? a.row), col: Math.max(a.col, prior?.end.col ?? a.col) } })
    }
    if (dynamic.size && !snap && !isHost) xml = xml.replace(/<c\b([^>]*)>([\s\S]*?)<\/c>/g, (cellXml, attrs, body) => {
      const address = /\br="([^"]+)"/.exec(attrs)?.[1]
      if (!address || !dynamic.has(address) || !/<f\b/.test(body)) return cellXml
      hasDynamic = true
      const range = dynamicRanges[address] ?? address
      const formula = body.replace(/<f\b[^>]*>/, `<f t="array" ref="${escapeXml(range)}">`)
      return `<c${attrs} cm="1">${formula}</c>`
    })
    const tableCells = new Map<string, string>()
    if (!snap && !isHost) for (const [key, cell] of sheet.cells) {
      const at = cell.arrayRange && cell.formula ? formatAddress(keyToAddress(key)) : '', f = at && tableToFile(cell.formula!, formatRange(cell.arrayRange!), at)
      if (at && f !== undefined) tableCells.set(at, f)
    }
    if (tableCells.size) xml = xml.replace(/<c\b([^>]*)>([\s\S]*?)<\/c>/g, (cellXml, attrs, body) => {
      const f = tableCells.get(/\br="([^"]+)"/.exec(attrs)?.[1] ?? '')
      return f === undefined ? cellXml : `<c${attrs}>${body.replace(/<f\b[^>]*>[\s\S]*?<\/f>/, f)}</c>`
    })
    const { autoFilter: filter, sortState } = filterXml.get(sheet)!
    if (filter) {
      xml = xml.replace(/<autoFilter\b[^>]*(?:\/>|>[\s\S]*?<\/autoFilter>)/, () => filter)
    }
    xml = fixRowHeights(fixCollapsed(xml, sheet, pixelsToChars(sheet.props.defaultColWidth, digit)), sheet)
    if (sheet.bestFit.size) xml = xml.replace(/<col\b[^>]*\/>/g, col => {
      const a = attributes(col), out: string[] = []
      for (let i = Number(a.min); i <= Number(a.max); i++) out.push(col.replace(/\bmin="\d+"/, `min="${i}"`).replace(/\bmax="\d+"/, `max="${i}"`).replace('<col', sheet.bestFit.has(i - 1) ? '<col bestFit="1"' : '<col'))
      return Array.from({ length: Number(a.max) - Number(a.min) + 1 }, (_, i) => sheet.bestFit.has(Number(a.min) - 1 + i)).some(Boolean) ? out.join('') : col
    })
    let cfIndex = 0
    xml = xml.replace(/<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>/g, block => {
      const cf = sheet.props.conditionalFormats[cfIndex++]
      return cf?.stopIfTrue ? block.replace(/<cfRule\b/g, '<cfRule stopIfTrue="1"') : block
    })
    if (sheet.props.advancedFilter) xml = withFilterMode(xml)
    xml = spliceView(xml, sheet.props)
    xml = spliceSheetState(spliceBreaks(spliceHeaderFooterFlags(spliceCellComments(xml, sheet.props.print), sheet.props.print), sheet.props.print), sortState, watchesXml(sheet.props) + ignoredErrorsXml(sheet.props), scenariosXml(sheet.props))
    if (sheet.props.charts.length) {
      // Real DrawingML charts so Excel shows them; the sidecar keeps the full Cellar definition.
      const res = await writeSheetCharts(output.zip, entry.path, xml, wb, sheet.id, sheet.props.charts, imageZOf.get(sheet) ?? [], chartCounter)
      xml = res.xml
      const byId = new Map(res.written.map(w => [w.id, w]))
      meta.sheets[sheet.name].props.charts = sheet.props.charts.map(c => ({ ...clone(c), nativeName: byId.get(c.id)?.nativeName, nativeHash: byId.get(c.id)?.nativeHash }))
    }
    if (sheet.props.sparklines?.length) xml = writeSparklinesXml(xml, sheet.props.sparklines)
    if (isHost) {
      const sd = /<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/.exec(xml)!
      const nativeRows = nativeRowsFrom(sd[0])
      const head = xml.slice(0, sd.index), tail = xml.slice(sd.index + sd[0].length)
      host!.out.push({ sheetId: sheet.id, sheetName: sheet.name, path: entry.path, head, tail, xf: [...xfOf], nativeRows: [...nativeRows], dynamic: [...dynamic], dynamicRanges })
      chunked.set(entry.path, [])
      output.zip.file(entry.path, '')
      const sig = signatures(head + tail, finalTables, finalStyles, bookXml)
      sig.rowGroups = fingerprint(outlineRowSignature(nativeRows).join('|'))
      meta.sheets[sheet.name].signatures = sig
      continue
    }
    if (snap) {
      const sd = /<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/.exec(xml)!
      const data = await writeSheetData(snap, { xf: id => xfOf.get(id) ?? 0, nativeRows: nativeRowsFrom(sd[0]), formulaToFile: excelFormula, write: f => write(f, sheet.id), dynamicRanges, co: exportCo })
      bigSheets.delete(sheet)
      if (data.hasDynamic) hasDynamic = true
      const head = xml.slice(0, sd.index).replace(/<dimension\b[^>]*\/>/, `<dimension ref="${data.dimension}"/>`)
      const tail = xml.slice(sd.index + sd[0].length)
      const enc = new TextEncoder()
      chunked.set(entry.path, [enc.encode(head), ...data.parts, enc.encode(tail)])
      output.zip.file(entry.path, '')
      const sig = signatures(head + tail, finalTables, finalStyles, bookXml)
      sig.rowGroups = fingerprint(data.rowSignature.join('|'))
      meta.sheets[sheet.name].signatures = sig
      await exportCo.yieldNow()
      continue
    }
    const emptyDefaults: [number, number][] = []
    for (const [key, cell] of sheet.cells) if (cell.value === null && cell.formula === undefined && wb.styles.isExplicitDefault(cell.styleId)) { const a = keyToAddress(key); emptyDefaults.push([a.row, a.col]) }
    xml = injectEmptyCells(xml, emptyDefaults)
    output.zip.file(entry.path, xml)
    meta.sheets[sheet.name].signatures = signatures(xml, finalTables, finalStyles, bookXml)
  }
  // Rewrite sidecar as inline strings after signatures are known. This avoids
  // stale Cellar-only properties overwriting changes made later in Excel.
  const metaEntry = output.sheets.find(s => s.name === name)!
  const updatedJson = JSON.stringify(meta), rows: string[] = []
  const inline = (row: number, text: string) => `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(encodeXString(text))}</t></is></c></row>`
  rows.push(sidecarStart())
  splitString(updatedJson).forEach((text, i) => rows.push(inline(i + 2, text)))
  const metaXml = await output.zip.file(metaEntry.path)!.async('string')
  output.zip.file(metaEntry.path, metaXml.replace(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, () => `<sheetData>${rows.join('')}</sheetData>`))
  output.zip.file('xl/workbook.xml', bookXml)
  if (hasDynamic) {
    output.zip.file('xl/metadata.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>')
    const relsPath = 'xl/_rels/workbook.xml.rels'
    const rels = await output.zip.file(relsPath)!.async('string')
    output.zip.file(relsPath, rels.replace('</Relationships>', '<Relationship Id="rIdCellarMetadata" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>'))
    const types = await output.zip.file('[Content_Types].xml')!.async('string')
    output.zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>'))
  }
  const parts: XlsxPart[] = []
  for (const file of Object.values(output.zip.files) as Xml[]) {
    if (file.dir) continue
    const big = chunked.get(file.name)
    const hostSheet = host?.out.find(h => h.path === file.name)?.sheetId
    parts.push({ name: file.name, data: big ?? await file.async('uint8array'), ...(STORED_MEDIA.test(file.name) ? { store: true } : {}), ...(hostSheet ? { hostSheet } : {}) })
    if (big) await exportCo.yieldNow()
  }
  return applyFinal(parts, !!wb.props.final)
}

/**
 * List-validation sources. Cellar stores a reference/expression as `=A1:A5` and a literal list as
 * `Yes,No`; OOXML stores the reference without `=` and the literal as a quoted string `"Yes,No"`.
 */
export function listSourceFromFile(raw: string): string {
  const t = raw.trim()
  if (/^"[\s\S]*"$/.test(t)) return t.slice(1, -1).replace(/""/g, '"')
  return t.startsWith('=') ? t : '=' + t
}
export function listSourceToFile(source: string): string {
  const t = source.trim()
  if (t.startsWith('=')) return t.slice(1).trim()
  const literal = /^"[\s\S]*"$/.test(t) ? t.slice(1, -1).replace(/""/g, '"') : t
  return '"' + literal.replace(/"/g, '""') + '"'
}

/** Shared with the lean package writer (save/leanPackage.ts): sidecar and rule semantics. */
export { fingerprint, signatures, ruleToExcel, ruleFormulaToFile, clone as cloneJson }
export type { Metadata as SidecarMetadata }

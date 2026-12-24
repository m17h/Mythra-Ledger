/**
 * Native OOXML for tables, filter criteria and outlines: one reader and one writer, shared by both
 * import paths and both export paths.
 */
import type JSZip from 'jszip'
import { MAX_ROWS, formatAddress, formatRange, parseAddress, parseRange, type CellAddress, type RangeAddress } from '../model/address'
import { groupsFromFile, groupsToFile, outlineLevels } from '../model/outline'
import { isAutoHeight } from '../model/rowHeight'
import { lastDataRow } from '../model/tables'
import { newId, type Workbook } from '../model/workbook'
import { isError, type AutoFilter, type ColumnFilter, type DateGroup, type ErrorCheck, type IconRef, type SheetProps, type SortKey, type SortState, type TableDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import { fromFileFormula, toFileFormula } from '../engine/fileformat'
import type { FileFormula, ReadFormula } from './fileFormulas'
import { attributes, elements, escapeXml, unescapeXml } from './ooxml'
import { decodeXString, encodeXString } from './strings'
import { colorAttrs } from './colorXml'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

const on = (v: string | undefined, dflt = false) => (v === undefined ? dflt : v === '1' || v === 'true')

// ----- filter criteria --------------------------------------------------------

/**
 * Differential formats used by colour filters and sorts. `add` stores a <dxf> and returns its id;
 * `color` reads the colour an id stands for (null: no fill / automatic).
 */
export type AddDxf = (dxf: string) => number
export type DxfColors = (id: number, what: 'cell' | 'font' | 'sortFont') => string | null | undefined

/** Excel keeps the colour of a filter (font colours too) in the fill's foreground; a font SORT uses the font. */
const dxfFor = (what: 'cell' | 'font' | 'sortFont', color: string | undefined) =>
  what === 'sortFont'
    ? `<dxf><font>${color ? `<color ${colorAttrs(color)}/>` : '<color auto="1"/>'}</font></dxf>`
    : color
      ? `<dxf><fill><patternFill patternType="solid"><fgColor ${colorAttrs(color)}/><bgColor rgb="FFFFFFFF"/></patternFill></fill></dxf>`
      : what === 'font'
        ? '<dxf><fill><patternFill patternType="solid"><fgColor auto="1"/><bgColor indexed="65"/></patternFill></fill></dxf>'
        : '<dxf><fill><patternFill patternType="none"><fgColor indexed="64"/><bgColor indexed="65"/></patternFill></fill></dxf>'

/** The <dxfs> of styles.xml as colours; `colorOf` resolves a colour element's attributes (theme, indexed, rgb). */
export function dxfColors(stylesXml: string, colorOf: (attrs: Record<string, string>) => string | undefined): DxfColors {
  let list: string[] | undefined
  return (id, what) => {
    list ??= elements(elements(stylesXml, 'dxfs')[0]?.body ?? '', 'dxf').map((d) => d.body)
    const body = list[id]
    if (body === undefined) return undefined
    const font = elements(elements(body, 'font')[0]?.body ?? '', 'color')[0]?.attrs
    const pattern = elements(body, 'patternFill')[0]
    const fill = elements(pattern?.body ?? '', 'fgColor')[0]?.attrs ?? elements(pattern?.body ?? '', 'bgColor')[0]?.attrs
    const attrs = what === 'cell' ? fill : (what === 'font' ? fill ?? font : font ?? fill)
    if (!attrs || on(attrs.auto) || pattern?.attrs.patternType === 'none' || attrs.indexed === '64' || attrs.indexed === '65') return null
    return colorOf(attrs) ?? null
  }
}

/** Append differential formats to a styles.xml. */
export function addDxfs(stylesXml: string, dxfs: string[]): string {
  if (!dxfs.length) return stylesXml
  const el = elements(stylesXml, 'dxfs')[0]
  const all = `<dxfs count="${elements(el?.body ?? '', 'dxf').length + dxfs.length}">${el?.body ?? ''}${dxfs.join('')}</dxfs>`
  return el ? stylesXml.replace(el.source, () => all) : stylesXml.replace(/<tableStyles\b|<colors\b|<extLst\b|<\/styleSheet>/, (m) => all + m)
}

/** Icon sets that came with Excel 2010 live in the x14 namespace. */
const X14_ICONS = new Set(['3Stars', '3Triangles', '5Boxes'])
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const iconAttrs = (i: IconRef) => `iconSet="${escapeXml(i.set || '3Arrows')}"${i.id === undefined ? '' : ` iconId="${i.id}"`}`
const iconFrom = (a: Record<string, string>): IconRef => ({ set: a.iconSet ?? '3Arrows', ...(a.iconId === undefined ? {} : { id: Number(a.iconId) }) })

const GROUPING = ['second', 'minute', 'hour', 'day', 'month', 'year'] as const
const dateGroupXml = (g: DateGroup) =>
  `<dateGroupItem${[...GROUPING].reverse().map((k) => (g[k] === undefined ? '' : ` ${k}="${g[k]}"`)).join('')} dateTimeGrouping="${GROUPING.find((k) => g[k] !== undefined)}"/>`
function dateGroupFrom(a: Record<string, string>): DateGroup {
  const g: DateGroup = { year: Number(a.year) }
  for (const k of ['month', 'day', 'hour', 'minute', 'second'] as const) {
    if (a.dateTimeGrouping && GROUPING.indexOf(k) < GROUPING.indexOf(a.dateTimeGrouping as 'day')) break
    if (a[k] !== undefined) g[k] = Number(a[k])
  }
  return g
}

const wild = (s: string) => s.replace(/[~*?]/g, '~$&')
const unwild = (s: string) => s.replace(/~([~*?])/g, '$1')

/** Text conditions are wildcard patterns in files: "begins with a" is `equal "a*"`. */
function customToFile(c: { operator: string; value: string }): { op?: string; val: string } {
  const op = c.operator.replace(/^or:/, '')
  switch (op) {
    case 'equals':
    case 'equal': return { val: c.value }
    case 'beginsWith': return { val: `${wild(c.value)}*` }
    case 'endsWith': return { val: `*${wild(c.value)}` }
    case 'contains': return { val: `*${wild(c.value)}*` }
    case 'notContains': return { op: 'notEqual', val: `*${wild(c.value)}*` }
    default: return { op, val: c.value }
  }
}

function customFromFile(op: string | undefined, val: string): { operator: string; value: string } {
  const m = /^(\*?)((?:~[~*?]|[^~*?])*)(\*?)$/.exec(val)
  const text = m ? unwild(m[2]) : val
  if ((op === undefined || op === 'equal') && m && (m[1] || m[3])) return { operator: m[1] && m[3] ? 'contains' : m[1] ? 'endsWith' : 'beginsWith', value: text }
  if (op === 'notEqual' && m?.[1] && m[3]) return { operator: 'notContains', value: text }
  return { operator: op === undefined || op === 'equal' ? 'equals' : op, value: val }
}

/** <filterColumn> elements; `c0` is the sheet column of colId 0. */
export function filterColumnsXml(columns: AutoFilter['columns'], c0: number, dxf: AddDxf): string {
  return Object.entries(columns).map(([index, f]) => {
    let body = ''
    if (f.values || f.dateGroups?.length) {
      const texts = (f.values ?? []).map((v) => (isError(v) ? v.code : String(v ?? '')))
      body = `<filters${texts.includes('') ? ' blank="1"' : ''}>${texts.filter((t) => t !== '').map((t) => `<filter val="${escapeXml(encodeXString(t))}"/>`).join('')}${(f.dateGroups ?? []).map(dateGroupXml).join('')}</filters>`
    } else if (f.custom?.length) {
      const and = f.custom.length > 1 && !f.custom.some((c) => c.operator.startsWith('or:'))
      body = `<customFilters${and ? ' and="1"' : ''}>${f.custom.slice(0, 2).map((c) => { const x = customToFile(c); return `<customFilter${x.op ? ` operator="${escapeXml(x.op)}"` : ''} val="${escapeXml(encodeXString(x.val))}"/>` }).join('')}</customFilters>`
    } else if (f.top10) body = `<top10 top="${f.top10.top ? 1 : 0}" percent="${f.top10.percent ? 1 : 0}" val="${f.top10.value}"/>`
    else if (f.color) body = `<colorFilter dxfId="${dxf(dxfFor(f.color.by, f.color.color))}"${f.color.by === 'font' ? ' cellColor="0"' : ''}/>`
    else if (f.dynamic) body = `<dynamicFilter type="${escapeXml(f.dynamic.type)}"${f.dynamic.value === undefined ? '' : ` val="${f.dynamic.value}"`}${f.dynamic.maxValue === undefined ? '' : ` maxVal="${f.dynamic.maxValue}"`}/>`
    else if (f.icon) {
      body = X14_ICONS.has(f.icon.set)
        ? `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:x14="${X14}" Requires="x14"><x14:iconFilter ${iconAttrs(f.icon)}/></mc:Choice><mc:Fallback><customFilters><customFilter val=""/><customFilter operator="notEqual" val=" "/></customFilters></mc:Fallback></mc:AlternateContent>`
        : `<iconFilter ${iconAttrs(f.icon)}/>`
    }
    // Criteria we cannot apply are an empty entry: the preserved part has the real one.
    return `<filterColumn colId="${Number(index) - c0}"${body ? `>${body}</filterColumn>` : '/>'}`
  }).join('')
}

/** Criteria of an <autoFilter> body, keyed by `c0` + colId. */
export function filterColumnsFrom(body: string, c0: number, dxfs: DxfColors): AutoFilter['columns'] {
  const columns: AutoFilter['columns'] = {}
  // An extension holds a <filterColumn> of its own: read its criteria as part of the column around it.
  const flat = body.replace(/<(\/?)xlrd2:filterColumn\b/g, '<$1xlrd2:column')
  for (const col of elements(flat, 'filterColumn')) {
    if (!col.body.trim()) continue // only a hidden button, no criteria
    const out: ColumnFilter = {}
    const icon = elements(col.body, 'iconFilter')[0]
    const color = elements(col.body, 'colorFilter')[0]
    const dynamic = elements(col.body, 'dynamicFilter')[0]
    const custom = icon ? undefined : elements(col.body, 'customFilters')[0]
    const top = elements(col.body, 'top10')[0]?.attrs
    if (icon) out.icon = iconFrom(icon.attrs)
    if (color) {
      const by = on(color.attrs.cellColor, true) ? 'cell' : 'font'
      const c = dxfs(Number(color.attrs.dxfId), by)
      out.color = { by, ...(c ? { color: c } : {}) }
    }
    if (dynamic?.attrs.type && dynamic.attrs.type !== 'null') {
      const { type, val, maxVal } = dynamic.attrs
      out.dynamic = { type, ...(val === undefined ? {} : { value: Number(val) }), ...(maxVal === undefined ? {} : { maxValue: Number(maxVal) }) }
    }
    if (custom) {
      const items = elements(custom.body, 'customFilter').map((c) => customFromFile(c.attrs.operator, decodeXString(c.attrs.val ?? '')))
      out.custom = items.length > 1 && !on(custom.attrs.and) ? items.map((c) => ({ ...c, operator: `or:${c.operator}` })) : items
    }
    if (top) out.top10 = { top: on(top.top, true), percent: on(top.percent), value: Number(top.val) }
    for (const list of elements(col.body, 'filters')) {
      const values = elements(list.body, 'filter').map((c) => decodeXString(c.attrs.val ?? ''))
      if (on(list.attrs.blank)) values.push('')
      const groups = elements(list.body, 'dateGroupItem').map((g) => dateGroupFrom(g.attrs))
      if (values.length) out.values = values
      if (groups.length) out.dateGroups = groups
    }
    columns[c0 + Number(col.attrs.colId)] = out
  }
  return columns
}

/** <sortState>. The keys' `col` is a row index when `byRow` (left to right). */
function sortXml(sort: SortKey[] | undefined, range: RangeAddress, dxf: AddDxf, o: { caseSensitive?: boolean; byRow?: boolean } = {}): string {
  if (!sort?.length) return ''
  const conditions = sort.map((s) => {
    const ref = o.byRow ? { start: { row: s.col, col: range.start.col }, end: { row: s.col, col: range.end.col } } : { start: { row: range.start.row, col: s.col }, end: { row: range.end.row, col: s.col } }
    let a = s.descending ? ' descending="1"' : ''
    let tail = ''
    if (s.by === 'cellColor' || s.by === 'fontColor') {
      a += ` sortBy="${s.by}"`
      tail = ` dxfId="${dxf(dxfFor(s.by === 'cellColor' ? 'cell' : 'sortFont', s.color))}"`
    } else if (s.by === 'icon') {
      a += ' sortBy="icon"'
      tail = ` ${iconAttrs(s.icon ?? { set: '3Arrows' })}`
    } else if (s.customList) tail = ` customList="${escapeXml(s.customList)}"`
    const icon2010 = s.by === 'icon' && X14_ICONS.has(s.icon?.set ?? '')
    // The base schema has no 2010 icon sets: older programs sort by the value, which icons follow.
    return icon2010
      ? `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:x14="${X14}" Requires="x14"><x14:sortCondition${a} ref="${formatRange(ref)}"${tail}/></mc:Choice><mc:Fallback><sortCondition${s.descending ? '' : ' descending="1"'} ref="${formatRange(ref)}"/></mc:Fallback></mc:AlternateContent>`
      : `<sortCondition${a} ref="${formatRange(ref)}"${tail}/>`
  })
  return `<sortState${o.byRow ? ' columnSort="1"' : ''}${o.caseSensitive ? ' caseSensitive="1"' : ''} ref="${formatRange(range)}">${conditions.join('')}</sortState>`
}

function sortFrom(xml: string, dxfs: DxfColors): SortState | undefined {
  const el = elements(xml, 'sortState')[0]
  const range = el && parseRange(el.attrs.ref ?? '')
  if (!range) return undefined
  const leftToRight = on(el.attrs.columnSort)
  const keys = elements(el.body.replace(/<((?:[\w.-]+:)?Fallback)\b[^>]*>[\s\S]*?<\/\1>/g, ''), 'sortCondition').flatMap((s): SortKey[] => {
    const r = parseRange(s.attrs.ref ?? '')
    if (!r) return []
    const key: SortKey = { col: leftToRight ? r.start.row : r.start.col, descending: on(s.attrs.descending) }
    const by = s.attrs.sortBy
    if (by === 'cellColor' || by === 'fontColor') {
      const c = dxfs(Number(s.attrs.dxfId), by === 'cellColor' ? 'cell' : 'sortFont')
      return [{ ...key, by, ...(c ? { color: c } : {}) }]
    }
    if (by === 'icon') return [{ ...key, by, icon: iconFrom(s.attrs) }]
    return [s.attrs.customList ? { ...key, customList: s.attrs.customList } : key]
  })
  return keys.length ? { range, keys, ...(on(el.attrs.caseSensitive) ? { caseSensitive: true } : {}), ...(leftToRight ? { leftToRight } : {}) } : undefined
}
const filterSort = (s: SortState | undefined) => (s ? { sort: s.keys, ...(s.caseSensitive ? { sortCaseSensitive: true } : {}) } : {})

/** The sheet's own <autoFilter>. */
export function autoFilterXml(f: AutoFilter, dxf: AddDxf): string {
  return `<autoFilter ref="${formatRange(f.range)}">${filterColumnsXml(f.columns, f.range.start.col, dxf)}${sortXml(f.sort, f.range, dxf, { caseSensitive: f.sortCaseSensitive })}</autoFilter>`
}

export function autoFilterFrom(sheetXml: string, dxfs: DxfColors): AutoFilter | undefined {
  const el = elements(sheetXml, 'autoFilter')[0]
  const range = el && parseRange(el.attrs.ref ?? '')
  if (!range) return undefined
  return { range, columns: filterColumnsFrom(el.body, range.start.col, dxfs), ...filterSort(sortFrom(el.body, dxfs)) }
}

/** The sheet's <sortState> (a sorted range without a filter). */
export const sortStateXml = (s: SortState, dxf: AddDxf): string => sortXml(s.keys, s.range, dxf, { caseSensitive: s.caseSensitive, byRow: s.leftToRight })
export const sortStateFrom = (sheetXml: string, dxfs: DxfColors): SortState | undefined =>
  sheetXml.includes('sortState') ? sortFrom(sheetXml.replace(/<((?:[\w.-]+:)?autoFilter)\b[^>]*[^/>]>[\s\S]*?<\/\1>/g, ''), dxfs) : undefined

// ----- ignored errors -------------------------------------------------------------

const CHECKS: readonly ErrorCheck[] = ['evalError', 'twoDigitTextYear', 'numberStoredAsText', 'formula', 'formulaRange', 'unlockedFormula', 'emptyCellReference', 'listDataValidation', 'calculatedColumn']

export function ignoredErrorsXml(p: Pick<SheetProps, 'ignoredErrors'>): string {
  const items = (p.ignoredErrors ?? []).filter((e) => e.ranges.length && e.checks.length)
  return items.length ? `<ignoredErrors>${items.map((e) => `<ignoredError sqref="${e.ranges.map(formatRange).join(' ')}"${e.checks.map((c) => ` ${c}="1"`).join('')}/>`).join('')}</ignoredErrors>` : ''
}

export function ignoredErrorsFrom(sheetXml: string): SheetProps['ignoredErrors'] {
  if (!sheetXml.includes('ignoredError')) return undefined
  const list = elements(sheetXml, 'ignoredError').flatMap((e) => {
    const ranges = (e.attrs.sqref ?? '').split(/\s+/).map(parseRange).filter((r): r is RangeAddress => !!r)
    const checks = CHECKS.filter((c) => on(e.attrs[c]))
    return ranges.length && checks.length ? [{ ranges, checks: [...checks] }] : []
  })
  return list.length ? list : undefined
}

export function watchesXml(p: Pick<SheetProps, 'watches'>): string {
  return p.watches?.length ? `<cellWatches>${p.watches.map((w) => `<cellWatch r="${formatAddress(w)}"/>`).join('')}</cellWatches>` : ''
}

export function watchesFrom(sheetXml: string): SheetProps['watches'] {
  if (!sheetXml.includes('cellWatch')) return undefined
  const list = elements(sheetXml, 'cellWatch').map((e) => parseAddress(e.attrs.r ?? '')).filter((a): a is CellAddress => !!a)
  return list.length ? list : undefined
}

/** Put a finished <sortState> and <cellWatches> / <ignoredErrors> into a worksheet that lacks them, at their place in the schema order. */
export function spliceSheetState(xml: string, sortState: string, ignoredErrors: string, scenarios = ''): string {
  const data = /<\/sheetData>|<sheetData\s*\/>/.exec(xml)?.index ?? 0
  const put = (text: string, before: RegExp) => {
    const m = before.exec(xml.slice(data))
    if (!text || !m) return
    xml = xml.slice(0, data + m.index) + text + xml.slice(data + m.index)
  }
  put(scenarios, /<(?:autoFilter|sortState|dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/)
  put(sortState, /<(?:dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/)
  put(ignoredErrors, /<(?:smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/)
  return xml
}

// ----- table parts --------------------------------------------------------------

/** A formula without "=" as files want it. */
const toFile = (f: string) => escapeXml(encodeXString(toFileFormula(f)))
const fromFile = (xml: string, read: ReadFormula) => read(decodeXString(unescapeXml(xml)).replace(/^\s*=/, ''))
/** Line breaks in column names are written as _x000a_ (attributes would lose them). */
const nameAttr = (s: string) => escapeXml(encodeXString(s).replace(/\n/g, '_x000a_').replace(/\t/g, '_x0009_'))

/** `write`: formulas as ordinary ones or dynamic arrays (fileFormulas.ts). */
export function tableXml(t: TableDef, id: number, dxf: AddDxf, write: (formula: string) => FileFormula): string {
  const formula = (tag: string, f: string) => {
    const w = write(f.replace(/^\s*=/, ''))
    return `<${tag}${w.dynamic ? ' array="1"' : ''}>${toFile(w.text)}</${tag}>`
  }
  const c0 = t.range.start.col
  const cols = t.columns.map((c, i) => {
    let a = ` id="${i + 1}" name="${nameAttr(c.name)}"`
    let body = ''
    if (c.calculatedFormula) body += formula('calculatedColumnFormula', c.calculatedFormula)
    if (c.totalsFormula) {
      a += ' totalsRowFunction="custom"'
      body += formula('totalsRowFormula', c.totalsFormula)
    } else if (c.totalsFunction && c.totalsFunction !== 'none' && c.totalsFunction !== 'custom') a += ` totalsRowFunction="${escapeXml(c.totalsFunction)}"`
    else if (c.totalsLabel) a += ` totalsRowLabel="${nameAttr(c.totalsLabel)}"`
    return `<tableColumn${a}${body ? `>${body}</tableColumn>` : '/>'}`
  }).join('')
  const flag = (v: boolean | undefined) => (v ? 1 : 0)
  const styleName = t.styleName ?? 'TableStyleMedium2'
  const style = `<tableStyleInfo${styleName ? ` name="${escapeXml(styleName)}"` : ''} showFirstColumn="${flag(t.showFirstColumn)}" showLastColumn="${flag(t.showLastColumn)}" showRowStripes="${flag(t.showBandedRows)}" showColumnStripes="${flag(t.showBandedColumns)}"/>`
  const header = t.headerRow !== false
  const filterRange = { start: t.range.start, end: { row: Math.max(t.range.start.row, lastDataRow(t)), col: t.range.end.col } }
  let filter = ''
  if (header && t.filterButton !== false) {
    const criteria = filterColumnsXml(t.filter?.columns ?? {}, 0, dxf)
    filter = criteria ? `<autoFilter ref="${formatRange(filterRange)}">${criteria}</autoFilter>` : `<autoFilter ref="${formatRange(filterRange)}"/>`
  }
  // Table sort conditions cover the data rows only and stand beside the filter.
  const first = filterRange.start.row + (header ? 1 : 0)
  if (t.filter?.sort?.length && filterRange.end.row >= first)
    filter += sortXml(t.filter.sort.map((s) => ({ ...s, col: s.col + c0 })), { start: { row: first, col: c0 }, end: filterRange.end }, dxf, { caseSensitive: t.filter.sortCaseSensitive })
  return `${HEAD}<table xmlns="${MAIN}" id="${id}" name="${escapeXml(t.name)}" displayName="${escapeXml(t.name)}" ref="${formatRange(t.range)}" headerRowCount="${header ? 1 : 0}"${t.totalsRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${filter}<tableColumns count="${t.columns.length}">${cols}</tableColumns>${style}</table>`
}

/** Read one xl/tables/tableN.xml; null when it is not a usable table. */
export function tableFrom(xml: string, dxfs: DxfColors, plain: ReadFormula = fromFileFormula): TableDef | null {
  const el = elements(xml, 'table')[0]
  if (!el) return null
  const a = el.attrs
  const range = parseRange(a.ref ?? '')
  const name = a.displayName ?? a.name
  if (!range || !name) return null
  const c0 = range.start.col
  const columns = elements(elements(el.body, 'tableColumns')[0]?.body ?? '', 'tableColumn').map((c) => {
    const out: TableDef['columns'][number] = { name: decodeXString(c.attrs.name ?? '') }
    const calc = elements(c.body, 'calculatedColumnFormula')[0]
    const totals = elements(c.body, 'totalsRowFormula')[0]
    if (c.attrs.totalsRowFunction && c.attrs.totalsRowFunction !== 'none') out.totalsFunction = c.attrs.totalsRowFunction
    if (totals) out.totalsFormula = fromFile(totals.body, on(totals.attrs.array) ? fromFileFormula : plain)
    if (c.attrs.totalsRowLabel) out.totalsLabel = decodeXString(c.attrs.totalsRowLabel)
    if (calc) out.calculatedFormula = fromFile(calc.body, on(calc.attrs.array) ? fromFileFormula : plain)
    return out
  })
  if (columns.length !== range.end.col - range.start.col + 1) return null
  const style = attributes(/<(?:[\w.-]+:)?tableStyleInfo\b([^>]*)>/.exec(el.body)?.[1] ?? '')
  const t: TableDef = {
    id: newId('table'),
    name,
    range,
    columns,
    headerRow: a.headerRowCount === undefined || Number(a.headerRowCount) > 0,
    totalsRow: Number(a.totalsRowCount ?? 0) > 0,
    styleName: style.name ?? '',
    showBandedRows: on(style.showRowStripes),
    showBandedColumns: on(style.showColumnStripes),
    showFirstColumn: on(style.showFirstColumn),
    showLastColumn: on(style.showLastColumn)
  }
  const af = elements(el.body, 'autoFilter')[0]
  if (t.headerRow && !af) t.filterButton = false
  const state = sortFrom(el.body, dxfs)
  if (af || state) {
    const columns = af ? filterColumnsFrom(af.body, 0, dxfs) : {}
    if (Object.keys(columns).length || state) t.filter = { columns, ...filterSort(state && { ...state, keys: state.keys.map((s) => ({ ...s, col: s.col - c0 })) }) }
  }
  return t
}

// ----- outline ------------------------------------------------------------------

/** Outline attributes of one sheet for the writers (0-based lines). */
export function outlineToFile(sheet: Sheet) {
  const p = sheet.props
  return { rows: groupsToFile(p.rowGroups, !!p.summaryAbove, sheet.hiddenRows), cols: groupsToFile(p.colGroups, !!p.summaryLeft, sheet.hiddenCols) }
}

/** <outlinePr>; '' for Excel's defaults (summary rows below, summary columns right). */
export const outlinePrXml = (p: Pick<SheetProps, 'summaryAbove' | 'summaryLeft'>) =>
  p.summaryAbove || p.summaryLeft ? `<outlinePr${p.summaryAbove ? ' summaryBelow="0"' : ''}${p.summaryLeft ? ' summaryRight="0"' : ''}/>` : ''

/** Set the summary sides and turn the flat level runs an importer collected into groups with their collapsed state. */
/** Sheets whose rows are hidden unless the file lists them: `visible` = the rows it lists (0-based). */
export function hideOtherRows(wb: Workbook, sheet: Sheet, visible: number[]): void {
  const shown = new Set(visible), last = visible.reduce((a, b) => Math.max(a, b), -1)
  if (last < MAX_ROWS - 1) wb.setRowsHidden(sheet.id, last + 1, MAX_ROWS - 1, true)
  for (let r = 0; r < last; r++) if (!shown.has(r)) wb.setRowHidden(sheet.id, r, true)
}

export function readOutline(sheet: Sheet, sheetXml: string, markedRows?: ReadonlySet<number>): void {
  const p = sheet.props
  const pr = attributes(/<(?:[\w.-]+:)?outlinePr\b([^>]*)>/.exec(sheetXml.slice(0, sheetXml.indexOf('<sheetData') + 1 || undefined))?.[1] ?? '')
  if (pr.summaryBelow !== undefined && !on(pr.summaryBelow)) p.summaryAbove = true
  if (pr.summaryRight !== undefined && !on(pr.summaryRight)) p.summaryLeft = true
  if (p.rowGroups.length) {
    const marked = markedRows ?? new Set([...sheetXml.matchAll(/<(?:[\w.-]+:)?row\b([^>]*\scollapsed="(?:1|true)"[^>]*)>/g)].map((m) => Number(attributes(m[1]).r) - 1))
    p.rowGroups = groupsFromFile(outlineLevels(p.rowGroups), marked, sheet.hiddenRows, !!p.summaryAbove)
  }
  if (p.colGroups.length) {
    const marked = new Set<number>()
    for (const c of elements(sheetXml, 'col')) if (on(c.attrs.collapsed)) for (let i = Number(c.attrs.min) - 1; i < Number(c.attrs.max) && marked.size < 20_000; i++) marked.add(i)
    p.colGroups = groupsFromFile(outlineLevels(p.colGroups), marked, sheet.hiddenCols, !!p.summaryLeft)
  }
}

/**
 * The library writes `collapsed` on every grouped line; Excel wants it on the summary lines only.
 * `defaultWidth` (characters) is for summary columns that have no <col> of their own.
 */
export function fixCollapsed(xml: string, sheet: Sheet, defaultWidth: number): string {
  if (!sheet.props.rowGroups.length && !sheet.props.colGroups.length) return xml
  const { rows, cols } = outlineToFile(sheet)
  if (sheet.props.rowGroups.length) xml = xml.replace(/<row\b([^>]*?)(\/?)>/g, (_tag, a: string, close: string) => {
    const attrs = a.replace(/\s+collapsed="[^"]*"/, '')
    return `<row${attrs}${rows.marked.has(Number(/\br="(\d+)"/.exec(attrs)?.[1]) - 1) ? ' collapsed="1"' : ''}${close}>`
  })
  if (sheet.props.colGroups.length) {
    const el = /<cols>([\s\S]*?)<\/cols>/.exec(xml)
    const list = (el ? elements(el[1], 'col') : []).map((c) => {
      const { min, max, collapsed: _c, ...rest } = c.attrs
      return { min: Number(min), max: Number(max), rest, mark: false }
    })
    for (const m of cols.marked) {
      const n = m + 1
      const i = list.findIndex((c) => n >= c.min && n <= c.max)
      if (i < 0) list.push({ min: n, max: n, rest: { width: String(defaultWidth) }, mark: true })
      else {
        const c = list[i]
        list.splice(i, 1, ...(n > c.min ? [{ ...c, max: n - 1 }] : []), { ...c, min: n, max: n, mark: true }, ...(n < c.max ? [{ ...c, min: n + 1 }] : []))
      }
    }
    list.sort((a, b) => a.min - b.min)
    const text = `<cols>${list.map((c) => `<col min="${c.min}" max="${c.max}"${Object.entries(c.rest).map(([k, v]) => ` ${k}="${escapeXml(v)}"`).join('')}${c.mark ? ' collapsed="1"' : ''}/>`).join('')}</cols>`
    xml = el ? xml.replace(el[0], () => text) : xml.replace('<sheetData', () => `${text}<sheetData`)
  }
  return xml
}

/** The library says of every height that it was chosen by hand; only those that were stay so. */
export function fixRowHeights(xml: string, sheet: Sheet): string {
  return xml.replace(/<row\b[^>]*?\scustomHeight="1"[^>]*>/g, (tag) => (isAutoHeight(sheet.rowHeights.get(Number(/\br="(\d+)"/.exec(tag)?.[1]) - 1)) ? tag.replace(/\scustomHeight="1"/, '') : tag))
}
/** One-based rows of a file whose height was chosen by hand. */
export function rowsWithOwnHeight(sheetXml: string): Set<number> {
  const out = new Set<number>()
  let at = 0
  for (const m of sheetXml.matchAll(/<(?:[\w.-]+:)?row\b([^>]*)>/g)) {
    const r = /\sr="(\d+)"/.exec(m[1])
    at = r ? Number(r[1]) : at + 1
    if (/\scustomHeight="(?:1|true)"/.test(m[1])) out.add(at)
  }
  return out
}

/**
 * ExcelJS throws on most table filters (top 10, dates, colours, sort states). It only has to register
 * the part, so it gets one without criteria; `restore` puts the original back for our own reader.
 */
export async function hideTableFilters(zip: JSZip): Promise<{ changed: boolean; restore: () => void }> {
  const originals: [string, string][] = []
  for (const f of zip.file(/^xl\/tables\/[^/]+\.xml$/)) {
    const xml = await f.async('string')
    const plain = xml.replace(/<((?:[\w.-]+:)?autoFilter)\b([^>]*[^/>])>[\s\S]*?<\/\1>/, '<$1$2/>').replace(/<((?:[\w.-]+:)?sortState)\b[^>]*(?:\/>|>[\s\S]*?<\/\1>)/, '')
    if (plain === xml) continue
    originals.push([f.name, xml])
    zip.file(f.name, plain)
  }
  return { changed: originals.length > 0, restore: () => { for (const [name, xml] of originals) zip.file(name, xml) } }
}

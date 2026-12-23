/**
 * Native OOXML for tables, filter criteria and outlines: one reader and one writer, shared by both
 * import paths and both export paths.
 */
import type JSZip from 'jszip'
import { formatRange, parseRange, type RangeAddress } from '../model/address'
import { groupsFromFile, groupsToFile, outlineLevels } from '../model/outline'
import { lastDataRow } from '../model/tables'
import { newId } from '../model/workbook'
import { isError, type AutoFilter, type SheetProps, type TableDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import { fromFileFormula, toFileFormula } from '../engine/fileformat'
import { attributes, elements, escapeXml, unescapeXml } from './ooxml'
import { decodeXString, encodeXString } from './strings'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

const on = (v: string | undefined, dflt = false) => (v === undefined ? dflt : v === '1' || v === 'true')

// ----- filter criteria --------------------------------------------------------

type ColumnFilter = AutoFilter['columns'][number]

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
export function filterColumnsXml(columns: AutoFilter['columns'], c0: number): string {
  return Object.entries(columns).map(([index, f]) => {
    let body = ''
    if (f.values) {
      const texts = f.values.map((v) => (isError(v) ? v.code : String(v ?? '')))
      body = `<filters${texts.includes('') ? ' blank="1"' : ''}>${texts.filter((t) => t !== '').map((t) => `<filter val="${escapeXml(encodeXString(t))}"/>`).join('')}</filters>`
    } else if (f.custom?.length) {
      const and = f.custom.length > 1 && !f.custom.some((c) => c.operator.startsWith('or:'))
      body = `<customFilters${and ? ' and="1"' : ''}>${f.custom.slice(0, 2).map((c) => { const x = customToFile(c); return `<customFilter${x.op ? ` operator="${escapeXml(x.op)}"` : ''} val="${escapeXml(encodeXString(x.val))}"/>` }).join('')}</customFilters>`
    } else if (f.top10) body = `<top10 top="${f.top10.top ? 1 : 0}" percent="${f.top10.percent ? 1 : 0}" val="${f.top10.value}"/>`
    // Criteria we cannot apply (colours, date groups) are an empty entry: the preserved part has the real one.
    return `<filterColumn colId="${Number(index) - c0}"${body ? `>${body}</filterColumn>` : '/>'}`
  }).join('')
}

/** Criteria of an <autoFilter> body, keyed by `c0` + colId. */
export function filterColumnsFrom(body: string, c0: number): AutoFilter['columns'] {
  const columns: AutoFilter['columns'] = {}
  for (const col of elements(body, 'filterColumn')) {
    if (!col.body.trim()) continue // only a hidden button, no criteria
    const out: ColumnFilter = {}
    const custom = elements(col.body, 'customFilters')[0]
    const top = elements(col.body, 'top10')[0]?.attrs
    const list = elements(col.body, 'filters')[0]
    if (custom) {
      const items = elements(custom.body, 'customFilter').map((c) => customFromFile(c.attrs.operator, decodeXString(c.attrs.val ?? '')))
      out.custom = items.length > 1 && !on(custom.attrs.and) ? items.map((c) => ({ ...c, operator: `or:${c.operator}` })) : items
    }
    if (top) out.top10 = { top: on(top.top, true), percent: on(top.percent), value: Number(top.val) }
    if (list) {
      const values = elements(list.body, 'filter').map((c) => decodeXString(c.attrs.val ?? ''))
      if (on(list.attrs.blank)) values.push('')
      // dates grouped by year / month have no value list here
      if (values.length) out.values = values
    }
    columns[c0 + Number(col.attrs.colId)] = out
  }
  return columns
}

const sortXml = (sort: AutoFilter['sort'], range: RangeAddress): string =>
  !sort?.length ? '' : `<sortState ref="${formatRange(range)}">${sort.map((s) => `<sortCondition${s.descending ? ' descending="1"' : ''} ref="${formatRange({ start: { row: range.start.row, col: s.col }, end: { row: range.end.row, col: s.col } })}"/>`).join('')}</sortState>`

function sortFrom(xml: string): AutoFilter['sort'] {
  const list = elements(xml, 'sortCondition').flatMap((s) => {
    const r = parseRange(s.attrs.ref ?? '')
    return r ? [{ col: r.start.col, descending: on(s.attrs.descending) }] : []
  })
  return list.length ? list : undefined
}

/** The sheet's own <autoFilter>. */
export function autoFilterXml(f: AutoFilter): string {
  return `<autoFilter ref="${formatRange(f.range)}">${filterColumnsXml(f.columns, f.range.start.col)}${sortXml(f.sort, f.range)}</autoFilter>`
}

export function autoFilterFrom(sheetXml: string): AutoFilter | undefined {
  const el = elements(sheetXml, 'autoFilter')[0]
  const range = el && parseRange(el.attrs.ref ?? '')
  if (!range) return undefined
  const sort = sortFrom(el.body)
  return { range, columns: filterColumnsFrom(el.body, range.start.col), ...(sort ? { sort } : {}) }
}

// ----- table parts --------------------------------------------------------------

/** A formula without "=" as files want it. */
const toFile = (f: string) => escapeXml(encodeXString(toFileFormula(f.replace(/^\s*=/, ''))))
const fromFile = (xml: string) => fromFileFormula(decodeXString(unescapeXml(xml))).replace(/^\s*=/, '')
/** Line breaks in column names are written as _x000a_ (attributes would lose them). */
const nameAttr = (s: string) => escapeXml(encodeXString(s).replace(/\n/g, '_x000a_').replace(/\t/g, '_x0009_'))

export function tableXml(t: TableDef, id: number): string {
  const c0 = t.range.start.col
  const cols = t.columns.map((c, i) => {
    let a = ` id="${i + 1}" name="${nameAttr(c.name)}"`
    let body = ''
    if (c.calculatedFormula) body += `<calculatedColumnFormula>${toFile(c.calculatedFormula)}</calculatedColumnFormula>`
    if (c.totalsFormula) {
      a += ' totalsRowFunction="custom"'
      body += `<totalsRowFormula>${toFile(c.totalsFormula)}</totalsRowFormula>`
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
    const criteria = filterColumnsXml(t.filter?.columns ?? {}, 0)
    filter = criteria ? `<autoFilter ref="${formatRange(filterRange)}">${criteria}</autoFilter>` : `<autoFilter ref="${formatRange(filterRange)}"/>`
    // Table sort conditions cover the data rows only and stand beside the filter.
    if (t.filter?.sort?.length && filterRange.end.row > filterRange.start.row)
      filter += sortXml(t.filter.sort.map((s) => ({ ...s, col: s.col + c0 })), { start: { row: filterRange.start.row + 1, col: c0 }, end: filterRange.end })
  }
  return `${HEAD}<table xmlns="${MAIN}" id="${id}" name="${escapeXml(t.name)}" displayName="${escapeXml(t.name)}" ref="${formatRange(t.range)}" headerRowCount="${header ? 1 : 0}"${t.totalsRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${filter}<tableColumns count="${t.columns.length}">${cols}</tableColumns>${style}</table>`
}

/** Read one xl/tables/tableN.xml; null when it is not a usable table. */
export function tableFrom(xml: string): TableDef | null {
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
    if (totals) out.totalsFormula = fromFile(totals.body)
    if (c.attrs.totalsRowLabel) out.totalsLabel = decodeXString(c.attrs.totalsRowLabel)
    if (calc && !on(calc.attrs.array)) out.calculatedFormula = fromFile(calc.body)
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
  if (af) {
    const filterColumns = filterColumnsFrom(af.body, 0)
    const sort = sortFrom(el.body)?.map((s) => ({ ...s, col: s.col - c0 }))
    if (Object.keys(filterColumns).length || sort) t.filter = { columns: filterColumns, ...(sort ? { sort } : {}) }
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

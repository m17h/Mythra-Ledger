/** What a file, web answer, database or range holds, as the table a query starts with. */
import { MAX_COLS, parseSheetRange } from '../model/address'
import type { Sheet } from '../model/sheet'
import { tableDataRange } from '../model/tables'
import type { CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { isDateFormat, isTimeFormat } from '../format'
import { decodeCsvBytes } from '../io/csv'
import { importXlsxFast, inlineScan } from '../io/fastImport'
import { importXlsx } from '../io/xlsx'
import { convertForeign } from '../io/foreign'
import { fileKind } from '../io/foreign/detect'
import { htmlTables } from './html'
import { freeName } from './steps'
import { guessType, readDate, readNumber, toText } from './values'
import { QueryError, type CsvOptions, type FileContent, type QueryColumn, type QueryTable, type QueryType, type SheetItem, type Step } from './types'

const numbered = (n: number, type: QueryType): QueryColumn[] => Array.from({ length: n }, (_, i) => ({ name: `Column${i + 1}`, type }))
const unique = (names: string[]): string[] => { const out: string[] = []; names.forEach((n, i) => out.push(freeName(out, n === '' ? `Column${i + 1}` : n))); return out }
/** Rows of different length made one table. */
function square(rows: CellValue[][], type: QueryType): QueryTable {
  const width = rows.reduce((n, r) => Math.max(n, r.length), 0)
  if (width > MAX_COLS) throw new QueryError('The data has too many columns for a sheet.')
  for (const r of rows) while (r.length < width) r.push(null)
  return { columns: numbered(width, type), rows }
}

// ----- text files --------------------------------------------------------------

export function decodeText(bytes: Uint8Array, encoding?: string): string {
  if (!encoding) return decodeCsvBytes(bytes).replace(/^\ufeff/, '')
  try { return new TextDecoder(encoding).decode(bytes) } catch { throw new QueryError(`The encoding “${encoding}” is not known.`) }
}

export const DELIMITERS = [',', ';', '\t', '|', ':'] as const
/** The character that cuts the first lines into the same number of fields. */
export function findDelimiter(text: string): string {
  let best = ',', score = 0
  for (const d of [',', ';', '\t', '|']) {
    const n = fields(text, d, false, 25).map((r) => r.length)
    const first = n[0] ?? 1
    if (first < 2) continue
    const s = n.filter((x) => x === first).length / n.length * 1000 + first
    if (s > score) { best = d; score = s }
  }
  return best
}

/** Fields of delimited text. Quotation marks as Excel reads them; `limit`: no more rows than this. */
export function fields(text: string, delimiter: string, noQuotes = false, limit = Infinity): string[][] {
  const rows: string[][] = [], n = text.length, d0 = delimiter[0], dl = delimiter.length
  let i = 0
  if (!n) return rows
  while (i <= n && rows.length < limit) {
    const row: string[] = []
    for (;;) {
      let field = ''
      if (!noQuotes && text[i] === '"') {
        i++
        for (;;) {
          const q = text.indexOf('"', i)
          if (q < 0) { field += text.slice(i); i = n; break }
          field += text.slice(i, q)
          i = q + 1
          if (text[i] !== '"') break
          field += '"'
          i++
        }
      }
      const start = i
      while (i < n) { const c = text[i]; if (c === '\n' || c === '\r' || (c === d0 && (dl === 1 || text.startsWith(delimiter, i)))) break; i++ }
      row.push(start === 0 && i === n && !field ? text : field + text.slice(start, i))
      if (i < n && text[i] !== '\n' && text[i] !== '\r') { i += dl; continue }
      break
    }
    rows.push(row)
    if (i >= n) break
    if (text[i] === '\r' && text[i + 1] === '\n') i++
    i++
    if (i === n) break // the line end of the last line
  }
  return rows
}

function csvTable(bytes: Uint8Array, o: CsvOptions = {}): QueryTable {
  const text = decodeText(bytes, o.encoding)
  return square(fields(text, o.delimiter || findDelimiter(text), o.noQuotes), 'text')
}

// ----- workbooks -----------------------------------------------------------------

export async function openBook(bytes: Uint8Array): Promise<Workbook> {
  const kind = fileKind(bytes)
  if (kind === 'encrypted') throw new QueryError('The workbook is protected with a password.')
  const own = kind === 'unknown' ? undefined : (await convertForeign(bytes))?.bytes
  const data = own ?? bytes
  if (data[0] !== 0x50 || data[1] !== 0x4b) throw new QueryError('This is not a workbook.')
  return importXlsxFast(data.slice(), { scan: inlineScan }).catch(() => importXlsx(data))
}

/** Cells of a sheet, with the types their formats show. */
export function sheetTable(wb: Workbook, sheet: Sheet, range = sheet.usedRange() ?? null, headers = false): QueryTable {
  if (!range) return { columns: [], rows: [] }
  const width = range.end.col - range.start.col + 1, height = range.end.row - range.start.row + 1
  if (width * height > 20_000_000) throw new QueryError('The range is too big. Choose the cells that hold the data.')
  const rows: CellValue[][] = Array.from({ length: height }, () => new Array<CellValue>(width).fill(null))
  const formats = new Map<number, QueryType | null>(), dates = new Array<Set<QueryType | null>>(width)
  for (const [k, c] of sheet.cells) {
    const r = Math.floor(k / MAX_COLS) - range.start.row, col = (k % MAX_COLS) - range.start.col
    if (r < 0 || r >= height || col < 0 || col >= width || c.value === null) continue
    rows[r][col] = c.value
    if (typeof c.value !== 'number') continue
    const id = sheet.styleIdAt(r + range.start.row, col + range.start.col)
    if (!formats.has(id)) { const f = wb.styles.get(id).numberFormat; formats.set(id, isTimeFormat(f) ? 'time' : isDateFormat(f) ? 'datetime' : null) }
    ;(dates[col] ??= new Set()).add(formats.get(id)!)
  }
  let last = height
  while (last && rows[last - 1].every((v) => v === null)) last--
  rows.length = last
  const types = Array.from({ length: width }, (_, i): QueryType => {
    const seen = dates[i]
    if (!seen || seen.has(null)) return 'any'
    if (seen.size === 1 && seen.has('time')) return 'time'
    return rows.every((r) => typeof r[i] !== 'number' || Number.isInteger(r[i])) ? 'date' : 'datetime'
  })
  if (!headers) return { columns: types.map((type, i) => ({ name: `Column${i + 1}`, type })), rows }
  const [first = [], ...rest] = rows
  return { columns: unique(first.map((v, i) => toText(v, types[i]))).map((name, i) => ({ name, type: types[i] })), rows: rest }
}

/** A sheet, table, name or range of a workbook. */
export function bookTable(wb: Workbook, item: SheetItem | undefined, range?: string): QueryTable {
  const missing = (): never => { throw new QueryError(`“${item?.name ?? range}” was not found in the workbook.`) }
  const it = item ?? { kind: 'sheet' as const, name: (wb.sheets.find((s) => !s.props.hidden && !s.props.chartSheet) ?? wb.sheets[0]).name }
  if (it.kind === 'table') {
    for (const s of wb.sheets) for (const t of s.props.tables) if (t.name.toLowerCase() === it.name.toLowerCase()) {
      const data = tableDataRange(t), columns = t.columns.map((c) => c.name)
      const body = data ? sheetTable(wb, s, data) : { columns: numbered(columns.length, 'any'), rows: [] }
      return { columns: unique(columns).map((name, i) => ({ name, type: body.columns[i]?.type ?? 'any' })), rows: body.rows }
    }
    return missing()
  }
  if (it.kind === 'name') {
    const n = wb.names.find((x) => x.name.toLowerCase() === it.name.toLowerCase() && !x.scopeSheetId) ?? wb.names.find((x) => x.name.toLowerCase() === it.name.toLowerCase())
    const p = n && parseSheetRange(n.formula.replace(/^=/, '').replace(/\$/g, '')), s = p?.sheet ? wb.getSheetByName(p.sheet) : undefined
    return p && s ? sheetTable(wb, s, p.range) : missing()
  }
  const s = wb.getSheetByName(it.name)
  if (!s) return missing()
  const p = range ? parseSheetRange(range.replace(/\$/g, '')) : null
  if (range && !p) throw new QueryError(`“${range}” is not a valid range.`)
  return sheetTable(wb, s, p?.range)
}

/** "Table1", a name, or "Sheet1!A1:C9" of the workbook the query is in. */
export function ownTable(wb: Workbook, ref: string): QueryTable {
  const lower = ref.trim().toLowerCase()
  if (wb.sheets.some((s) => s.props.tables.some((t) => t.name.toLowerCase() === lower))) return bookTable(wb, { kind: 'table', name: ref.trim() })
  if (wb.names.some((n) => n.name.toLowerCase() === lower)) return bookTable(wb, { kind: 'name', name: ref.trim() })
  const p = parseSheetRange(ref.trim().replace(/\$/g, '')), s = p?.sheet ? wb.getSheetByName(p.sheet) : undefined
  if (!p || !s) throw new QueryError(`“${ref}” is no table, name or range of this workbook.`)
  return sheetTable(wb, s, p.range)
}

// ----- JSON -------------------------------------------------------------------------

type Json = null | boolean | number | string | Json[] | { [k: string]: Json }
const isRecord = (v: Json): v is { [k: string]: Json } => typeof v === 'object' && v !== null && !Array.isArray(v)

function parseJson(bytes: Uint8Array): Json {
  try { return JSON.parse(decodeText(bytes)) as Json } catch {
    // one value per line, as many logs and exports are written
    const lines = decodeText(bytes).split(/\r?\n/).filter((l) => l.trim())
    try { if (lines.length > 1) return lines.map((l) => JSON.parse(l) as Json) } catch { /* below */ }
    throw new QueryError('The data is not valid JSON.')
  }
}
function follow(v: Json, path: (string | number)[]): Json {
  for (const p of path) {
    const next = Array.isArray(v) ? v[Number(p)] : isRecord(v) ? v[p] : undefined
    if (next === undefined) throw new QueryError(`“${path.join('.')}” was not found in the data.`)
    v = next
  }
  return v
}
const scalar = (v: Json): CellValue => (v === null || typeof v !== 'object' ? v : JSON.stringify(v))

/** The columns a list of records has, as paths; records inside records give "a.b". */
export function jsonColumns(rows: Json[]): string[][] {
  const found = new Map<string, string[]>()
  const visit = (v: { [k: string]: Json }, path: string[]) => {
    for (const [k, x] of Object.entries(v)) {
      const p = [...path, k]
      if (isRecord(x) && p.length < 8 && Object.keys(x).length) visit(x, p)
      else if (!found.has(JSON.stringify(p))) found.set(JSON.stringify(p), p)
    }
    if (found.size > MAX_COLS) throw new QueryError('The data has too many columns for a sheet.')
  }
  for (const r of rows) if (isRecord(r)) visit(r, [])
  // A value that is a record in some rows only appears as its parts.
  const all = [...found.values()]
  return all.filter((p) => !all.some((q) => q.length > p.length && p.every((x, i) => q[i] === x)))
}

function jsonTable(bytes: Uint8Array, path: (string | number)[] = [], columns?: string[][]): QueryTable {
  const v = follow(parseJson(bytes), path)
  if (isRecord(v)) return { columns: [{ name: 'Name', type: 'text' }, { name: 'Value', type: 'any' }], rows: Object.entries(v).map(([k, x]) => [k, scalar(x)]) }
  if (!Array.isArray(v)) return { columns: [{ name: 'Value', type: 'any' }], rows: [[scalar(v)]] }
  if (v.length && v.every(Array.isArray)) return square(v.map((r) => (r as Json[]).map(scalar)), 'any')
  if (!v.some(isRecord)) return { columns: [{ name: 'Column1', type: 'any' }], rows: v.map((x) => [scalar(x)]) }
  const cols = columns ?? jsonColumns(v), names = unique(cols.map((p) => p.join('.')))
  return {
    columns: names.map((name) => ({ name, type: 'any' })),
    rows: v.map((r) => cols.map((p) => { let x: Json | undefined = r; for (const k of p) x = x !== undefined && isRecord(x) && Object.hasOwn(x, k) ? x[k] : undefined; return x === undefined ? null : scalar(x) }))
  }
}

/** Lists in the data that can be made a table, the biggest first. */
function jsonLists(v: Json): { path: (string | number)[]; rows: number }[] {
  const out: { path: (string | number)[]; rows: number }[] = []
  const visit = (x: Json, path: (string | number)[]) => {
    if (Array.isArray(x)) { out.push({ path, rows: x.length }); return }
    if (isRecord(x) && path.length < 6) for (const [k, y] of Object.entries(x)) visit(y, [...path, k])
  }
  visit(v, [])
  return out.sort((a, b) => b.rows - a.rows).slice(0, 100)
}

// ----- web pages ----------------------------------------------------------------------

/** Text of a web answer, by the character set it says it has. */
export function pageText(bytes: Uint8Array, type = ''): string {
  const said = /charset=["']?([\w-]+)/i.exec(type)?.[1] ?? /<meta[^>]+charset=["']?([\w-]+)/i.exec(new TextDecoder('latin1').decode(bytes.subarray(0, 4096)))?.[1]
  if (said && !(bytes[0] === 0xef && bytes[1] === 0xbb)) try { return new TextDecoder(said).decode(bytes) } catch { /* unknown name */ }
  return decodeText(bytes)
}
function htmlTable(bytes: Uint8Array, type: string | undefined, index = 0): QueryTable {
  const t = htmlTables(pageText(bytes, type))[index]
  if (!t) throw new QueryError(index ? `The page has no table number ${index + 1} any more.` : 'The page has no tables. Tables that a page builds with scripts cannot be read.')
  const cells = t.rows.map((r) => r.map((v): CellValue => (v === '' ? null : v)))
  if (!t.headers) return square(cells, 'text')
  return { columns: unique(t.rows[0]).map((name) => ({ name, type: 'text' })), rows: cells.slice(1) }
}

// ----- all of them ----------------------------------------------------------------------

export interface Raw { bytes: Uint8Array; /** File name, or the end of the address. */ name: string; /** Content type a server gave. */ type?: string }

export async function readContent(raw: Raw, content: FileContent): Promise<QueryTable> {
  switch (content.as) {
    case 'csv': return csvTable(raw.bytes, content.csv)
    case 'excel': return bookTable(await openBook(raw.bytes), content.item, content.range)
    case 'json': return jsonTable(raw.bytes, content.path, content.columns)
    case 'html': return htmlTable(raw.bytes, raw.type, content.table)
  }
}

/** One thing that can be taken out of a file, for the list the user chooses from. */
export interface Choice { label: string; detail: string; content: FileContent; /** Its first row is made of headings already. */ headers?: boolean }

/** What there is in a file or web answer: sheets and tables of a workbook, tables of a page, lists of JSON data. */
export async function choices(raw: Raw): Promise<Choice[]> {
  const { bytes } = raw, zip = bytes[0] === 0x50 && bytes[1] === 0x4b, name = raw.name.toLowerCase()
  if (zip || fileKind(bytes) !== 'unknown') {
    const wb = await openBook(bytes)
    const size = (h: number, w: number) => `${h.toLocaleString('en-US')} × ${w.toLocaleString('en-US')}`
    return [
      ...wb.sheets.flatMap((s) => s.props.tables.map((t): Choice => ({ label: t.name, detail: `Table, ${size(t.range.end.row - t.range.start.row, t.columns.length)}`, content: { as: 'excel', item: { kind: 'table', name: t.name } }, headers: true }))),
      ...wb.sheets.filter((s) => !s.props.chartSheet).map((s): Choice => { const u = s.usedRange(); return { label: s.name, detail: `Sheet, ${u ? size(u.end.row - u.start.row + 1, u.end.col - u.start.col + 1) : 'empty'}`, content: { as: 'excel', item: { kind: 'sheet', name: s.name } } } }),
      ...wb.names.filter((n) => !n.hidden && !n.scopeSheetId && parseSheetRange(n.formula.replace(/[=$]/g, ''))?.sheet).map((n): Choice => ({ label: n.name, detail: `Name, ${n.formula.replace(/\$/g, '')}`, content: { as: 'excel', item: { kind: 'name', name: n.name } } }))
    ]
  }
  const text = pageText(bytes.subarray(0, 100_000), raw.type).trimStart(), type = raw.type ?? ''
  if (/json/i.test(type) || name.endsWith('.json') || (/^[[{]/.test(text) && !/csv|plain/i.test(type) && !/\.(?:csv|tsv|txt)$/.test(name))) {
    const v = parseJson(bytes), lists = jsonLists(v)
    if (!lists.length || !isRecord(v)) return [{ label: 'Data', detail: Array.isArray(v) ? `List of ${v.length}` : 'Record', content: { as: 'json' } }]
    return [...lists.map((l): Choice => ({ label: l.path.join('.'), detail: `List of ${l.rows}`, content: { as: 'json', path: l.path } })), { label: 'The whole record', detail: 'Names and values', content: { as: 'json' } }]
  }
  if (/html/i.test(type) || /\.html?$/.test(name) || /^<(?:!doctype html|html|head|body|table)/i.test(text)) {
    const list = htmlTables(pageText(bytes, raw.type))
    if (!list.length) throw new QueryError('The page has no tables. Tables that a page builds with scripts cannot be read.')
    return list.map((t, i): Choice => ({ label: t.title || `Table ${i + 1}`, detail: `${t.rows.length} × ${t.rows[0].length}`, content: { as: 'html', table: i }, headers: t.headers }))
  }
  if (/^(?:image|audio|video|font)\/|pdf|octet-stream/i.test(type) && !/\.(?:csv|tsv|txt)$/.test(name)) throw new QueryError('This kind of data cannot be made a table.')
  return [{ label: raw.name || 'Text', detail: 'Text', content: { as: 'csv', csv: { delimiter: findDelimiter(decodeText(bytes)), ...encodingOf(bytes) } } }]
}
/** What is not UTF-8 is said in the definition: Excel would not find it out. */
function encodingOf(bytes: Uint8Array): { encoding?: string } {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return { encoding: 'utf-16le' }
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return { encoding: 'utf-16be' }
  try { new TextDecoder('utf-8', { fatal: true }).decode(bytes); return {} } catch { return { encoding: 'windows-1252' } }
}

/** The definition with what the data has now written into it, so that every refresh gives the same columns: the fields of JSON records. */
export function settled(raw: Raw, content: FileContent): FileContent {
  if (content.as !== 'json' || content.columns) return content
  const v = follow(parseJson(raw.bytes), content.path ?? [])
  return Array.isArray(v) && v.some(isRecord) && !v.every(Array.isArray) ? { ...content, columns: jsonColumns(v) } : content
}

const SAMPLE = 20_000
/** Is the first row made of headings? Names, all of them different, none a number or date. */
export function looksLikeHeaders(t: QueryTable, locale?: string): boolean {
  const [first] = t.rows
  if (!first?.length || t.rows.length < 2) return false
  const names = first.map((v) => (typeof v === 'string' ? v.trim() : ''))
  return names.every((n) => n !== '' && readNumber(n, locale) === undefined && readDate(n, locale) === undefined) && new Set(names.map((n) => n.toLowerCase())).size === names.length
}

/** The steps a new query starts with, as Excel adds them: headers and types. `t` is what the source gives; `first`: the first row is (or is not) made of headers, whatever it looks like. */
export function firstSteps(t: QueryTable, headers: boolean, locale?: string, first?: boolean): Step[] {
  const steps: Step[] = []
  const promote = !headers && !!t.rows.length && (first ?? looksLikeHeaders(t, locale))
  if (promote) steps.push({ op: 'headers' })
  const names = promote ? unique(t.rows[0].map((v, i) => toText(v, t.columns[i].type, locale))) : t.columns.map((c) => c.name)
  const rows = t.rows.slice(promote ? 1 : 0, SAMPLE)
  const types = names.map((name, i): [string, QueryType] => [name, t.columns[i].type === 'date' || t.columns[i].type === 'time' || t.columns[i].type === 'datetime' ? t.columns[i].type : guessType(rows.map((r) => r[i]), locale)])
  const known = types.filter(([, type]) => type !== 'any')
  if (known.length) steps.push({ op: 'types', types: known, ...(locale ? { locale } : {}) })
  return steps
}

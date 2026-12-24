/**
 * Queries (Get Data) in files. Excel keeps their M in a customXml part (core/query/m/mashup.ts); a
 * table filled by one has a queryTable part that names a connection, which names the query. All of
 * these come with the file as preserved parts; `writeQueries` changes them only where the queries of
 * the model are no longer the ones in the file. What M cannot say is in the metadata sheet alone.
 */
import { formatRange, quoteSheetName, type RangeAddress } from '../model/address'
import { tableDataRange } from '../model/tables'
import type { TableDef } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { checkQueries } from '../query/validate'
import type { QueryDef } from '../query/types'
import { fillTarget, fromM, queryId, MASHUP_NS, readMashup, toM, writeMashup, type Mashup } from '../query/m'
import { escapeXml } from './ooxml'
import { inflateRaw } from './preserve/parts'
import { relKind } from './preserve/claims'
import { attr, elementsOf, kid, kidsNamed, parseEl, serialize, setAttr, type El } from './preserve/xml'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

interface Connection { id: number; name: string; query?: string; el: El }
function connections(xml: string): { root: El; list: Connection[] } {
  const root = parseEl(xml)
  return { root, list: kidsNamed(root, 'connection').map((el) => {
    const text = attr(kid(el, 'dbPr'), 'connection') ?? '', at = /Provider=Microsoft\.Mashup/i.test(text) ? /(?:^|;)\s*Location=("(?:[^"]|"")*"|[^;]*)/i.exec(text)?.[1] : undefined
    return { id: Number(attr(el, 'id')), name: attr(el, 'name') ?? '', el, ...(at === undefined ? {} : { query: at[0] === '"' ? at.slice(1, -1).replace(/""/g, '"') : at }) }
  }) }
}
const norm = (m: string): string => m.replace(/\r\n?/g, '\n').trim()

// ----- reading ----------------------------------------------------------------

/** What a query is loaded to, by names: ids are given anew when a file is opened. */
interface SavedLoad { table?: string; columns?: [column: string, query: string][] }
/** Queries for the metadata sheet. */
export function savedQueries(wb: Workbook): unknown {
  return wb.props.queries?.map((q) => {
    const t = q.load.tableId ? wb.sheets.flatMap((s) => s.props.tables).find((x) => x.id === q.load.tableId) : undefined
    const load: SavedLoad = t ? { table: t.name, columns: t.columns.flatMap((c): [string, string][] => (c.query === undefined ? [] : [[c.name, c.query]])) } : {}
    return { ...q, load }
  })
}

const partOf = async (wb: Workbook, name: string): Promise<Uint8Array | undefined> => { const p = wb.preserved?.parts.get(name); return p && inflateRaw(p) }
const LEGACY: Record<string, string> = { 1: 'ODBC', 2: 'DAO', 3: 'File', 4: 'Web', 5: 'OLE DB', 6: 'Text', 7: 'ADO', 8: 'DSP' }

/** Connections of the file that belong to no query: shown, and written back as they are. */
export interface FileConnection { name: string; kind: string; description?: string; source: string }
export async function fileConnections(wb: Workbook): Promise<FileConnection[]> {
  const part = wb.preserved?.book.rels.find((r) => relKind(r.type) === 'connections')?.part, bytes = part ? await partOf(wb, part) : undefined
  if (!bytes) return []
  try {
    return connections(new TextDecoder().decode(bytes)).list.filter((c) => c.query === undefined && attr(c.el, 'deleted') !== '1').map((c) => {
      const db = kid(c.el, 'dbPr'), source = attr(kid(c.el, 'webPr'), 'url') ?? attr(kid(c.el, 'textPr'), 'sourceFile') ?? attr(c.el, 'sourceFile') ?? (attr(db, 'connection') ?? '').replace(/((?:password|pwd)\s*=)[^;]*/gi, '$1…')
      return { name: c.name, kind: LEGACY[attr(c.el, 'type') ?? ''] ?? 'Data', source, ...(attr(c.el, 'description') ? { description: attr(c.el, 'description') } : {}) }
    })
  } catch { return [] }
}

/** Take the queries of an opened file into the model. `saved`: those of its metadata sheet. */
export async function importQueries(wb: Workbook, saved: unknown): Promise<void> {
  const tables = new Map(wb.sheets.flatMap((s) => s.props.tables).map((t) => [t.name.toLowerCase(), t]))
  // Ids of tables are names in the file.
  const own = checkQueries(Array.isArray(saved) ? saved.map((q) => (q && typeof q === 'object' ? { ...q, load: {} } : q)) : []).map((q) => {
    const load = ((saved as { id?: unknown; load?: SavedLoad }[]).find((x) => x?.id === q.id)?.load ?? {}) as SavedLoad
    return { q, table: typeof load.table === 'string' ? tables.get(load.table.toLowerCase()) : undefined, columns: Array.isArray(load.columns) ? load.columns.filter((c) => Array.isArray(c) && typeof c[0] === 'string' && typeof c[1] === 'string') : [] }
  })
  let mashup: Mashup | null = null
  const loaded = new Map<string, { table: TableDef; connection: Connection }>()
  if (wb.preserved) try {
    for (const r of wb.preserved.book.rels) if (!mashup && relKind(r.type) === 'customXml' && r.part) { const b = await partOf(wb, r.part); if (b) mashup = await readMashup(b) }
    const part = mashup && wb.preserved.book.rels.find((r) => relKind(r.type) === 'connections')?.part
    const list = part ? connections(new TextDecoder().decode(await partOf(wb, part))).list : []
    for (const s of mashup ? wb.preserved.sheets.values() : []) for (const t of s.tables) {
      const to = t.rels.find((r) => relKind(r.type) === 'queryTable')?.part, bytes = to ? await partOf(wb, to) : undefined
      const model = wb.sheets.flatMap((x) => x.props.tables).find((x) => x.id === t.id)
      if (!bytes || !model) continue
      const qt = parseEl(new TextDecoder().decode(bytes)), connection = list.find((c) => c.id === Number(attr(qt, 'connectionId')))
      if (connection?.query === undefined) continue
      loaded.set(connection.query, { table: model, connection })
      const names = new Map(elementsOf(kid(kid(qt, 'queryTableRefresh'), 'queryTableFields')).filter((f) => attr(f, 'dataBound') !== '0').map((f) => [attr(f, 'id'), attr(f, 'name')]))
      const cols = kidsNamed(kid(parseEl(t.xml), 'tableColumns'), 'tableColumn')
      model.columns = model.columns.map(({ query: _q, ...c }, i) => { const query = names.get(attr(cols[i], 'queryTableFieldId')); return query === undefined ? c : { ...c, query } })
    }
  } catch (e) { console.warn('The queries of the file could not be read:', e); mashup = null }

  const queries: QueryDef[] = []
  // Those written in M: the file decides which there are.
  const ids = new Map((mashup?.queries ?? []).map((m) => [m.name, own.find((o) => o.q.name === m.name)?.q.id ?? `query_${queryId(mashup!, m.name) ?? uuid(m.name)}`]))
  const known = own.map((o) => o.q)
  for (const m of mashup?.queries ?? []) {
    const id = ids.get(m.name)!, mine = known.find((q) => q.id === id), hit = loaded.get(m.name)
    const base = { id, name: m.name, ...(m.description ? { description: m.description } : {}), load: hit ? { tableId: hit.table.id } : {} }
    const every = Number(hit && attr(hit.connection.el, 'interval')) || 0, open = !!hit && ['1', 'true'].includes(attr(hit.connection.el, 'refreshOnLoad') ?? '')
    const when = { ...(open ? { refreshOnOpen: true } : {}), ...(every ? { every } : {}), ...(mine?.last ? { last: mine.last } : {}) }
    if (mine && !mine.excel && same(mine, known, m.m)) { queries.push({ ...base, source: mine.source, steps: mine.steps, ...when }); continue }
    const { why, ...def } = understand(m.m, [...ids].map(([name, i]) => ({ id: i, name })), mashup!.culture)
    queries.push({ ...base, ...def, ...when, excel: { m: m.m, ...(why ? { why } : {}) } })
  }
  // Those only this app knows.
  for (const { q, table, columns } of own) {
    if (ids.has(q.name) || q.excel || writable(known).has(q.id)) continue
    if (table) table.columns = table.columns.map(({ query: _q, ...c }) => { const query = columns.find((x) => x[0] === c.name)?.[1]; return query === undefined ? c : { ...c, query } })
    queries.push({ ...q, load: table ? { tableId: table.id } : {} })
  }
  if (queries.length) wb.props.queries = queries
}
/** What is known of a query made in Excel, once the names of the others are. */
function understand(m: string, queries: { id: string; name: string }[], locale?: string): Pick<QueryDef, 'source' | 'steps'> & { why?: string } {
  const r = fromM(m, (name) => queries.find((q) => q.name === name)?.id, locale)
  return 'why' in r ? { source: { kind: 'workbook', ref: '' }, steps: [], why: r.why } : r
}
function same(q: QueryDef, all: QueryDef[], m: string): boolean {
  try { return norm(toM(q, { name: (id) => all.find((x) => x.id === id)?.name })) === norm(m) } catch { return false }
}

/** The queries Excel can have, with their M. Those that use one it cannot have are left out as well. */
export function writable(queries: readonly QueryDef[]): Map<string, string> {
  let out = new Map(queries.map((q) => [q.id, '']))
  for (;;) {
    const next = new Map<string, string>()
    for (const q of queries) {
      if (!out.has(q.id)) continue
      try { next.set(q.id, q.excel?.m ?? toM(q, { name: (id) => (out.has(id) ? queries.find((x) => x.id === id)?.name : undefined) })) } catch { /* not in M */ }
    }
    if (next.size === out.size) return next
    out = next
  }
}
/** A query in Excel's language, or why there is none. */
export function queryText(queries: readonly QueryDef[], q: QueryDef): { m: string; why?: string } {
  if (q.excel) return { m: q.excel.m }
  const why = notInExcel(queries, q)
  return why ? { m: '', why } : { m: toM(q, { name: (id) => queries.find((x) => x.id === id)?.name }) }
}
/** Why Excel cannot refresh a query, for the pane; null when it can. */
export function notInExcel(queries: readonly QueryDef[], q: QueryDef): string | null {
  if (q.excel) return null
  const ok = writable(queries)
  try { toM(q, { name: (id) => (ok.has(id) ? queries.find((x) => x.id === id)?.name : undefined) }); return null } catch (e) { return e instanceof Error ? e.message : String(e) }
}

// ----- writing ------------------------------------------------------------------

interface Part { name: string; data: Uint8Array | Uint8Array[] }
interface Rel { id: string; type: string; target: string; external?: boolean }
export interface QueryPackage {
  parts: Part[]
  workbook: string
  wbRels: Rel[]
  /** <Override> elements of [Content_Types].xml, and the parts with types of their own. */
  types: string[]
  typed: { name: string; contentType: string }[]
  /** Part names of the tables, by id. */
  tables: Map<string, string>
}

const relsOf = (part: string): string => part.replace(/([^/]+)$/, '_rels/$1.rels')
const resolve = (from: string, target: string): string => {
  const at = from.split('/').slice(0, -1)
  for (const s of target.split('/')) if (s === '..') at.pop(); else if (s !== '.') at.push(s)
  return target.startsWith('/') ? target.slice(1) : at.join('/')
}

export async function writeQueries(wb: Workbook, p: QueryPackage): Promise<void> {
  const queries = wb.props.queries ?? [], enc = new TextEncoder(), dec = new TextDecoder()
  const part = (name: string) => p.parts.find((x) => x.name === name)
  const text = (name: string) => { const x = part(name); return x && dec.decode(x.data as Uint8Array) }
  const set = (name: string, xml: string | Uint8Array, contentType?: string) => {
    const data = typeof xml === 'string' ? enc.encode(xml) : xml, x = part(name)
    if (x) { x.data = data; return }
    p.parts.push({ name, data })
    if (contentType) p.types.push(`<Override PartName="/${name}" ContentType="${contentType}"/>`)
  }
  const drop = (name: string) => {
    for (const n of [name, relsOf(name)]) { const i = p.parts.findIndex((x) => x.name === n); if (i >= 0) p.parts.splice(i, 1) }
    for (let i = p.typed.length - 1; i >= 0; i--) if (p.typed[i].name === name) p.typed.splice(i, 1)
    for (let i = p.types.length - 1; i >= 0; i--) if (p.types[i].includes(`PartName="/${name}"`)) p.types.splice(i, 1)
  }
  const free = (stem: string, end: string) => { let n = 1; while (part(`${stem}${n}${end}`)) n++; return `${stem}${n}${end}` }

  let item = ''
  for (const r of p.wbRels) if (/\/customXml$/.test(r.type) && !item) { const name = resolve('xl/workbook.xml', r.target), b = part(name)?.data as Uint8Array | undefined; if (b && dec.decode(b.subarray(0, 4000)).replace(/\0/g, '').includes(MASHUP_NS)) item = name }
  const old = item ? await readMashup(part(item)!.data as Uint8Array) : null
  if (!queries.length && !old) return
  // A container we cannot read stays as it is.
  if (item && !old) return

  const m = writable(queries), wanted = queries.filter((q) => m.has(q.id))
  const tableOf = (q: QueryDef) => (q.load.tableId ? wb.sheets.flatMap((s) => s.props.tables.map((t) => ({ sheet: s, t }))).find((x) => x.t.id === q.load.tableId) : undefined)
  const written = wanted.map((q) => { const table = tableOf(q)?.t.name; return { name: q.name, m: m.get(q.id)!, id: q.id.replace(/^query[-_]?/, ''), ...(q.description ? { description: q.description } : {}), ...(table ? { table } : {}) } })
  const print = (l: { name: string; m: string; description?: string; table?: string }[]) => JSON.stringify(l.map((q) => [q.name, norm(q.m), q.description ?? '', q.table ?? '']))
  if (!old || print(written) !== print(old.queries.map((q) => ({ ...q, table: fillTarget(old, q.name) })))) {
    if (!written.length) {
      if (item) { const props = /Target="([^"]*itemProps[^"]*)"/.exec(text(relsOf(item)) ?? '')?.[1]; if (props) drop(resolve(item, props)); drop(item); p.wbRels.splice(p.wbRels.findIndex((r) => resolve('xl/workbook.xml', r.target) === item), 1) }
    } else {
      const data = await writeMashup(written.map((q) => ({ ...q, id: uuid(q.id) })), old)
      if (item) set(item, data)
      else {
        item = free('customXml/item', '.xml')
        const n = /(\d+)\.xml$/.exec(item)![1], props = `customXml/itemProps${n}.xml`
        set(item, data)
        set(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{${uuid(newId('item'))}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${MASHUP_NS}"/></ds:schemaRefs></ds:datastoreItem>`, 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml')
        set(relsOf(item), `${HEAD}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps${n}.xml"/></Relationships>`)
        p.wbRels.push({ id: 'rIdCellarQueries', type: `${REL}/customXml`, target: `../${item}` })
      }
    }
  }

  // Connections and the tables they fill.
  const at = p.wbRels.find((r) => /\/connections$/.test(r.type)), where = at ? resolve('xl/workbook.xml', at.target) : 'xl/connections.xml'
  const had = text(where), conn = had ? connections(had) : { root: parseEl(`<connections xmlns="${MAIN}"/>`), list: [] as Connection[] }
  let changed = false
  const sheetNames = [...p.workbook.matchAll(/<sheet\b[^>]*?\bname="([^"]*)"/g)].map((x) => x[1])
  const names = new Set([...p.workbook.matchAll(/<definedName\b[^>]*?\bname="([^"]*)"/g)].map((x) => x[1].toLowerCase()))
  for (const s of wb.sheets) for (const t of s.props.tables) {
    const name = p.tables.get(t.id)
    if (!name) continue
    const rels = parseEl(text(relsOf(name)) ?? `<Relationships xmlns="${PKG_REL}"/>`), link = elementsOf(rels).find((r) => relKind(attr(r, 'Type') ?? '') === 'queryTable')
    const qPart = link && resolve(name, attr(link, 'Target') ?? ''), qt = qPart && text(qPart) ? parseEl(text(qPart)!) : undefined
    const now = qt && conn.list.find((c) => c.id === Number(attr(qt, 'connectionId')))
    const want = wanted.find((q) => q.load.tableId === t.id)
    if (now && now.query === undefined) { if (!want) continue } // a query table of another kind
    const bound = t.columns.map((c) => c.query)
    const fields = elementsOf(kid(kid(qt, 'queryTableRefresh'), 'queryTableFields')).map((f) => (attr(f, 'dataBound') === '0' ? undefined : attr(f, 'name')))
    if (want && now?.query === want.name && JSON.stringify(fields) === JSON.stringify(bound)) { if (when(now.el, want)) changed = true; continue }
    if (!want && !now?.query) continue
    const table = parseEl(text(name)!)
    if (qt && qPart) {
      drop(qPart)
      rels.kids = rels.kids.filter((r) => r !== link)
      if (now) { conn.root.kids = conn.root.kids.filter((k) => k !== now.el); conn.list = conn.list.filter((c) => c !== now); changed = true }
      setAttr(table, 'tableType', undefined)
      const hidden = attr(qt, 'name') ?? '', scope = sheetNames.indexOf(escapeXml(s.name))
      p.workbook = p.workbook.replace(new RegExp(`<definedName name="${escapeXml(hidden).replace(/[^\w]/g, '\\$&')}"(?=[^>]* localSheetId="${scope}")[^>]*>[^<]*</definedName>`, 'i'), '').replace('<definedNames></definedNames>', '')
      names.delete(hidden.toLowerCase())
    }
    const cols = kidsNamed(kid(table, 'tableColumns'), 'tableColumn')
    for (const c of cols) { setAttr(c, 'uniqueName', undefined); setAttr(c, 'queryTableFieldId', undefined) }
    if (want) {
      const id = Math.max(0, ...conn.list.map((c) => c.id)) + 1, qName = freeName(names, 'ExternalData_')
      const title = freeName(new Set(conn.list.map((c) => c.name.toLowerCase())), `Query - ${want.name}`, true)
      const el = parseEl(`<connection id="${id}" keepAlive="1" name="${escapeXml(title)}" description="${escapeXml(`Connection to the '${want.name}' query in the workbook.`)}" type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="${escapeXml(`Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=${/[;"' ]/.test(want.name) ? `"${want.name}"` : want.name};Extended Properties=""`)}" command="${escapeXml(`SELECT * FROM [${want.name}]`)}"/></connection>`)
      when(el, want)
      conn.root.kids.push(el)
      conn.list.push({ id, name: title, query: want.name, el })
      changed = true
      setAttr(table, 'tableType', 'queryTable')
      cols.forEach((c, i) => { setAttr(c, 'uniqueName', attr(c, 'id')); setAttr(c, 'queryTableFieldId', i + 1) })
      const filledBy = bound.map((q) => q !== undefined), left = Math.max(0, filledBy.indexOf(true)), right = bound.length - 1 - filledBy.lastIndexOf(true)
      const list = t.columns.map((c, i) => `<queryTableField id="${i + 1}"${c.query === undefined ? ' dataBound="0"' : ` name="${escapeXml(c.query)}"`} tableColumnId="${attr(cols[i], 'id')}"/>`).join('')
      const file = free('xl/queryTables/queryTable', '.xml')
      set(file, `${HEAD}<queryTable xmlns="${MAIN}" name="${qName}" connectionId="${id}" autoFormatId="0" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="1" applyPatternFormats="1" applyAlignmentFormats="0" applyWidthHeightFormats="0"${t.headerRow ? '' : ' headers="0"'}><queryTableRefresh nextId="${t.columns.length + 1}"${left ? ` unboundColumnsLeft="${left}"` : ''}${right ? ` unboundColumnsRight="${right}"` : ''}${t.headerRow ? '' : ' headersInLastRefresh="0"'}><queryTableFields count="${t.columns.length}">${list}</queryTableFields></queryTableRefresh></queryTable>`, `${CT}.queryTable+xml`)
      rels.kids.push(parseEl(`<Relationship Id="rIdCellarQuery" Type="${REL}/queryTable" Target="../${file.slice(3)}"/>`))
      const def = `<definedName name="${qName}" localSheetId="${sheetNames.indexOf(escapeXml(s.name))}" hidden="1">${escapeXml(`${quoteSheetName(s.name)}!${absolute(filled(t, left, right))}`)}</definedName>`
      p.workbook = p.workbook.includes('</definedNames>') ? p.workbook.replace('</definedNames>', () => `${def}</definedNames>`) : p.workbook.replace(/<calcPr\b/, (c) => `<definedNames>${def}</definedNames>${c}`)
    }
    set(name, HEAD + serialize(table))
    if (elementsOf(rels).length) set(relsOf(name), HEAD + serialize(rels))
    else { const i = p.parts.findIndex((x) => x.name === relsOf(name)); if (i >= 0) p.parts.splice(i, 1) }
  }
  // Connections of queries that are gone, or were made for a query of that name.
  for (const c of [...conn.list]) if (c.query !== undefined && old?.queries.some((q) => q.name === c.query) && !wanted.some((q) => q.name === c.query)) { conn.root.kids = conn.root.kids.filter((k) => k !== c.el); conn.list = conn.list.filter((x) => x !== c); changed = true }
  if (!changed) return
  if (conn.list.length) {
    set(where, HEAD + serialize(conn.root), `${CT}.connections+xml`)
    if (!at) p.wbRels.push({ id: 'rIdCellarConnections', type: `${REL}/connections`, target: 'connections.xml' })
  } else if (at) { drop(where); p.wbRels.splice(p.wbRels.indexOf(at), 1) }
}

/** When it refreshes by itself, on its connection. Says whether that changed anything. */
function when(el: El, q: QueryDef): boolean {
  const before = `${attr(el, 'refreshOnLoad') === 'true' ? '1' : attr(el, 'refreshOnLoad') ?? '0'}|${attr(el, 'interval') ?? '0'}`, after = `${q.refreshOnOpen ? '1' : '0'}|${q.every ?? '0'}`
  if (before === after) return false
  setAttr(el, 'refreshOnLoad', q.refreshOnOpen ? 1 : undefined)
  setAttr(el, 'interval', q.every)
  return true
}
/** What the query fills: not the totals, not the columns beside it. */
function filled(t: TableDef, left: number, right: number): RangeAddress {
  const body = tableDataRange(t), end = body?.end.row ?? t.range.end.row
  return { start: { row: t.range.start.row, col: t.range.start.col + left }, end: { row: end, col: t.range.end.col - right } }
}
const absolute = (r: RangeAddress): string => formatRange(r).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
function freeName(taken: Set<string>, stem: string, plain = false): string {
  let name = plain ? stem : `${stem}1`
  for (let n = 2; taken.has(name.toLowerCase()); n++) name = plain ? `${stem}${n - 1}` : `${stem}${n}`
  taken.add(name.toLowerCase())
  return name
}
/** A GUID made of an id, always the same for the same one. */
function uuid(id: string): string {
  if (/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(id)) return id
  let a = 0x811c9dc5, out = ''
  for (let k = 0; out.length < 32; k++) { for (const c of `${id}${k}`) a = Math.imul(a ^ c.codePointAt(0)!, 0x01000193) >>> 0; out += a.toString(16).padStart(8, '0') }
  return `${out.slice(0, 8)}-${out.slice(8, 12)}-4${out.slice(13, 16)}-a${out.slice(17, 20)}-${out.slice(20, 32)}`
}

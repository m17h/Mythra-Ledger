/**
 * Get Data: the queries of a workbook and the tables they fill. The data comes from the caller, which
 * has run the query (core/query); one load is one undo step.
 */
import { cellKey, MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'
import { assertStructure, assertUnprotected } from '../model/protection'
import type { Sheet } from '../model/sheet'
import { findTable, firstDataRow, lastDataRow, tableAutoFilter, type TableHit } from '../model/tables'
import type { CellValue } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { ownTable } from '../query/sources'
import { FORMATS, isError } from '../query/values'
import { renameIn } from '../query/m'
import type { QueryDef, QueryTable } from '../query/types'
import { applyAutoFilter } from './filter'
import type { CmdOpts } from './index'
import { addSheet, uniqueSheetName, validateSheetName } from './index'
import { createTable, deleteTableColumns, deleteTableRows, insertTableColumns, insertTableRows, uniqueTableName, validateTableName } from './tables'
import { sortRange } from './sort'

const by = (opts?: CmdOpts) => opts?.origin ?? 'user'
const list = (wb: Workbook): QueryDef[] => wb.props.queries ?? []
const put = (wb: Workbook, queries: QueryDef[]): void => wb.setWorkbookProps({ ...wb.props, queries: queries.length ? queries : undefined })

export function findQuery(wb: Workbook, id: string): QueryDef {
  const q = list(wb).find((x) => x.id === id)
  if (!q) throw new Error('That query no longer exists.')
  return q
}
/** The table a query fills, while it is there. */
export const queryTable = (wb: Workbook, q: QueryDef): TableHit | undefined => (q.load.tableId ? findTable(wb, q.load.tableId) : undefined)
export const queryOfTable = (wb: Workbook, tableId: string): QueryDef | undefined => list(wb).find((q) => q.load.tableId === tableId)

/** Why a query cannot have this name; null when it can. */
export function validateQueryName(wb: Workbook, name: string, exceptId?: string): string | null {
  const n = name.trim()
  if (!n) return 'Type a name for the query.'
  if (n.length > 80) return 'The name of a query cannot be longer than 80 characters.'
  // eslint-disable-next-line no-control-regex
  if (/[."\u0000-\u001f]/.test(n)) return 'The name of a query cannot contain a period or quotation marks.'
  return list(wb).some((q) => q.id !== exceptId && q.name.toLowerCase() === n.toLowerCase()) ? `There is already a query named “${n}”.` : null
}
export function uniqueQueryName(wb: Workbook, base: string): string {
  // eslint-disable-next-line no-control-regex
  const stem = base.replace(/[."\u0000-\u001f]+/g, ' ').trim().slice(0, 70) || 'Query'
  let name = stem
  for (let i = 2; validateQueryName(wb, name); i++) name = `${stem} (${i})`
  return name
}

/** Queries that take data from this one. */
export function queryUsers(queries: readonly QueryDef[], id: string): QueryDef[] {
  const target = queries.find((q) => q.id === id)
  return queries.filter((q) => q.id !== id && ((q.source.kind === 'query' && q.source.id === id) || q.steps.some((s) => (s.op === 'append' && s.queries.includes(id)) || (s.op === 'join' && s.query === id)) ||
    (!!q.excel && !!target && renameIn(q.excel.m, target.name, '\u0001') !== q.excel.m)))
}

/** Add a query, or put a changed one in the place of the old. What it loads stays as it is. */
export function saveQuery(wb: Workbook, def: Omit<QueryDef, 'id' | 'load'> & { id?: string; load?: QueryDef['load'] }, opts?: CmdOpts): string {
  const old = def.id === undefined ? undefined : list(wb).find((q) => q.id === def.id), name = def.name.trim()
  const bad = validateQueryName(wb, name, old?.id)
  if (bad) throw new Error(bad)
  const id = old?.id ?? def.id ?? newId('query')
  const next: QueryDef = { ...def, id, name, load: old?.load ?? def.load ?? {} }
  if (old?.excel && (JSON.stringify([old.source, old.steps]) !== JSON.stringify([next.source, next.steps]))) delete next.excel
  wb.transact(opts?.label ?? (old ? 'Edit query' : 'New query'), () => {
    let queries = old ? list(wb).map((q) => (q === old ? next : q)) : [...list(wb), next]
    // Queries of an opened file name each other in their text.
    if (old && old.name !== name) queries = queries.map((q) => (q.excel && q.id !== id ? { ...q, excel: { ...q.excel, m: renameIn(q.excel.m, old.name, name) } } : q))
    put(wb, queries)
  }, by(opts))
  return id
}

/** A query whose table is gone stays as a connection; deleting it leaves the table as plain data. */
export function deleteQuery(wb: Workbook, id: string, opts?: CmdOpts): void {
  const q = findQuery(wb, id), users = queryUsers(list(wb), id)
  if (users.length) throw new Error(`“${q.name}” cannot be deleted: ${users.map((u) => `“${u.name}”`).join(', ')} ${users.length > 1 ? 'use' : 'uses'} it.`)
  wb.transact(opts?.label ?? 'Delete query', () => { release(wb, q); put(wb, list(wb).filter((x) => x.id !== id)) }, by(opts))
}
/** The columns of a query's table are the user's from now on. */
function release(wb: Workbook, q: QueryDef): void {
  const hit = queryTable(wb, q)
  if (hit) wb.setSheetProp(hit.sheet.id, 'tables', hit.sheet.props.tables.map((t) => (t.id === hit.table.id ? { ...t, columns: t.columns.map(({ query: _q, ...c }) => c) } : t)))
}

export function duplicateQuery(wb: Workbook, id: string, opts?: CmdOpts): string {
  const { id: _i, load: _l, last: _s, excel, ...q } = structuredClone(findQuery(wb, id))
  return saveQuery(wb, { ...q, name: uniqueQueryName(wb, q.name), ...(excel ? { excel } : {}) }, { label: 'Duplicate query', ...opts })
}

/** When the query refreshes by itself. */
export function setQueryRefresh(wb: Workbook, id: string, when: { refreshOnOpen?: boolean; every?: number }, opts?: CmdOpts): void {
  const q = findQuery(wb, id), every = when.every && when.every > 0 ? Math.min(32767, Math.max(1, Math.round(when.every))) : undefined
  const { refreshOnOpen: _r, every: _e, ...rest } = q
  wb.transact(opts?.label ?? 'Query properties', () => put(wb, list(wb).map((x) => (x === q ? { ...rest, ...(when.refreshOnOpen ? { refreshOnOpen: true } : {}), ...(every ? { every } : {}) } : x))), by(opts))
}

/** Name, description and refreshing, in one step. */
export function setQueryProperties(wb: Workbook, id: string, p: { name: string; description?: string; refreshOnOpen?: boolean; every?: number }, opts?: CmdOpts): void {
  const { description: _d, ...q } = findQuery(wb, id), text = p.description?.trim()
  wb.transact(opts?.label ?? 'Query properties', () => { saveQuery(wb, { ...q, name: p.name, ...(text ? { description: text } : {}) }, opts); setQueryRefresh(wb, id, p, opts) }, by(opts))
}

export interface LoadTarget { /** Absent: a new sheet. */ sheetId?: string; row?: number; col?: number }
export interface Loaded { sheetId: string; tableId: string; range: RangeAddress; rows: number; errors: number }

/** What the status bar says about a load. */
export const loadedText = (at: Pick<Loaded, 'rows' | 'errors'>): string => `Loaded ${at.rows.toLocaleString('en-US')} ${at.rows === 1 ? 'row' : 'rows'}${at.errors ? `, ${at.errors.toLocaleString('en-US')} with errors (those cells are empty)` : ''}`

const MAX_TEXT = 32_767
/** What a cell gets: errors are left empty (and counted), as Excel loads them. */
const cellOf = (v: CellValue): CellValue => (v === '' || isError(v) ? null : typeof v === 'string' && v.length > MAX_TEXT ? v.slice(0, MAX_TEXT) : v)

/** Names a table can have, for these columns: capitals do not tell two apart there. */
function heads(names: string[], taken: string[] = []): string[] {
  const used = new Set(taken.map((n) => n.toLowerCase()))
  return names.map((n, i) => {
    const base = n.replace(/\r\n?/g, '\n').trim() || `Column${i + 1}`
    let name = base
    for (let k = 2; used.has(name.toLowerCase()); k++) name = `${base}${k}`
    used.add(name.toLowerCase())
    return name
  })
}

/** Write what the query gave: into its table, or into a new one at `target`. */
export function loadQuery(wb: Workbook, id: string, result: QueryTable, target?: LoadTarget, opts?: CmdOpts & { at?: number }): Loaded {
  const q = findQuery(wb, id)
  if (!result.columns.length) throw new Error('The query gives no columns, so there is nothing to load.')
  const errors = result.rows.reduce((n, r) => n + (r.some(isError) ? 1 : 0), 0)
  let out!: Loaded
  wb.transact(opts?.label ?? (target ? 'Load query' : 'Refresh'), () => {
    const hit = target ? undefined : queryTable(wb, q)
    const at = hit ? refill(wb, hit, result) : create(wb, q, result, target ?? {})
    out = { ...at, rows: result.rows.length, errors }
    put(wb, list(wb).map((x) => (x.id === id ? { ...x, load: { tableId: at.tableId }, last: { at: opts?.at ?? Date.now(), rows: result.rows.length, errors } } : x)))
  }, by(opts))
  return out
}

/** Keep a new or changed query and what it gave, as one step. */
export function saveAndLoad(wb: Workbook, def: Parameters<typeof saveQuery>[1], result: QueryTable, target?: LoadTarget, opts?: CmdOpts & { at?: number }): Loaded & { id: string } {
  let out!: Loaded & { id: string }
  wb.transact(opts?.label ?? (target ? 'Load query' : 'Edit query'), () => { const id = saveQuery(wb, def, opts); out = { id, ...loadQuery(wb, id, result, target, opts) } }, by(opts))
  return out
}

/** The cells a query takes from this workbook: a table, a name or a range ("Sheet1!A1:C9"). Reads only. */
export const queryRange = (wb: Workbook, ref: string): QueryTable => ownTable(wb, ref)

/** Keep only the definition: the table goes (Load To > Only Create Connection). */
export function unloadQuery(wb: Workbook, id: string, opts?: CmdOpts): void {
  const q = findQuery(wb, id), hit = queryTable(wb, q)
  if (hit) assertUnprotected(wb, hit.sheet.id)
  wb.transact(opts?.label ?? 'Load to', () => {
    if (hit) deleteTableColumns(wb, hit.table.id, hit.table.range.start.col, hit.table.range.end.col)
    put(wb, list(wb).map((x) => (x.id === id ? { ...x, load: {} } : x)))
  }, by(opts))
}

/** The result was looked at but is loaded nowhere. */
export function noteRun(wb: Workbook, id: string, last: NonNullable<QueryDef['last']>): void {
  wb.withoutHistory(() => put(wb, list(wb).map((x) => (x.id === id ? { ...x, last } : x))), 'system')
}

function sheetNameFor(wb: Workbook, name: string): string {
  const base = name.replace(/[[\]:*?/\\]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || 'Query'
  return validateSheetName(wb, base) ? uniqueSheetName(wb, base.slice(0, 26)) : base
}
function tableNameFor(wb: Workbook, name: string): string {
  const base = name.trim().replace(/[^\p{L}\p{N}_.\\]+/gu, '_').replace(/^(?=[^\p{L}_\\])/u, '_').slice(0, 200)
  const free = uniqueTableName(wb, base)
  return validateTableName(wb, free) ? uniqueTableName(wb, `Table_${base}`) : free
}

function create(wb: Workbook, q: QueryDef, r: QueryTable, target: LoadTarget): { sheetId: string; tableId: string; range: RangeAddress } {
  let sheet: Sheet
  if (target.sheetId === undefined) { assertStructure(wb); sheet = addSheet(wb, sheetNameFor(wb, q.name)) } else {
    const s = wb.getSheet(target.sheetId)
    if (!s) throw new Error('That sheet no longer exists.')
    sheet = s
    assertUnprotected(wb, s.id)
  }
  const row = target.row ?? 0, col = target.col ?? 0, n = r.rows.length
  const range = { start: { row, col }, end: { row: row + Math.max(1, n), col: col + r.columns.length - 1 } }
  if (range.end.row >= MAX_ROWS || range.end.col >= MAX_COLS) throw new Error(`The result has ${n.toLocaleString('en-US')} rows and ${r.columns.length.toLocaleString('en-US')} columns, more than the sheet has room for. Filter it, or keep it as a connection only.`)
  for (const [, c] of sheet.cellsInRange(range)) if (c.value !== null || c.formula !== undefined) throw new Error('The cells there are not empty. Choose a place with enough free cells, or a new sheet.')
  const old = queryTable(wb, q)
  const names = heads(r.columns.map((c) => c.name))
  names.forEach((name, i) => wb.setCell(sheet.id, row, col + i, { value: name }))
  const tableId = createTable(wb, sheet.id, range, { headers: true, name: tableNameFor(wb, q.name) })
  setColumns(wb, sheet, tableId, r.columns.map((c) => c.name))
  r.columns.forEach((_, i) => {
    fillColumn(wb, sheet, row + 1, col + i, r, i, true)
    if (sheet.colWidths.get(col + i) === undefined) wb.setColWidth(sheet.id, col + i, widthFor(names[i], r, i))
  })
  // It is loaded to one place: the table it had goes.
  if (old) deleteTableColumns(wb, old.table.id, old.table.range.start.col, old.table.range.end.col)
  return { sheetId: sheet.id, tableId, range: findTable(wb, tableId)!.table.range }
}
/** Wide enough for the heading with its button and the first rows, in pixels. */
function widthFor(name: string, r: QueryTable, i: number): number {
  let chars = name.length + 3
  for (let k = 0; k < Math.min(300, r.rows.length); k++) { const v = r.rows[k][i]; chars = Math.max(chars, v === null ? 0 : r.columns[i].type === 'datetime' ? 16 : r.columns[i].type === 'date' ? 10 : typeof v === 'number' ? String(Math.round(v * 1e4) / 1e4).length : typeof v === 'string' ? v.length : 6) }
  return Math.min(420, Math.max(64, Math.round(chars * 7 + 10)))
}

const setColumns = (wb: Workbook, sheet: Sheet, tableId: string, queries: (string | undefined)[]): void =>
  wb.setSheetProp(sheet.id, 'tables', sheet.props.tables.map((t) => (t.id === tableId ? { ...t, columns: t.columns.map(({ query: _q, calculatedFormula, ...c }, i) => ({ ...c, ...(queries[i] === undefined ? (calculatedFormula !== undefined ? { calculatedFormula } : {}) : { query: queries[i] }) })) } : t)))

/** Values below each other. The format of a cell stays; a new column gets the one of its type. */
function fillColumn(wb: Workbook, sheet: Sheet, top: number, col: number, r: QueryTable, i: number, fresh: boolean): void {
  const format = FORMATS[r.columns[i].type], n = Math.max(1, r.rows.length)
  const styled = new Map<number, number>()
  const dressed = (id: number): number => {
    if (!format || (!fresh && id)) return id
    let to = styled.get(id)
    if (to === undefined) { const s = wb.styles.get(id); to = s.numberFormat && s.numberFormat !== 'General' ? id : wb.styles.intern({ ...s, numberFormat: format }); styled.set(id, to) }
    return to
  }
  for (let k = 0; k < n; k++) {
    const v = cellOf(r.rows[k]?.[i] ?? null), row = top + k, was = sheet.cells.peek(cellKey(row, col)), had = sheet.cells.styleIdOf(row, col) ?? 0, styleId = dressed(had)
    if (was && was.formula === undefined && was.value === v && had === styleId) continue
    if (!was && v === null && !styleId) continue
    wb.setCell(sheet.id, row, col, v === null && !styleId ? undefined : { value: v, ...(styleId ? { styleId } : {}) })
  }
}

function refill(wb: Workbook, hit: TableHit, r: QueryTable): { sheetId: string; tableId: string; range: RangeAddress } {
  const { sheet } = hit, id = hit.table.id, now = () => findTable(wb, id)!.table
  assertUnprotected(wb, sheet.id)
  const names = r.columns.map((c) => c.name), filter = hit.table.filter
  const n = Math.max(1, r.rows.length)
  if (hit.table.range.start.row + n >= MAX_ROWS) throw new Error(`The result has ${n.toLocaleString('en-US')} rows, more than the sheet has room for.`)
  // New columns go behind the last one of the query, before the user's own; then those that are gone leave.
  const had = hit.table.columns.map((c) => c.query)
  const fresh = names.filter((x) => !had.includes(x))
  if (fresh.length) {
    const last = Math.max(...had.map((x, i) => (x === undefined ? -1 : i))), at = (last < 0 ? had.length : last + 1)
    insertTableColumns(wb, id, hit.table.range.start.col + at, fresh.length, { names: heads(fresh, now().columns.map((c) => c.name)) })
    setColumns(wb, sheet, id, [...had.slice(0, at), ...fresh, ...had.slice(at)])
  }
  for (let i = now().columns.length - 1; i >= 0; i--) {
    const c = now().columns[i]
    if (c.query !== undefined && !names.includes(c.query)) deleteTableColumns(wb, id, now().range.start.col + i, now().range.start.col + i)
  }
  // Every row is shown while they are written; the filter is applied again at the end.
  if (filter && Object.keys(filter.columns).length) applyAutoFilter(wb, sheet.id, { ...tableAutoFilter(now()), columns: {} }, undefined, id)
  const first = firstDataRow(now()), rows = lastDataRow(now()) - first + 1
  if (n > rows) insertTableRows(wb, id, first + rows, n - rows)
  else if (n < rows) deleteTableRows(wb, id, first + n, first + rows - 1)
  const t = now()
  t.columns.forEach((c, i) => {
    const from = c.query === undefined ? -1 : names.indexOf(c.query)
    if (from >= 0) fillColumn(wb, sheet, firstDataRow(t), t.range.start.col + i, r, from, fresh.includes(c.query!))
  })
  const last = now(), order = last.filter?.sort?.length ? tableAutoFilter(last) : null
  if (order && r.rows.length > 1) sortRange(wb, sheet.id, { start: { row: firstDataRow(last), col: last.range.start.col }, end: { row: lastDataRow(last), col: last.range.end.col } }, order.sort!, false, { caseSensitive: order.sortCaseSensitive })
  if (filter && Object.keys(filter.columns).length) applyAutoFilter(wb, sheet.id, { ...tableAutoFilter(now()), columns: refilter(hit.table.columns, filter.columns, now().columns, now().range.start.col) }, undefined, id)
  return { sheetId: sheet.id, tableId: id, range: now().range }
}
/** Criteria follow their columns by name; the result counts columns of the sheet. */
function refilter<T>(before: { name: string }[], columns: Record<number, T>, after: { name: string }[], left: number): Record<number, T> {
  return Object.fromEntries(Object.entries(columns).flatMap(([k, v]) => { const i = after.findIndex((c) => c.name === before[Number(k)]?.name); return i < 0 ? [] : [[left + i, v]] }))
}

/**
 * Tables (Insert > Table and the Table Design tab).
 *
 * - Names in the model and header cells always agree: `syncTables` runs at the end of every
 *   transaction (Workbook commitHooks), so typing over a header, pasting, replacing, ... renames the
 *   column and updates structured references in the SAME undo step.
 * - Growing a table because of an edit next to it (and filling a calculated column) is a separate
 *   step AFTER the edit, like Excel's AutoCorrect: undo first takes back the growth, then the edit.
 *   See `autoExpandTables`.
 */
import { cellKey, formatRange as rangeText, parseAddress, MAX_COLS, MAX_ROWS, rangeContains, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import { columnIndex, findTable, firstDataRow, lastDataRow, tableDataRange } from '../model/tables'
import type { BorderEdge, CellStyle, CellValue, TableDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import { commitHooks, newId, type ChangeSet, type Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import { userRegion } from '../locale/region'
import { DEFAULT_TABLE_STYLE, tableCellStyle, tableStyle } from '../model/tableStyles'
import { escapeColumn, localStructured, qualifyStructured } from '../engine/structured'
import type { CmdOpts } from './index'
import { assertWholeArrays } from './arrays'
import { hasContent, shiftCells } from './shiftCells'
import { renameColumnRefs, renameTableRefs, tableRefsToA1 } from './tableRefs'
import { keepPivotData } from '../pivot/kept'
import { protectionOf } from '../model/protection'

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'

type TableColumn = TableDef['columns'][number]

/**
 * Switch for everything that keeps tables right during OTHER commands (header renames, table columns
 * on inserted / deleted / moved lines, copies of a sheet). Always on in the app. The differential
 * suite turns it off, because the frozen v1 core it compares with has none of this.
 */
export const tableUpkeep = { on: true }

/** Total-row functions: OOXML name, the label in Excel's list and the SUBTOTAL number that skips hidden rows. */
export const TOTALS_FUNCTIONS: { id: string; label: string; code?: number }[] = [
  { id: 'none', label: 'None' },
  { id: 'average', label: 'Average', code: 101 },
  { id: 'count', label: 'Count', code: 103 },
  { id: 'countNums', label: 'Count Numbers', code: 102 },
  { id: 'max', label: 'Max', code: 104 },
  { id: 'min', label: 'Min', code: 105 },
  { id: 'sum', label: 'Sum', code: 109 },
  { id: 'stdDev', label: 'StdDev', code: 107 },
  { id: 'var', label: 'Var', code: 110 }
]

export const totalsFormulaText = (fn: string, column: string): string | undefined => {
  const code = TOTALS_FUNCTIONS.find((f) => f.id === fn)?.code
  return code === undefined ? undefined : `SUBTOTAL(${code},[${escapeColumn(column)}])`
}

// ---------------------------------------------------------------------------
// Names
// ---------------------------------------------------------------------------

const nameTaken = (wb: Workbook, name: string, exceptId?: string) => {
  const up = name.toUpperCase()
  return wb.sheets.some((s) => s.props.tables.some((t) => t.id !== exceptId && t.name.toUpperCase() === up)) || wb.names.some((n) => n.name.toUpperCase() === up)
}

/** Table1, Table2, ... (or `base` itself / base2, base3 ... when given). */
export function uniqueTableName(wb: Workbook, base?: string, also?: Set<string>): string {
  const free = (n: string) => !nameTaken(wb, n) && !also?.has(n.toUpperCase())
  if (base && free(base)) return base
  const stem = (base ?? 'Table').replace(/\d+$/, '') || 'Table'
  for (let i = base ? 2 : 1; ; i++) if (free(`${stem}${i}`)) return `${stem}${i}`
}

/** Why a table cannot have this name; null when it can. */
export function validateTableName(wb: Workbook, name: string, exceptId?: string): string | null {
  if (!name || name.length > 255 || !/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name) || /^[rc]$/i.test(name) || /^r\d*c\d*$/i.test(name) || parseAddress(name))
    return `"${name}" is not a valid table name. Start with a letter or underscore, use no spaces or symbols, and do not use a cell reference.`
  if (nameTaken(wb, name, exceptId)) return `The name "${name}" already exists in this workbook. Enter a different name.`
  return null
}

/** Next free "ColumnN". */
function freshColumn(used: Set<string>): string {
  for (let n = 1; ; n++) if (!used.has(`column${n}`)) return `Column${n}`
}

/** `base` or base2, base3, ... whichever is free. */
function uniqueColumn(base: string, used: Set<string>): string {
  if (!used.has(base.toLowerCase())) return base
  for (let n = 2; ; n++) if (!used.has(`${base}${n}`.toLowerCase())) return `${base}${n}`
}

// ---------------------------------------------------------------------------
// Small model helpers
// ---------------------------------------------------------------------------

function need(wb: Workbook, id: string): { sheet: Sheet; table: TableDef } {
  const hit = findTable(wb, id)
  if (!hit) throw new Error('That table no longer exists.')
  return hit
}

function put(wb: Workbook, sheet: Sheet, id: string, next: TableDef | null): void {
  wb.setSheetProp(sheet.id, 'tables', sheet.props.tables.flatMap((t) => (t.id !== id ? [t] : next ? [next] : [])))
}

/** Content of a cell, keeping its format. */
function write(wb: Workbook, sheet: Sheet, row: number, col: number, content: { value?: CellValue; formula?: string }): void {
  const styleId = sheet.cells.styleIdOf(row, col)
  wb.setCell(sheet.id, row, col, { value: content.value ?? null, ...(content.formula !== undefined ? { formula: content.formula } : {}), ...(styleId ? { styleId } : {}) })
}

const blank = (sheet: Sheet, row: number, col: number) => {
  const c = sheet.cells.peek(cellKey(row, col))
  return !c || ((c.value === null || c.value === '') && c.formula === undefined && !c.spillParent)
}

const rowOf = (t: TableDef, row: number): RangeAddress => ({ start: { row, col: t.range.start.col }, end: { row, col: t.range.end.col } })

/** The text a header cell stands for ('' when blank). */
function headerText(wb: Workbook, sheet: Sheet, row: number, col: number): string {
  const c = sheet.cells.peek(cellKey(row, col))
  if (!c) return ''
  let v = c.value
  if (c.formula !== undefined && wb.engine) {
    try {
      const r = wb.engine.evaluate(c.formula, sheet.id, { row, col })
      v = Array.isArray(r) ? (r[0]?.[0] ?? null) : r
    } catch {
      // keep the cached value
    }
  }
  if (typeof v === 'string') return v.replace(/\r\n?/g, '\n')
  return formatCellValue(v, wb.styles.get(sheet.styleIdAt(row, col)).numberFormat, userRegion()).text.trim()
}

/** Read `count` header cells into unique names, writing back what a header must be: its own text. */
function claimHeaders(wb: Workbook, sheet: Sheet, row: number, col: number, count: number, used: Set<string>): string[] {
  const texts = Array.from({ length: count }, (_, i) => headerText(wb, sheet, row, col + i))
  // Names typed by the user win over generated ones.
  const reserved = new Set([...used, ...texts.filter(Boolean).map((t) => t.toLowerCase())])
  return texts.map((text, i) => {
    const name = text ? uniqueColumn(text, used) : freshColumn(new Set([...used, ...reserved]))
    used.add(name.toLowerCase())
    setHeaderCell(wb, sheet, row, col + i, name)
    return name
  })
}

function setHeaderCell(wb: Workbook, sheet: Sheet, row: number, col: number, name: string): void {
  const c = sheet.cells.peek(cellKey(row, col))
  if (c && c.formula === undefined && c.value === name) return
  write(wb, sheet, row, col, { value: name })
}

const usedNames = (t: TableDef) => new Set(t.columns.map((c) => c.name.toLowerCase()))

/** Rows hidden by the table's filter are shown again (the filter goes away). */
function showFiltered(wb: Workbook, sheet: Sheet, t: TableDef): void {
  if (!t.filter || !Object.keys(t.filter.columns).length) return
  const body = tableDataRange(t)
  if (!body) return
  const collapsed = (r: number) => sheet.props.rowGroups.some((g) => g.collapsed && r >= g.start && r <= g.end)
  for (const r of [...sheet.hiddenRows]) if (r >= body.start.row && r <= body.end.row && !collapsed(r)) wb.setRowHidden(sheet.id, r, false)
}

function assertPlace(sheet: Sheet, range: RangeAddress, exceptId?: string): void {
  if (sheet.props.tables.some((t) => t.id !== exceptId && rangesIntersect(t.range, range))) throw new Error('A table cannot overlap another table.')
  if (sheet.props.pivots?.some((p) => p.output && rangesIntersect(p.output, range))) throw new Error('A table cannot overlap a PivotTable report.')
  if (range.start.row < 0 || range.start.col < 0 || range.end.row >= MAX_ROWS || range.end.col >= MAX_COLS) throw new Error('The table does not fit on the sheet.')
  for (const ar of sheet.arrayRanges()) if (rangesIntersect(ar, range)) throw new Error('Multi-cell array formulas are not allowed in tables.')
}

// ---------------------------------------------------------------------------
// Create / convert / resize
// ---------------------------------------------------------------------------

export interface CreateTableOptions extends CmdOpts {
  /** The first row holds headers. Without them a header row is inserted above the data. */
  headers?: boolean
  name?: string
  styleName?: string
}

/** Turn a range into a table. Returns the new table's id. */
export function createTable(wb: Workbook, sheetId: string, target: RangeAddress, opts: CreateTableOptions = {}): string {
  const sheet = wb.getSheet(sheetId)!
  if (opts.name !== undefined) {
    const bad = validateTableName(wb, opts.name)
    if (bad) throw new Error(bad)
  }
  const id = newId('table')
  wb.transact(opts.label ?? 'Create table', () => {
    // Whole rows / columns: only the used part becomes the table.
    const range = clipWhole(sheet, target)
    assertPlace(sheet, range)
    const headers = opts.headers !== false
    if (!headers) {
      // Excel inserts the header row and moves the data down.
      const at = range.start.row
      // (an empty range simply gets its header in its own first row)
      if (hasContent(sheet, range)) {
        const shift = { axis: 'row' as const, at, count: 1, insert: true, from: range.start.col, to: range.end.col }
        shiftCells(wb, sheetId, shift)
        // the new header takes no format from the line above it
        for (let c = range.start.col; c <= range.end.col; c++) wb.setCell(sheetId, at, c, undefined)
        range.end = { ...range.end, row: range.end.row + 1 }
      }
    }
    // A header alone gets one empty data row.
    if (range.end.row === range.start.row) range.end = { ...range.end, row: range.end.row + 1 }
    assertPlace(sheet, range)
    if (sheet.props.merges.some((m) => rangesIntersect(m, range))) wb.setSheetProp(sheetId, 'merges', sheet.props.merges.filter((m) => !rangesIntersect(m, range)))
    // The sheet's own filter cannot share cells with a table: the table brings its filter buttons.
    const af = sheet.props.autoFilter
    if (af && rangesIntersect(af.range, range)) {
      for (const r of [...sheet.hiddenRows]) if (r > af.range.start.row && r <= af.range.end.row) wb.setRowHidden(sheetId, r, false)
      wb.setSheetProp(sheetId, 'autoFilter', undefined)
    }
    const names = claimHeaders(wb, sheet, range.start.row, range.start.col, range.end.col - range.start.col + 1, new Set())
    const table: TableDef = {
      id,
      name: opts.name ?? uniqueTableName(wb),
      range,
      columns: names.map((name) => ({ name })),
      headerRow: true,
      totalsRow: false,
      styleName: opts.styleName ?? wb.props.defaultStyles?.table ?? DEFAULT_TABLE_STYLE,
      showBandedRows: true,
      showBandedColumns: false,
      showFirstColumn: false,
      showLastColumn: false
    }
    wb.setSheetProp(sheetId, 'tables', [...sheet.props.tables, table])
  }, o(opts))
  return id
}

function clipWhole(sheet: Sheet, r: RangeAddress): RangeAddress {
  const b = sheet.cells.bounds()
  const start = { ...r.start }
  const end = { ...r.end }
  if (r.start.row === 0 && r.end.row === MAX_ROWS - 1) {
    start.row = b ? Math.max(0, b.start.row) : 0
    end.row = b ? b.end.row : 1
  }
  if (r.start.col === 0 && r.end.col === MAX_COLS - 1) {
    start.col = b ? b.start.col : 0
    end.col = b ? b.end.col : 0
  }
  return { start, end }
}

/** Cells baked with the style's look by Convert to Range; larger tables just lose the table style. */
const BAKE_LIMIT = 500_000

/** Convert to Range: the cells keep their content and look, references become plain ranges. */
export function convertTableToRange(wb: Workbook, id: string, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  wb.transact(opts?.label ?? 'Convert to range', () => {
    keepPivotData(wb, { table: id })
    showFiltered(wb, sheet, t)
    tableRefsToA1(wb, sheet, t)
    const def = tableStyle(t.styleName, wb.theme.colors, wb.props.tableStyles)
    const cells = (t.range.end.row - t.range.start.row + 1) * (t.range.end.col - t.range.start.col + 1)
    if (def && cells <= BAKE_LIMIT) {
      for (let r = t.range.start.row; r <= t.range.end.row; r++) for (let c = t.range.start.col; c <= t.range.end.col; c++) {
        const s = tableCellStyle(def, t, r, c)!
        const sid = sheet.styleIdAt(r, c)
        const own = wb.styles.get(sid)
        const patch: CellStyle = {}
        if (s.fill && !own.fill?.color && !own.fill?.gradient) patch.fill = { color: s.fill }
        const font = { ...(s.color && !own.font?.color ? { color: s.color } : {}), ...Object.fromEntries((['bold', 'italic', 'underline', 'strike'] as const).filter((k) => s[k] && own.font?.[k] === undefined).map((k) => [k, s[k]])) }
        if (Object.keys(font).length) patch.font = font
        const border: Record<string, BorderEdge> = {}
        for (const e of ['top', 'right', 'bottom', 'left'] as const) if (s[e] && !own.border?.[e]) border[e] = s[e]
        if (Object.keys(border).length) patch.border = border
        if (Object.keys(patch).length) wb.setCellStyleId(sheet.id, r, c, wb.styles.apply(sid, patch))
      }
    }
    put(wb, sheet, id, null)
  }, o(opts))
}

export function deleteTable(wb: Workbook, id: string, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  wb.transact(opts?.label ?? 'Remove table', () => {
    keepPivotData(wb, { table: id })
    showFiltered(wb, sheet, t)
    put(wb, sheet, id, null)
  }, o(opts))
}

export function renameTable(wb: Workbook, id: string, name: string, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  if (name === t.name) return
  const bad = validateTableName(wb, name, id)
  if (bad) throw new Error(bad)
  wb.transact(opts?.label ?? 'Rename table', () => {
    renameTableRefs(wb, t, name)
    put(wb, sheet, id, { ...need(wb, id).table, name })
  }, o(opts))
}

/** Rename one column (writes the header cell too). */
export function renameTableColumn(wb: Workbook, id: string, column: string | number, name: string, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  const i = typeof column === 'number' ? column : columnIndex(t, column)
  if (!t.columns[i]) throw new Error(`Table ${t.name} has no column "${column}".`)
  const text = name.trim()
  if (!text) throw new Error('A column name cannot be empty.')
  if (t.columns.some((c, k) => k !== i && c.name.toLowerCase() === text.toLowerCase())) throw new Error(`Table ${t.name} already has a column "${text}".`)
  wb.transact(opts?.label ?? 'Rename column', () => {
    applyColumnNames(wb, sheet, t, new Map([[i, text]]))
    if (t.headerRow) setHeaderCell(wb, sheet, t.range.start.row, t.range.start.col + i, text)
  }, o(opts))
}

function applyColumnNames(wb: Workbook, sheet: Sheet, t: TableDef, names: Map<number, string>): void {
  renameColumnRefs(wb, t, names)
  const now = need(wb, t.id).table
  put(wb, sheet, t.id, { ...now, columns: now.columns.map((c, i) => (names.has(i) ? { ...c, name: names.get(i)! } : c)) })
}

/**
 * Resize Table: `range` includes the header row (which must stay on its row) and the totals row (which
 * moves to the new last row).
 */
export function resizeTable(wb: Workbook, id: string, range: RangeAddress, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  if (rangeText(range) === rangeText(t.range)) return
  if (range.start.row !== t.range.start.row) throw new Error('The headers must remain in the same row, and the resulting table range must overlap the original table range.')
  if (!rangesIntersect(range, t.range)) throw new Error('The resulting table range must overlap the original table range.')
  if (range.end.row - range.start.row < (t.headerRow ? 1 : 0) + (t.totalsRow ? 1 : 0)) throw new Error('A table needs at least one data row.')
  wb.transact(opts?.label ?? 'Resize table', () => {
    assertPlace(sheet, range, id)
    resizeTo(wb, sheet, t, range)
  }, o(opts))
}

function resizeTo(wb: Workbook, sheet: Sheet, t: TableDef, range: RangeAddress): void {
  // The totals row moves with the last row.
  if (t.totalsRow && range.end.row !== t.range.end.row) {
    const from = t.range.end.row
    const to = range.end.row
    if (hasContentCells(sheet, { start: { row: to, col: range.start.col }, end: { row: to, col: range.end.col } }, t.range)) throw new Error('The total row would overwrite cells. Choose a range whose last row is empty.')
    if (to < from && hasContentCells(sheet, rowOf(t, to))) throw new Error('The total row would overwrite table data. Turn off the total row first.')
    for (let c = t.range.start.col; c <= t.range.end.col; c++) {
      const cell = sheet.cells.peek(cellKey(from, c))
      const data = cell && { value: cell.formula !== undefined ? null : cell.value, ...(cell.formula !== undefined ? { formula: cell.formula } : {}), ...(cell.styleId ? { styleId: cell.styleId } : {}) }
      wb.setCell(sheet.id, from, c, undefined)
      if (c >= range.start.col && c <= range.end.col) wb.setCell(sheet.id, to, c, data)
    }
  }
  const dropped = new Map<number, string | null>()
  t.columns.forEach((_, i) => {
    const c = t.range.start.col + i
    if (c < range.start.col || c > range.end.col) dropped.set(i, null)
  })
  if (dropped.size) renameColumnRefs(wb, t, dropped)
  const now = need(wb, t.id).table
  const used = new Set(now.columns.filter((_, i) => !dropped.has(i)).map((c) => c.name.toLowerCase()))
  const columns: TableColumn[] = []
  for (let c = range.start.col; c <= range.end.col; c++) {
    const i = c - t.range.start.col
    if (i >= 0 && i < now.columns.length) columns.push(now.columns[i])
    else {
      const [name] = t.headerRow ? claimHeaders(wb, sheet, range.start.row, c, 1, used) : [freshColumn(used)]
      used.add(name.toLowerCase())
      columns.push({ name })
    }
  }
  const shift = range.start.col - t.range.start.col
  let filter = now.filter
  if (filter && (shift || dropped.size)) {
    const keep = (k: number) => k - shift >= 0 && k - shift < columns.length && !dropped.has(k)
    const cols = Object.fromEntries(Object.entries(filter.columns).filter(([k]) => keep(Number(k))).map(([k, v]) => [Number(k) - shift, v]))
    const sort = filter.sort?.filter((s) => keep(s.col)).map((s) => ({ ...s, col: s.col - shift }))
    if (Object.keys(filter.columns).length && !Object.keys(cols).length) showFiltered(wb, sheet, t)
    filter = Object.keys(cols).length || sort?.length ? { columns: cols, ...(sort?.length ? { sort } : {}), ...(sort?.length && filter.sortCaseSensitive ? { sortCaseSensitive: true } : {}) } : undefined
  }
  const next: TableDef = { ...now, range, columns }
  if (filter) next.filter = filter
  else delete next.filter
  put(wb, sheet, t.id, next)
}

const hasContentCells = (sheet: Sheet, r: RangeAddress, except?: RangeAddress) => {
  for (const [a, c] of sheet.cellsInRange(r)) if ((c.value !== null || c.formula !== undefined) && !(except && rangeContains(except, a))) return true
  return false
}

// ---------------------------------------------------------------------------
// Table Design options
// ---------------------------------------------------------------------------

export type TableOptions = Partial<Pick<TableDef, 'showBandedRows' | 'showBandedColumns' | 'showFirstColumn' | 'showLastColumn' | 'filterButton' | 'headerRow' | 'totalsRow'>> & { styleName?: string | null }

/** Style, bands, special columns, filter buttons, header row and total row, as one step. */
export function setTableOptions(wb: Workbook, id: string, patch: TableOptions, opts?: CmdOpts): void {
  need(wb, id)
  wb.transact(opts?.label ?? 'Table design', () => {
    const { headerRow, totalsRow, styleName, ...rest } = patch
    if (headerRow !== undefined) setHeaderRow(wb, id, headerRow)
    if (totalsRow !== undefined) setTotalsRow(wb, id, totalsRow)
    const { sheet, table } = need(wb, id)
    const next: TableDef = { ...table }
    for (const [k, v] of Object.entries(rest)) if (v !== undefined) (next as unknown as Record<string, unknown>)[k] = v
    if (next.filterButton) delete next.filterButton // shown is the default
    if (styleName === null || styleName === '') next.styleName = ''
    else if (styleName !== undefined) next.styleName = styleName
    // Turning the buttons off removes the filter (Excel).
    if (patch.filterButton === false && next.filter) {
      showFiltered(wb, sheet, table)
      delete next.filter
    }
    if (JSON.stringify(next) !== JSON.stringify(table)) put(wb, sheet, id, next)
  }, o(opts))
}

function setHeaderRow(wb: Workbook, id: string, on: boolean): void {
  const { sheet, table: t } = need(wb, id)
  if (t.headerRow === on) return
  if (!on) {
    showFiltered(wb, sheet, t)
    for (let c = t.range.start.col; c <= t.range.end.col; c++) if (!blank(sheet, t.range.start.row, c)) write(wb, sheet, t.range.start.row, c, {})
    const next = { ...t, headerRow: false, range: { start: { ...t.range.start, row: t.range.start.row + 1 }, end: t.range.end } }
    delete next.filter
    put(wb, sheet, id, next)
    return
  }
  const above = t.range.start.row - 1
  let range: RangeAddress
  if (above >= 0 && !hasContent(sheet, rowOf(t, above))) range = { start: { ...t.range.start, row: above }, end: t.range.end }
  else {
    shiftCells(wb, sheet.id, { axis: 'row', at: t.range.start.row, count: 1, insert: true, from: t.range.start.col, to: t.range.end.col }, t)
    range = { start: t.range.start, end: { ...t.range.end, row: t.range.end.row + 1 } }
  }
  const now = need(wb, id).table
  put(wb, sheet, id, { ...now, headerRow: true, range })
  now.columns.forEach((c, i) => setHeaderCell(wb, sheet, range.start.row, range.start.col + i, c.name))
}

function setTotalsRow(wb: Workbook, id: string, on: boolean): void {
  const { sheet, table: t } = need(wb, id)
  if (t.totalsRow === on) return
  const { start, end } = t.range
  if (!on) {
    const row = end.row
    for (let c = start.col; c <= end.col; c++) wb.setCell(sheet.id, row, c, undefined)
    put(wb, sheet, id, { ...t, totalsRow: false, range: { start, end: { ...end, row: row - 1 } } })
    // Cells right below were pushed down for the total row: they come back up.
    if (hasContent(sheet, rowOf(t, row + 1))) {
      try {
        shiftCells(wb, sheet.id, { axis: 'row', at: row, count: 1, insert: false, from: start.col, to: end.col }, t)
      } catch {
        // something below cannot move: the row stays empty
      }
    }
    return
  }
  const row = end.row + 1
  if (row >= MAX_ROWS) throw new Error('There is no room for a total row.')
  if (hasContent(sheet, rowOf(t, row))) shiftCells(wb, sheet.id, { axis: 'row', at: row, count: 1, insert: true, from: start.col, to: end.col }, t)
  // The total row starts without the format of the last data row, except number formats.
  let columns = t.columns
  if (!columns.some((c) => (c.totalsFunction && c.totalsFunction !== 'none') || c.totalsLabel || c.totalsFormula)) {
    const last = columns.length - 1
    const nums = numericColumn(sheet, t, last)
    columns = columns.map((c, i) => (i === last ? { ...c, totalsFunction: nums ? 'sum' : 'count' } : i === 0 ? { ...c, totalsLabel: 'Total' } : c))
  }
  put(wb, sheet, id, { ...need(wb, id).table, columns, totalsRow: true, range: { start, end: { ...end, row } } })
  columns.forEach((c, i) => writeTotalsCell(wb, sheet, row, start.col + i, c, firstDataRow(t)))
}

/** Does the column hold numbers (Excel sums it) rather than text (Excel counts it)? */
function numericColumn(sheet: Sheet, t: TableDef, i: number): boolean {
  const c = t.range.start.col + i
  let nums = 0
  for (let r = firstDataRow(t); r <= Math.min(lastDataRow(t), firstDataRow(t) + 5000); r++) {
    const v = sheet.getValue(r, c)
    if (v === null || v === '') continue
    if (typeof v !== 'number') return false
    nums++
  }
  return nums > 0
}

function writeTotalsCell(wb: Workbook, sheet: Sheet, row: number, col: number, c: TableColumn, dataRow: number): void {
  const formula = c.totalsFunction === 'custom' ? c.totalsFormula : c.totalsFunction ? totalsFormulaText(c.totalsFunction, c.name) : undefined
  if (formula === undefined && !c.totalsLabel) {
    if (!blank(sheet, row, col)) write(wb, sheet, row, col, {})
    return
  }
  // A result shows in the number format of its column (Excel), except counts.
  if (formula !== undefined && c.totalsFunction !== 'count' && c.totalsFunction !== 'countNums' && !sheet.cells.styleIdOf(row, col)) {
    const nf = wb.styles.get(sheet.styleIdAt(dataRow, col)).numberFormat
    if (nf && nf !== 'General') wb.setCell(sheet.id, row, col, { value: null, styleId: wb.styles.apply(sheet.styleIdAt(row, col), { numberFormat: nf }) })
  }
  write(wb, sheet, row, col, formula !== undefined ? { formula } : { value: c.totalsLabel })
}

/**
 * The function in one column of the total row (which is turned on when needed). `fn` is one of
 * TOTALS_FUNCTIONS' ids, or 'custom' with a formula.
 */
export function setTotalsFunction(wb: Workbook, id: string, column: string | number, fn: string, formula?: string, opts?: CmdOpts): void {
  const hit = need(wb, id)
  const i = typeof column === 'number' ? column : columnIndex(hit.table, column)
  if (!hit.table.columns[i]) throw new Error(`Table ${hit.table.name} has no column "${column}".`)
  if (fn === 'custom' ? !formula : !TOTALS_FUNCTIONS.some((f) => f.id === fn)) throw new Error(`Unknown total function "${fn}".`)
  wb.transact(opts?.label ?? 'Total row', () => {
    if (!hit.table.totalsRow) setTotalsRow(wb, id, true)
    const { sheet, table: t } = need(wb, id)
    const col: TableColumn = { ...t.columns[i] }
    delete col.totalsFormula
    delete col.totalsLabel
    if (fn === 'none') delete col.totalsFunction
    else col.totalsFunction = fn
    if (fn === 'custom') col.totalsFormula = qualifyStructured(formula!.replace(/^\s*=/, ''), t.name)
    put(wb, sheet, id, { ...t, columns: t.columns.map((c, k) => (k === i ? col : c)) })
    writeTotalsCell(wb, sheet, t.range.end.row, t.range.start.col + i, col, firstDataRow(t))
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Rows and columns
// ---------------------------------------------------------------------------

/** Conditional formats / validation that cover the column down to `last` also cover the rows added after it. */
function extendRules(wb: Workbook, sheet: Sheet, t: TableDef, first: number, last: number, count: number): void {
  const grow = (rs: RangeAddress[]) => rs.map((r) => (r.end.row === last && r.start.row <= Math.max(first, last - 1) && r.start.col >= t.range.start.col && r.end.col <= t.range.end.col ? { start: r.start, end: { ...r.end, row: last + count } } : r))
  const p = sheet.props
  const cfs = p.conditionalFormats.map((cf) => ({ ...cf, ranges: grow(cf.ranges) }))
  if (JSON.stringify(cfs) !== JSON.stringify(p.conditionalFormats)) wb.setSheetProp(sheet.id, 'conditionalFormats', cfs)
  const dvs = p.dataValidations.map((dv) => ({ ...dv, ranges: grow(dv.ranges) }))
  if (JSON.stringify(dvs) !== JSON.stringify(p.dataValidations)) wb.setSheetProp(sheet.id, 'dataValidations', dvs)
}

/** Formats and calculated-column formulas of new data rows [at, at + count), taken from a neighbour row. */
function dressRows(wb: Workbook, sheet: Sheet, id: string, at: number, count: number): void {
  const t = need(wb, id).table
  const d1 = firstDataRow(t)
  const d2 = lastDataRow(t)
  const src = at - 1 >= d1 ? at - 1 : at + count <= d2 ? at + count : -1
  for (let i = 0; i < t.columns.length; i++) {
    const col = t.range.start.col + i
    const like = src >= 0 ? sheet.cells.peek(cellKey(src, col)) : undefined
    const calc = t.columns[i].calculatedFormula
    for (let r = at; r < at + count; r++) {
      if (like?.styleId && !sheet.cells.styleIdOf(r, col)) {
        const cur = sheet.cells.peek(cellKey(r, col))
        wb.setCell(sheet.id, r, col, { value: cur?.formula !== undefined ? null : (cur?.value ?? null), ...(cur?.formula !== undefined ? { formula: cur.formula } : {}), styleId: like.styleId })
      }
      if (calc !== undefined && blank(sheet, r, col)) {
        // the formula as the column has it now, translated for relative references
        const formula = like?.formula !== undefined ? translate(wb, like.formula, src, r, col) : translate(wb, calc, d1, r, col)
        write(wb, sheet, r, col, { formula })
      }
    }
  }
}

const translate = (wb: Workbook, f: string, from: number, to: number, col: number) => wb.engine?.translateFormula(f, { row: from, col }, { row: to, col }) ?? f

/**
 * Insert `count` table rows before sheet row `at` (at the end: `at` = one past the last data row).
 * Only the table's columns move; free cells below the table are used when nothing has to move.
 */
export function insertTableRows(wb: Workbook, id: string, at: number, count = 1, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  const d1 = firstDataRow(t)
  const d2 = lastDataRow(t)
  if (at < d1 || at > d2 + 1 || count < 1) throw new Error('Choose a row inside the table.')
  wb.transact(opts?.label ?? 'Insert table rows', () => {
    growRows(wb, sheet, t, at, count)
  }, o(opts))
}

function growRows(wb: Workbook, sheet: Sheet, t: TableDef, at: number, count: number): void {
  const d1 = firstDataRow(t)
  const d2 = lastDataRow(t)
  const end = t.range.end.row
  if (end + count >= MAX_ROWS) throw new Error('There is no room for more rows.')
  const free = at === d2 + 1 && !t.totalsRow && !hasContent(sheet, { start: { row: end + 1, col: t.range.start.col }, end: { row: end + count, col: t.range.end.col } })
  if (!free) {
    shiftCells(wb, sheet.id, { axis: 'row', at, count, insert: true, from: t.range.start.col, to: t.range.end.col }, t)
    // the shift copies formats from the row above, which for the first data row is the header
    if (at === d1) for (let r = at; r < at + count; r++) for (let c = t.range.start.col; c <= t.range.end.col; c++) wb.setCell(sheet.id, r, c, undefined)
  }
  put(wb, sheet, t.id, { ...need(wb, t.id).table, range: { start: t.range.start, end: { ...t.range.end, row: end + count } } })
  if (at === d2 + 1) extendRules(wb, sheet, t, d1, d2, count)
  dressRows(wb, sheet, t.id, at, count)
}

/** Delete table rows (sheet rows `from`..`to`, data rows only). A table always keeps one data row. */
export function deleteTableRows(wb: Workbook, id: string, from: number, to: number, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  const a = Math.max(from, firstDataRow(t))
  const b = Math.min(to, lastDataRow(t))
  if (a > b) throw new Error('Choose data rows of the table.')
  wb.transact(opts?.label ?? 'Delete table rows', () => {
    const all = a === firstDataRow(t) && b === lastDataRow(t)
    const first = all ? a + 1 : a
    if (all) for (let c = t.range.start.col; c <= t.range.end.col; c++) wb.setCell(sheet.id, a, c, undefined)
    const count = b - first + 1
    if (count > 0) {
      shiftCells(wb, sheet.id, { axis: 'row', at: first, count, insert: false, from: t.range.start.col, to: t.range.end.col }, t)
      put(wb, sheet, id, { ...need(wb, id).table, range: { start: t.range.start, end: { ...t.range.end, row: t.range.end.row - count } } })
    }
    if (all) dressRows(wb, sheet, id, a, 1)
  }, o(opts))
}

/** Insert `count` table columns before sheet column `at` (at the right edge: one past the last column). */
export function insertTableColumns(wb: Workbook, id: string, at: number, count = 1, opts?: CmdOpts & { names?: string[] }): void {
  const { sheet, table: t } = need(wb, id)
  const { start, end } = t.range
  if (at < start.col || at > end.col + 1 || count < 1) throw new Error('Choose a column inside the table.')
  if (end.col + count >= MAX_COLS) throw new Error('There is no room for more columns.')
  wb.transact(opts?.label ?? 'Insert table columns', () => {
    const free = at === end.col + 1 && !hasContent(sheet, { start: { row: start.row, col: at }, end: { row: end.row, col: at + count - 1 } })
    if (!free) shiftCells(wb, sheet.id, { axis: 'col', at, count, insert: true, from: start.row, to: end.row }, t)
    const now = need(wb, id).table
    const i = at - start.col
    const used = usedNames(now)
    const fresh = Array.from({ length: count }, (_, k) => {
      const want = opts?.names?.[k]?.trim()
      const name = want ? uniqueColumn(want, used) : freshColumn(used)
      used.add(name.toLowerCase())
      return { name }
    })
    const columns = [...now.columns.slice(0, i), ...fresh, ...now.columns.slice(i)]
    put(wb, sheet, id, { ...now, columns, range: { start, end: { ...end, col: end.col + count } }, ...shiftFilter(now, i, count, true) })
    if (t.headerRow) fresh.forEach((c, k) => setHeaderCell(wb, sheet, start.row, at + k, c.name))
  }, o(opts))
}

/** Filter criteria are keyed by column offset: move them with their columns. */
function shiftFilter(t: TableDef, at: number, count: number, insert: boolean): { filter?: TableDef['filter'] } {
  if (!t.filter) return {}
  const to = (k: number) => (k < at ? k : insert ? k + count : k < at + count ? -1 : k - count)
  const columns = Object.fromEntries(Object.entries(t.filter.columns).map(([k, v]) => [to(Number(k)), v] as const).filter(([k]) => k >= 0))
  const sort = t.filter.sort?.map((s) => ({ ...s, col: to(s.col) })).filter((s) => s.col >= 0)
  return { filter: Object.keys(columns).length || sort?.length ? { columns, ...(sort?.length ? { sort } : {}), ...(sort?.length && t.filter.sortCaseSensitive ? { sortCaseSensitive: true } : {}) } : undefined }
}

/**
 * A table after sheet lines were inserted / deleted, given its new range and column list: filter keys
 * follow their columns; a deleted header or total row is really gone (the next row does not become
 * one); one data row always remains, as Excel's file format requires.
 */
export function adjustTableForBand(t: TableDef, range: RangeAddress, columns: TableColumn[], axis: 'row' | 'col', at: number, count: number, insert: boolean): TableDef {
  if (!tableUpkeep.on) return { ...t, range, columns }
  if (axis === 'col') {
    const next = { ...t, range, columns }
    if (!t.filter) return next
    const from = Math.max(at, t.range.start.col)
    const n = insert ? count : Math.min(at + count, t.range.end.col + 1) - from
    // inserted at or before the first column, or beyond the table: the offsets stay
    if (insert ? at <= t.range.start.col || at > t.range.end.col : n <= 0) return next
    const { filter } = shiftFilter(t, from - t.range.start.col, n, insert)
    if (filter) next.filter = filter
    else delete next.filter
    return next
  }
  const next = { ...t, range }
  if (insert) return next
  const gone = (row: number) => row >= at && row < at + count
  if (t.headerRow && gone(t.range.start.row)) {
    next.headerRow = false
    delete next.filter
  }
  if (t.totalsRow && gone(t.range.end.row)) next.totalsRow = false
  const rows = range.end.row - range.start.row + 1 - (next.headerRow ? 1 : 0) - (next.totalsRow ? 1 : 0)
  if (rows < 1) next.range = { start: range.start, end: { ...range.end, row: range.end.row + 1 } }
  return next
}

/** Before sheet columns are deleted: references to the table columns going away become #REF!. */
export function dropTableColumnRefs(wb: Workbook, sheetId: string, at: number, count: number): void {
  if (!tableUpkeep.on) return
  for (const t of wb.getSheet(sheetId)!.props.tables) {
    const gone = new Map<number, string | null>()
    t.columns.forEach((_, i) => {
      const c = t.range.start.col + i
      if (c >= at && c < at + count) gone.set(i, null)
    })
    if (gone.size && gone.size < t.columns.length) renameColumnRefs(wb, t, gone)
  }
}

/** After sheet columns were inserted: the header cells of new table columns get their names. */
export function nameInsertedColumns(wb: Workbook, sheetId: string, at: number, count: number): void {
  if (!tableUpkeep.on) return
  const sheet = wb.getSheet(sheetId)!
  for (const t of sheet.props.tables) if (t.headerRow) t.columns.forEach((c, i) => {
    const col = t.range.start.col + i
    if (col >= at && col < at + count && at > t.range.start.col) setHeaderCell(wb, sheet, t.range.start.row, col, c.name)
  })
}

/** Column order of the tables a block of sheet columns moves within (see moveLines): table id -> columns. */
export function movedTableColumns(sheet: Sheet, from: number, count: number, to: number): Map<string, TableDef> {
  const out = new Map<string, TableDef>()
  if (!tableUpkeep.on) return out
  for (const t of sheet.props.tables) {
    const { start, end } = t.range
    if (from < start.col || from + count - 1 > end.col || to < start.col || to > end.col + 1) continue
    const order = t.columns.map((_, i) => i)
    const block = order.splice(from - start.col, count)
    const at = to - start.col
    order.splice(at > from - start.col ? at - count : at, 0, ...block)
    const pos = new Map(order.map((old, i) => [old, i]))
    const next: TableDef = { ...t, columns: order.map((i) => t.columns[i]) }
    if (t.filter) next.filter = {
      ...t.filter,
      columns: Object.fromEntries(Object.entries(t.filter.columns).map(([k, v]) => [pos.get(Number(k))!, v])),
      ...(t.filter.sort ? { sort: t.filter.sort.map((s) => ({ ...s, col: pos.get(s.col)! })) } : {})
    }
    out.set(t.id, next)
  }
  return out
}

/** Delete table columns (sheet columns `from`..`to`); the whole table is removed when nothing is left. */
export function deleteTableColumns(wb: Workbook, id: string, from: number, to: number, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  const { start, end } = t.range
  const a = Math.max(from, start.col)
  const b = Math.min(to, end.col)
  if (a > b) throw new Error('Choose columns of the table.')
  wb.transact(opts?.label ?? 'Delete table columns', () => {
    const count = b - a + 1
    const i = a - start.col
    const gone = new Map(Array.from({ length: count }, (_, k) => [i + k, null] as const))
    if (Object.keys(t.filter?.columns ?? {}).some((k) => gone.has(Number(k)))) showFiltered(wb, sheet, t)
    renameColumnRefs(wb, t, gone)
    shiftCells(wb, sheet.id, { axis: 'col', at: a, count, insert: false, from: start.row, to: end.row }, t)
    const now = need(wb, id).table
    if (count === now.columns.length) return put(wb, sheet, id, null)
    const next: TableDef = { ...now, columns: now.columns.filter((_, k) => !gone.has(k)), range: { start, end: { ...end, col: end.col - count } }, ...shiftFilter(now, i, count, false) }
    if (!next.filter) delete next.filter
    put(wb, sheet, id, next)
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Automatic growth and calculated columns
// ---------------------------------------------------------------------------

export interface AutoTableOptions extends CmdOpts {
  /** Include new rows and columns in the table (Options > Proofing in Excel). Default true. */
  expand?: boolean
  /** Fill formulas in tables to create calculated columns. Default true. */
  fill?: boolean
}

/**
 * After `edited` was typed or pasted: tables touching it from below or from the right take the new
 * cells in, and a formula entered in a table column fills the column. One undo step of its own, none
 * when nothing changes. Returns whether anything changed.
 */
export function autoExpandTables(wb: Workbook, sheetId: string, edited: RangeAddress, opts: AutoTableOptions = {}): boolean {
  let changed = false
  if (!wb.getSheet(sheetId)?.props.tables.some((t) => near(t, edited))) return false
  // Tables do not grow on a protected sheet.
  if (protectionOf(wb.getSheet(sheetId))) return false
  wb.transact(opts.label ?? 'AutoExpand table', () => {
    const sheet = wb.getSheet(sheetId)!
    if (opts.expand !== false) {
      for (const t of sheet.props.tables) {
        const range = grownRange(sheet, t, edited)
        if (!range) continue
        const d2 = lastDataRow(t)
        const more = range.end.row - t.range.end.row
        resizeTo(wb, sheet, t, range)
        if (more > 0) {
          extendRules(wb, sheet, t, firstDataRow(t), d2, more)
          dressRows(wb, sheet, t.id, d2 + 1, more)
        }
        changed = true
        break
      }
    }
    if (opts.fill !== false) {
      for (const t of sheet.props.tables) if (rangesIntersect(t.range, edited) && fillCalculated(wb, sheet, t, edited)) changed = true
    }
  }, o(opts))
  return changed
}

const near = (t: TableDef, r: RangeAddress) => r.start.row <= t.range.end.row + 1 && r.end.row >= t.range.start.row && r.start.col <= t.range.end.col + 1 && r.end.col >= t.range.start.col

/** The table's range after taking in `r`, or null when it does not grow. */
function grownRange(sheet: Sheet, t: TableDef, r: RangeAddress): RangeAddress | null {
  const { start, end } = t.range
  if (!near(t, r) || r.start.row < start.row || r.start.col < start.col) return null
  const down = !t.totalsRow && r.end.row > end.row && r.start.col <= end.col
  const right = r.end.col > end.col && r.start.row <= end.row
  if (!down && !right) return null
  // Beside the table but reaching past its last row, or below it but past its last column: only the
  // direction that continues the table counts.
  const next = { start, end: { row: down ? r.end.row : end.row, col: right ? r.end.col : end.col } }
  if (next.end.row >= MAX_ROWS || next.end.col >= MAX_COLS) return null
  if (sheet.props.tables.some((x) => x.id !== t.id && rangesIntersect(x.range, next))) return null
  if (sheet.props.pivots?.some((p) => p.output && rangesIntersect(p.output, next))) return null
  if (sheet.props.merges.some((m) => rangesIntersect(m, next))) return null
  let filled = false
  const added: RangeAddress[] = []
  if (down) added.push({ start: { row: end.row + 1, col: start.col }, end: next.end })
  if (right) added.push({ start: { row: start.row, col: end.col + 1 }, end: { row: end.row, col: next.end.col } })
  for (const a of added) {
    for (const [at, c] of sheet.cellsInRange(a)) {
      if (c.value === null && c.formula === undefined) continue
      // Cells that already stood there are not swallowed.
      if (!rangeContains(r, at) || c.arrayRange || c.spillParent) return null
      filled = true
    }
  }
  return filled ? next : null
}

/** A formula entered in a table column fills the column when the rest is empty or already calculated. */
function fillCalculated(wb: Workbook, sheet: Sheet, t: TableDef, edited: RangeAddress): boolean {
  const d1 = firstDataRow(t)
  const d2 = lastDataRow(t)
  const r1 = Math.max(edited.start.row, d1)
  const r2 = Math.min(edited.end.row, d2)
  // One formula per column; a pasted block of formulas keeps its own.
  if (r1 !== r2) return false
  let changed = false
  for (let col = Math.max(edited.start.col, t.range.start.col); col <= Math.min(edited.end.col, t.range.end.col); col++) {
    const cell = sheet.cells.peek(cellKey(r1, col))
    if (cell?.formula === undefined || cell.arrayRange) continue
    const i = col - t.range.start.col
    const now = need(wb, t.id).table
    const calc = now.columns[i].calculatedFormula
    const formula = qualifyStructured(cell.formula, t.name)
    let ok = true
    for (let r = d1; ok && r <= d2; r++) {
      if (r === r1) continue
      const other = sheet.cells.peek(cellKey(r, col))
      if (!other || (other.value === null && other.formula === undefined)) continue
      // Anything typed in the column stops the fill; the column's own formulas do not.
      if (other.formula === undefined || calc === undefined || other.formula !== translate(wb, calc, d1, r, col)) ok = other.formula === translate(wb, formula, r1, r, col)
    }
    if (!ok) continue
    const top = translate(wb, formula, r1, d1, col)
    for (let r = d1; r <= d2; r++) {
      const f = translate(wb, formula, r1, r, col)
      if (r === r1 || sheet.cells.peek(cellKey(r, col))?.formula === f) continue
      // the entered cell's number format comes along where the cell has none of its own
      const styleId = sheet.cells.styleIdOf(r, col) || cell.styleId
      wb.setCell(sheet.id, r, col, { value: null, formula: f, ...(styleId ? { styleId } : {}) })
      changed = true
    }
    if (calc !== top) {
      put(wb, sheet, t.id, { ...need(wb, t.id).table, columns: need(wb, t.id).table.columns.map((c, k) => (k === i ? { ...c, calculatedFormula: top } : c)) })
      changed = true
    }
  }
  return changed
}

/** Make a column a calculated column: every data cell gets `formula` (as written in the first data row). '' keeps the cells and only ends the automatic fill. */
export function setCalculatedColumn(wb: Workbook, id: string, column: string | number, formula: string, opts?: CmdOpts): void {
  const { sheet, table: t } = need(wb, id)
  const i = typeof column === 'number' ? column : columnIndex(t, column)
  if (!t.columns[i]) throw new Error(`Table ${t.name} has no column "${column}".`)
  wb.transact(opts?.label ?? 'Calculated column', () => {
    const calc = qualifyStructured(formula.replace(/^\s*=/, ''), t.name) || undefined
    const d1 = firstDataRow(t)
    const col = t.range.start.col + i
    if (calc !== undefined) for (let r = d1; r <= lastDataRow(t); r++) write(wb, sheet, r, col, { formula: translate(wb, calc, d1, r, col) })
    put(wb, sheet, id, {
      ...t,
      columns: t.columns.map((c, k) => {
        if (k !== i) return c
        const next = { ...c, calculatedFormula: calc }
        if (calc === undefined) delete next.calculatedFormula
        return next
      })
    })
  }, o(opts))
}

/** Tab in the last cell of a table: a new row at the end. Returns the cell to go to. */
export function appendTableRow(wb: Workbook, id: string, opts?: CmdOpts): CellAddress {
  const { table: t } = need(wb, id)
  const at = lastDataRow(t) + 1
  insertTableRows(wb, id, at, 1, { label: 'Insert table row', ...opts })
  return { row: at, col: t.range.start.col }
}

// ---------------------------------------------------------------------------
// Keeping tables consistent with other edits
// ---------------------------------------------------------------------------

/** Header and totals cells changed in this transaction: rename columns, restore blank headers, read totals. */
function syncTables(wb: Workbook, cs: ChangeSet): void {
  if (!tableUpkeep.on) return
  for (const [sheetId, keys] of [...cs.cells]) {
    const sheet = wb.getSheet(sheetId)
    if (!sheet?.props.tables.length) continue
    for (const { id } of [...sheet.props.tables]) {
      const t = sheet.props.tables.find((x) => x.id === id)!
      const c0 = t.range.start.col
      qualifyCells(wb, sheet, t, keys)
      if (t.headerRow) {
        const hit = t.columns.map((_, i) => i).filter((i) => keys.has(cellKey(t.range.start.row, c0 + i)))
        const names = new Map<number, string>()
        if (hit.length) {
          const wrong = hit.filter((i) => headerText(wb, sheet, t.range.start.row, c0 + i) !== t.columns[i].name)
          const used = new Set(t.columns.filter((_, i) => !wrong.includes(i)).map((c) => c.name.toLowerCase()))
          const texts = wrong.map((i) => headerText(wb, sheet, t.range.start.row, c0 + i))
          const typed = new Set([...used, ...texts.map((x) => x.toLowerCase())])
          wrong.forEach((i, k) => {
            const name = texts[k] ? uniqueColumn(texts[k], used) : freshColumn(new Set([...used, ...typed]))
            used.add(name.toLowerCase())
            if (name !== t.columns[i].name) names.set(i, name)
          })
          if (names.size) applyColumnNames(wb, sheet, t, names)
          for (const i of hit) setHeaderCell(wb, sheet, t.range.start.row, c0 + i, names.get(i) ?? t.columns[i].name)
        }
      }
      if (t.totalsRow) {
        const now = sheet.props.tables.find((x) => x.id === id)!
        const row = now.range.end.row
        let changed = false
        const columns = now.columns.map((c, i) => {
          if (!keys.has(cellKey(row, c0 + i))) return c
          const next = readTotals(sheet, row, c0 + i, c, now.name)
          if (JSON.stringify(next) !== JSON.stringify(c)) changed = true
          return next
        })
        if (changed) put(wb, sheet, id, { ...now, columns })
      }
    }
  }
}
commitHooks.push(syncTables)

/** Formulas entered in the table get its name in references written without it ([@Qty]). */
function qualifyCells(wb: Workbook, sheet: Sheet, t: TableDef, keys: ReadonlySet<number>): void {
  const { start, end } = t.range
  const fix = (key: number) => {
    const c = sheet.cells.peek(key)
    if (c?.formula === undefined || !c.formula.includes('[')) return
    const formula = qualifyStructured(c.formula, t.name)
    if (formula !== c.formula) wb.setCell(sheet.id, Math.floor(key / MAX_COLS), key % MAX_COLS, { value: null, formula, ...(c.styleId ? { styleId: c.styleId } : {}), ...(c.arrayRange ? { arrayRange: c.arrayRange } : {}) })
  }
  if ((end.row - start.row + 1) * (end.col - start.col + 1) <= keys.size) {
    for (let r = start.row; r <= end.row; r++) for (let c = start.col; c <= end.col; c++) if (keys.has(cellKey(r, c))) fix(cellKey(r, c))
    return
  }
  for (const key of [...keys]) if (rangeContains(t.range, { row: Math.floor(key / MAX_COLS), col: key % MAX_COLS })) fix(key)
}

/** The column's totals settings as its cell in the total row says. */
function readTotals(sheet: Sheet, row: number, col: number, c: TableColumn, tableName: string): TableColumn {
  const { totalsFunction, totalsFormula: _f, totalsLabel: _l, ...rest } = c
  const cell = sheet.cells.peek(cellKey(row, col))
  if (!cell || (cell.value === null && cell.formula === undefined)) return totalsFunction === 'none' ? { ...rest, totalsFunction } : rest
  if (cell.formula === undefined) return { ...rest, totalsLabel: typeof cell.value === 'string' ? cell.value : formatCellValue(cell.value, undefined, userRegion()).text }
  const norm = (f: string) => localStructured(f, tableName).replace(/\s+/g, '').toUpperCase()
  const known = TOTALS_FUNCTIONS.find((f) => f.code !== undefined && norm(totalsFormulaText(f.id, c.name)!) === norm(cell.formula!))
  return known ? { ...rest, totalsFunction: known.id } : { ...rest, totalsFunction: 'custom', totalsFormula: cell.formula }
}

/** Tables cut and pasted as a whole go with their cells; called by moveRange inside its transaction. */
export function moveTables(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, dRow: number, dCol: number): void {
  if (!tableUpkeep.on) return
  const src = wb.getSheet(fromSheetId)!
  const inside = (r: RangeAddress, b: RangeAddress) => rangeContains(b, r.start) && rangeContains(b, r.end)
  const moving = src.props.tables.filter((t) => inside(t.range, from))
  const dest: RangeAddress = { start: { row: from.start.row + dRow, col: from.start.col + dCol }, end: { row: from.end.row + dRow, col: from.end.col + dCol } }
  const ids = new Set(moving.map((t) => t.id))
  const shifted = moving.map((t) => ({ ...t, range: { start: { row: t.range.start.row + dRow, col: t.range.start.col + dCol }, end: { row: t.range.end.row + dRow, col: t.range.end.col + dCol } } }))
  const dst = wb.getSheet(toSheetId)!
  // A table completely pasted over is gone.
  const over = dst.props.tables.filter((t) => !ids.has(t.id) && inside(t.range, dest)).map((t) => t.id)
  if (!moving.length && !over.length) return
  if (fromSheetId !== toSheetId && moving.length) wb.setSheetProp(fromSheetId, 'tables', src.props.tables.filter((t) => !ids.has(t.id)))
  wb.setSheetProp(toSheetId, 'tables', [...dst.props.tables.filter((t) => !ids.has(t.id) && !over.includes(t.id)), ...shifted])
}

/** Refuse a cut / paste that would leave a table with half its cells or put one table over another. */
export function assertTablesMovable(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, dest: RangeAddress): void {
  const inside = (r: RangeAddress, b: RangeAddress) => rangeContains(b, r.start) && rangeContains(b, r.end)
  const moving = wb.getSheet(fromSheetId)!.props.tables.filter((t) => inside(t.range, from))
  if (!moving.length) return
  const ids = new Set(moving.map((t) => t.id))
  if (wb.getSheet(toSheetId)!.props.tables.some((t) => !ids.has(t.id) && rangesIntersect(t.range, dest) && !inside(t.range, dest))) throw new Error('A table cannot overlap another table.')
}

/**
 * Copies of a sheet's tables for a duplicated sheet, with new unique names. `names` (old name in upper
 * case -> new name) goes to `retargetTables` once the copy is in the workbook.
 */
export function duplicateTables(wb: Workbook, tables: TableDef[]): { tables: TableDef[]; names: Map<string, string> } {
  const used = new Set<string>()
  const names = new Map<string, string>()
  if (!tableUpkeep.on) return { tables: [], names }
  const copies = tables.map((t) => {
    const name = uniqueTableName(wb, t.name, used)
    used.add(name.toUpperCase())
    names.set(t.name.toUpperCase(), name)
    // a query fills one table: copies are plain ones
    return { ...structuredClone(t), id: newId('table'), name, columns: t.columns.map(({ query: _q, ...c }) => c) }
  })
  return { tables: copies, names }
}

/** Sheet rows were inserted: calculated columns fill their new cells (Excel). */
export function dressInsertedRows(wb: Workbook, sheetId: string, at: number, count: number): void {
  const sheet = wb.getSheet(sheetId)!
  for (const t of sheet.props.tables) {
    if (at > firstDataRow(t) - 1 && at + count - 1 <= lastDataRow(t) && t.columns.some((c) => c.calculatedFormula !== undefined)) dressRows(wb, sheet, t.id, at, count)
  }
}

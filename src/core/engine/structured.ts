/**
 * Structured references as text: formatting them, and rewriting the ones in a formula when a table or
 * one of its columns is renamed, removed or turned back into a plain range.
 */
import { colToLetters, quoteSheetName, type RangeAddress } from '../model/address'
import { firstDataRow, lastDataRow } from '../model/tables'
import type { TableDef } from '../model/types'
import { parseStructured, type StructSpec } from './parser'
import { tokenize } from './tokenizer'

/** Column name as written inside [brackets]: [ ] # ' and @ are escaped with an apostrophe. */
export const escapeColumn = (name: string) => name.replace(/[[\]#'@]/g, "'$&")

/** Names that need their own brackets after "@" (anything but letters, digits, "_" and "."). */
const plainAfterAt = (name: string) => /^[\p{L}\p{N}_.\\]+$/u.test(name)

export function formatStructured(spec: StructSpec): string {
  const table = spec.table ?? ''
  const cols = spec.col1 === undefined ? '' : `[${escapeColumn(spec.col1)}]` + (spec.col2 !== undefined && spec.col2 !== spec.col1 ? `:[${escapeColumn(spec.col2)}]` : '')
  const range = spec.col2 !== undefined && spec.col2 !== spec.col1
  if (spec.specials.length === 1 && spec.specials[0] === '#This Row') {
    if (!cols) return `${table}[@]`
    return `${table}[@${!range && plainAfterAt(spec.col1!) ? spec.col1 : cols}]`
  }
  if (!spec.specials.length) {
    if (!cols) return table || '[#Data]'
    return range ? `${table}[${cols}]` : `${table}${cols}`
  }
  const items = spec.specials.map((s) => `[${s}]`)
  if (!cols && items.length === 1) return `${table}${items[0]}`
  return `${table}[${[...items, ...(cols ? [cols] : [])].join(',')}]`
}

/** The same reference in the long form files need: always with the table's name and [#This Row]. */
export function formatStructuredFile(spec: StructSpec): string {
  if (!spec.specials.includes('#This Row')) return formatStructured(spec)
  const cols = spec.col1 === undefined ? '' : `,[${escapeColumn(spec.col1)}]` + (spec.col2 !== undefined && spec.col2 !== spec.col1 ? `:[${escapeColumn(spec.col2)}]` : '')
  return cols ? `${spec.table ?? ''}[[#This Row]${cols}]` : `${spec.table ?? ''}[#This Row]`
}

/**
 * Rewrite the structured references of a formula. `map` gets each one (a bare table name comes as a
 * spec without columns and specials) and returns its new text, or null to keep it as written.
 */
export function mapStructured(formula: string, map: (spec: StructSpec, bareName: boolean) => string | null, isTable?: (name: string) => boolean): string {
  let changed = false
  const parts: string[] = []
  for (const t of tokenize(formula)) {
    let next: string | null = null
    if (t.type === 'structured' && !t.error) {
      try {
        next = map(parseStructured(t), false)
      } catch {
        next = null
      }
    } else if (t.type === 'name' && t.sheet === undefined && isTable?.(t.text)) next = map({ table: t.text, specials: [] }, true)
    if (next !== null && next !== t.text) changed = true
    parts.push(next ?? t.text)
  }
  return changed ? parts.join('') : formula
}

/**
 * The structured reference Excel inserts when `range` is pointed at while editing a formula, or null
 * when the range is not a nameable part of the table (then a plain reference is used).
 * `at`: the cell holding the formula, when it is on the table's sheet.
 */
export function structuredRefFor(t: TableDef, range: RangeAddress, at: { row: number; col: number } | null): string | null {
  const tr = t.range
  const { start, end } = range
  if (start.row < tr.start.row || end.row > tr.end.row || start.col < tr.start.col || end.col > tr.end.col) return null
  const allCols = start.col === tr.start.col && end.col === tr.end.col
  const inside = !!at && at.row >= tr.start.row && at.row <= tr.end.row && at.col >= tr.start.col && at.col <= tr.end.col
  const name = (c: number) => t.columns[c - tr.start.col]?.name
  const spec: StructSpec = { table: t.name, specials: [] }
  if (!allCols || t.columns.length === 1) {
    spec.col1 = name(start.col)
    if (end.col !== start.col) spec.col2 = name(end.col)
    if (spec.col1 === undefined) return null
  }
  const d1 = firstDataRow(t)
  const d2 = lastDataRow(t)
  const rows = (a: number, b: number) => start.row === a && end.row === b
  if (d2 >= d1 && rows(d1, d2) && !(d1 === d2 && at?.row === d1)) {
    // the data body: no item specifier
  } else if (t.headerRow && rows(tr.start.row, tr.start.row)) spec.specials = ['#Headers']
  else if (t.totalsRow && rows(tr.end.row, tr.end.row)) spec.specials = ['#Totals']
  else if (rows(tr.start.row, tr.end.row)) spec.specials = ['#All']
  else if (t.headerRow && rows(tr.start.row, d2)) spec.specials = ['#Headers', '#Data']
  else if (t.totalsRow && rows(d1, tr.end.row)) spec.specials = ['#Data', '#Totals']
  else if (at && start.row === end.row && start.row === at.row && start.row >= d1 && start.row <= d2) {
    spec.specials = ['#This Row']
  } else return null
  // Inside the table the name is left out (Excel does the same for [@Col] and [Col]).
  if (inside && (spec.col1 !== undefined || spec.specials.length)) spec.table = undefined
  return formatStructured(spec)
}

/** A1 text for a structured reference (Convert to Range). `row` = the formula's row, for "@". */
export function structuredToA1(t: TableDef, spec: StructSpec, row: number | null, sheetName: string | undefined): string {
  const tr = t.range
  const find = (n: string) => t.columns.findIndex((c) => c.name.toLowerCase() === n.toLowerCase())
  let c1 = tr.start.col
  let c2 = tr.end.col
  if (spec.col1 !== undefined) {
    const a = find(spec.col1)
    const b = spec.col2 !== undefined ? find(spec.col2) : a
    if (a < 0 || b < 0) return '#REF!'
    c1 = tr.start.col + Math.min(a, b)
    c2 = tr.start.col + Math.max(a, b)
  }
  const sp = new Set(spec.specials)
  let r1 = firstDataRow(t)
  let r2 = Math.max(r1, lastDataRow(t))
  let abs = '$'
  if (sp.has('#This Row')) {
    r1 = r2 = row ?? r1
    abs = ''
  } else if (sp.has('#All')) {
    r1 = tr.start.row
    r2 = tr.end.row
  } else if (sp.size) {
    if ((sp.has('#Headers') && !t.headerRow) || (sp.has('#Totals') && !t.totalsRow)) return '#REF!'
    if (sp.has('#Headers') && !sp.has('#Data') && !sp.has('#Totals')) r1 = r2 = tr.start.row
    else if (sp.has('#Totals') && !sp.has('#Data') && !sp.has('#Headers')) r1 = r2 = tr.end.row
    else {
      if (sp.has('#Headers')) r1 = tr.start.row
      if (sp.has('#Totals')) r2 = tr.end.row
    }
  }
  const cell = (r: number, c: number) => `$${colToLetters(c)}${abs}${r + 1}`
  const text = r1 === r2 && c1 === c2 ? cell(r1, c1) : `${cell(r1, c1)}:${cell(r2, c2)}`
  return sheetName === undefined ? text : `${quoteSheetName(sheetName)}!${text}`
}

/**
 * Inside a table people write [@Qty]; the model (like files) always keeps the table's name, so that the
 * formula means the same wherever it is copied. `qualifyStructured` adds it, `localStructured` hides it
 * for the formula bar and the cell editor.
 */
export function qualifyStructured(formula: string, tableName: string): string {
  return mapStructured(formula, (spec) => (spec.table === undefined ? formatStructured({ ...spec, table: tableName }) : null))
}

export function localStructured(formula: string, tableName: string): string {
  if (!formula.includes('[')) return formula
  const up = tableName.toUpperCase()
  return mapStructured(formula, (spec) => (spec.table?.toUpperCase() === up && (spec.col1 !== undefined || spec.specials.length > 0) ? formatStructured({ ...spec, table: undefined }) : null))
}

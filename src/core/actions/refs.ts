/**
 * Which arguments of the tools name cells, so that a step can be moved with the active cell and shown
 * and filled in properly. A test holds this against the schemas of the tool API.
 */
import { colToLetters, lettersToCol, MAX_COLS, MAX_ROWS } from '../model/address'
import { translateFormulaText } from '../engine/adjust'

/**
 * ref: A1 reference(s), comma-separated where the tool takes several; formula: with or without "=";
 * typed: what is typed into a cell (a formula when it starts with "="); either: the same elsewhere; line: a row number or column
 * letters after `axis`; row: a row number; col: column letters.
 */
export type RefKind = 'ref' | 'formula' | 'typed' | 'either' | 'line' | 'row' | 'col'

/** `a[]`: every item of a list, `a{}`: the keys of a record. */
const ONE = { range: 'ref' } as const
export const TOOL_REFS: Record<string, Record<string, RefKind>> = {
  write_range: { range: 'ref', 'values[][]': 'typed', 'values[][].formula': 'formula' },
  set_formulas: { range: 'ref', 'formulas[][]': 'formula' },
  fill: { source: 'ref', range: 'ref' },
  clear_range: ONE, format_range: ONE, set_borders: ONE, merge_cells: ONE, select_range: ONE,
  insert_delete: { at: 'line', range: 'ref' }, resize: { from: 'line', to: 'line' }, hide: { from: 'line', to: 'line' },
  sheet_operation: {},
  sort_range: { range: 'ref', 'keys[].column': 'col', 'keys[].row': 'row' },
  set_autofilter: { range: 'ref', 'columns{}': 'col' },
  replace: ONE,
  freeze_panes: {},
  conditional_format: { range: 'ref', 'rules[].formula': 'formula', 'rules[].values[]': 'either' },
  data_validation: { range: 'ref', 'data.formulas[]': 'either' },
  defined_name: { range: 'ref', formula: 'formula' },
  table: { range: 'ref', at: 'row', formula: 'formula', 'data.columns[].calculatedFormula': 'formula', 'data.columns[].totalsFormula': 'formula' },
  outline: { from: 'line', to: 'line', range: 'ref' },
  subtotal: { range: 'ref', groupBy: 'col', 'columns[]': 'col' },
  check_errors: ONE,
  go_to_special: { range: 'ref', cell: 'ref' },
  paste_special: { source: 'ref', range: 'ref' },
  advanced_filter: { range: 'ref', criteria: 'ref', copyTo: 'ref' },
  goal_seek: { cell: 'ref', changing: 'ref' },
  data_table: { range: 'ref', rowInput: 'ref', columnInput: 'ref' },
  scenario: { cells: 'ref', results: 'ref' },
  solver: { objective: 'ref', changing: 'ref', 'constraints[].cells': 'ref', 'constraints[].value': 'formula' },
  forecast_sheet: { range: 'ref', timeline: 'ref', values: 'ref' },
  consolidate: { at: 'ref', 'sources[]': 'ref' },
  analysis_tool: { input: 'ref', input2: 'ref', output: 'ref' },
  rich_text: ONE,
  cell_style: ONE,
  theme: {},
  shape: { at: 'ref', 'data.textLink': 'ref', 'data.control.cell': 'ref', 'data.control.range': 'ref' },
  checkbox: ONE, comment: ONE, hyperlink: ONE,
  recalculate: {},
  clean_data: { range: 'ref', 'columns[]': 'col' },
  sparkline: { range: 'ref', data: 'ref' },
  page_setup: { 'data.printArea': 'ref' },
  data_source: {},
  pivot_table: { source: 'ref', destination: 'ref', cell: 'ref' },
  chart: {
    dataRange: 'ref', at: 'ref', 'data.titleRef': 'formula',
    'data.series[].values': 'formula', 'data.series[].categories': 'formula', 'data.series[].xValues': 'formula', 'data.series[].sizes': 'formula'
  },
  protection: ONE
}

type Json = Record<string, unknown>
const isObject = (v: unknown): v is Json => !!v && typeof v === 'object' && !Array.isArray(v)
export type VisitRef = (value: string | number, kind: RefKind, axis: 'row' | 'col') => string | number

/** A copy of `args` with every argument that names cells passed through `visit`. */
export function mapRefs(tool: string, args: Json, visit: VisitRef): Json {
  const table = Object.hasOwn(TOOL_REFS, tool) ? TOOL_REFS[tool] : {}
  const copy = structuredClone(args)
  const axis = args.axis === 'col' ? 'col' : 'row'
  const call = (v: unknown, kind: RefKind) => (typeof v === 'string' || typeof v === 'number' ? visit(v, kind, axis) : v)
  for (const [path, kind] of Object.entries(table)) walk(copy, path, (v) => call(v, kind))
  return copy
}

function walk(node: unknown, path: string, fn: (v: unknown) => unknown): void {
  const m = /^([^.[{]+)((?:\[\])*)(\{\})?(?:\.(.+))?$/.exec(path)
  if (!m || !isObject(node) || !Object.hasOwn(node, m[1])) return
  const [, key, lists, keys, rest] = m, depth = lists.length / 2
  if (keys) {
    const rec = node[key]
    if (isObject(rec)) node[key] = Object.fromEntries(Object.entries(rec).map(([k, v]) => [String(fn(k)), v]))
    return
  }
  const down = (v: unknown, n: number): unknown => {
    if (n > 0) return Array.isArray(v) ? v.map((x) => down(x, n - 1)) : v
    if (rest === undefined) return fn(v)
    walk(v, rest, fn)
    return v
  }
  node[key] = down(node[key], depth)
}

const PART = /^(\$?)([A-Za-z]{1,3})?(\$?)(\d{1,7})?$/
class OffSheet extends Error {
  constructor(what: string) { super(`${what} would lie outside the sheet from here.`) }
}
const row = (n: number, by: number, all: string): number => { const r = n + by; if (r < 1 || r > MAX_ROWS) throw new OffSheet(all); return r }
const col = (letters: string, by: number, all: string): string => { const c = lettersToCol(letters) + by; if (c < 0 || c >= MAX_COLS) throw new OffSheet(all); return colToLetters(c) }

/** "A1:B3", "Sheet1!$A1", "C:D", "2:4", also several with commas. Text that is no reference stays. */
export function shiftRef(text: string, dRow: number, dCol: number): string {
  if (!dRow && !dCol) return text
  return text.split(/,(?=(?:[^']*'[^']*')*[^']*$)/).map((one) => {
    const bang = one.lastIndexOf('!'), head = one.slice(0, bang + 1), parts = one.slice(bang + 1).trim().split(':')
    if (parts.length > 2) return one
    const hits = parts.map((p) => PART.exec(p))
    if (hits.some((h) => !h || (h[2] === undefined && h[4] === undefined))) return one
    // A lone word or number ("new", "12") is a name, not a column or row.
    if (parts.length === 1 && (hits[0]![2] === undefined || hits[0]![4] === undefined)) return one
    return head + hits.map((h) => {
      const [, a, c, b, r] = h!
      const absRow = c === undefined ? a || b : b
      return (c === undefined ? '' : a + (a ? c : col(c, dCol, one.trim()))) + (r === undefined ? '' : absRow + (absRow ? r : row(Number(r), dRow, one.trim())))
    }).join(':')
  }).join(',')
}

/** {Name}: an input or something an earlier step made. Array constants such as {1,2} or {"a";"b"} are not. */
export const PLACEHOLDERS = /\{[\p{L}_][\p{L}\p{N} _.-]*\}/gu
const placeholder = new RegExp(PLACEHOLDERS.source, 'u')

/** One argument moved by a distance. Where something is still to be filled in, nothing moves. */
export function shiftArg(v: string | number, kind: RefKind, axis: 'row' | 'col', dRow: number, dCol: number): string | number {
  if (kind === 'line') kind = axis
  if (typeof v === 'number') return kind === 'row' ? row(v, dRow, `Row ${v}`) : v
  if (placeholder.test(v) && kind !== 'formula' && kind !== 'typed' && kind !== 'either') return v
  switch (kind) {
    case 'ref': return shiftRef(v, dRow, dCol)
    case 'col': return /^[A-Za-z]{1,3}$/.test(v) ? col(v, dCol, `Column ${v}`) : v
    case 'row': return /^\d+$/.test(v) ? String(row(Number(v), dRow, `Row ${v}`)) : v
    case 'typed': case 'either': return v.length > 1 && v.startsWith('=') ? '=' + moveFormula(v.slice(1), dRow, dCol) : v
    case 'formula': return v.startsWith('=') ? '=' + moveFormula(v.slice(1), dRow, dCol) : moveFormula(v, dRow, dCol)
    default: return v
  }
}

/** As copying the formula that far does; what leaves the sheet becomes #REF!, as in Excel. */
function moveFormula(f: string, dRow: number, dCol: number): string {
  const held: string[] = []
  const masked = f.replace(PLACEHOLDERS, (m) => `_held${held.push(m) - 1}_`)
  const moved = translateFormulaText(masked, { row: 0, col: 0 }, { row: dRow, col: dCol })
  return held.length ? moved.replace(/_held(\d+)_/g, (m, i) => held[Number(i)] ?? m) : moved
}

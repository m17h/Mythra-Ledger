/**
 * Structured references while a formula is being edited: what pointing at a table inserts, which cells
 * a reference covers (for the coloured boxes), and completion of table names, columns and items.
 */
import { parseRange, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { TableDef } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { findTable, tableAt } from '@core/model/tables'
import { escapeColumn, structuredRefFor, structuredToA1 } from '@core/engine/structured'
import { parseStructured } from '@core/engine/parser'
import { tokenize } from '@core/engine/tokenizer'
import { invariantFormula, localFormula } from '@core/locale/formulaText'
import type { ColoredRef } from '../formula/tokens'
import { REF_COLORS } from '../formula/tokens'

interface EditPlace { sheetId: string; row: number; col: number }

/** Reference text for a pointed range inside a table, or null for a plain reference. */
export function pointText(sheet: Sheet, range: RangeAddress, edit: EditPlace): string | null {
  const t = tableAt(sheet, range.start.row, range.start.col)
  const ref = t && structuredRefFor(t, range, edit.sheetId === sheet.id ? { row: edit.row, col: edit.col } : null)
  return ref ? localFormula(ref) : null
}

/** The structured references of a formula being edited with the sheet and cells they cover. */
export function structuredRefs(wb: Workbook, text: string, edit: EditPlace): { start: number; end: number; text: string; sheetId: string; range: RangeAddress }[] {
  if (!text.startsWith('=') || !wb.sheets.some((s) => s.props.tables.length)) return []
  const out: { start: number; end: number; text: string; sheetId: string; range: RangeAddress }[] = []
  let at = 1
  for (const tok of tokenize(invariantFormula(text).slice(1))) {
    const start = at
    at += tok.text.length
    let spec: ReturnType<typeof parseStructured> | null = null
    if (tok.type === 'structured' && !tok.error) {
      try { spec = parseStructured(tok) } catch { continue }
    } else if (tok.type === 'name' && tok.sheet === undefined) spec = { table: tok.text, specials: [] }
    if (!spec) continue
    const own = tableAt(wb.getSheet(edit.sheetId), edit.row, edit.col)
    const hit = spec.table === undefined ? (own ? { sheet: wb.getSheet(edit.sheetId)!, table: own } : undefined) : findTable(wb, spec.table)
    if (!hit) continue
    if (spec.table !== undefined && hit.table.name.toLowerCase() !== spec.table.toLowerCase()) continue
    const a1 = structuredToA1(hit.table, spec, hit.sheet.id === edit.sheetId ? edit.row : null, undefined)
    const range = parseRange(a1.replace(/\$/g, ''))
    if (range) out.push({ start, end: at, text: tok.text, sheetId: hit.sheet.id, range })
  }
  return out
}

/** The A1 references' colours continued over the structured ones, in order of position. */
export function withStructured(a1: ColoredRef[], structured: ReturnType<typeof structuredRefs>): (ColoredRef & { sheetId?: string })[] {
  if (!structured.length) return a1
  const inside = (r: ColoredRef) => structured.some((s) => r.token.start < s.end && r.token.end > s.start)
  const all: (ColoredRef & { sheetId?: string })[] = [
    ...a1.filter((r) => !inside(r)),
    ...structured.map((s) => ({ token: { type: 'ref' as const, text: s.text, start: s.start, end: s.end, range: s.range }, color: '', sheetId: s.sheetId }))
  ].sort((x, y) => x.token.start - y.token.start)
  const colors = new Map<string, string>()
  return all.map((r) => {
    const key = r.token.text.replace(/\$/g, '').toUpperCase()
    let color = colors.get(key)
    if (!color) colors.set(key, (color = REF_COLORS[colors.size % REF_COLORS.length]))
    return { ...r, color }
  })
}

export interface StructuredItem {
  name: string
  description: string
  /** Replaces the text from `start` to the caret. */
  insert: string
}

const ITEMS: [string, string][] = [
  ['#All', 'The whole table: headers, data and total row'],
  ['#Data', 'The data rows'],
  ['#Headers', 'The header row'],
  ['#Totals', 'The total row']
]
const plain = (name: string) => /^[\p{L}\p{N}_.\\]+$/u.test(name)

/** Completion inside brackets: `Table1[`, `Table1[Sa`, `[@`, `Table1[[#Totals],[`. Null outside them. */
export function structuredCompletion(wb: Workbook, text: string, caret: number, edit: EditPlace): { start: number; prefix: string; items: StructuredItem[] } | null {
  if (!text.startsWith('=')) return null
  // Walk to the caret: the brackets still open there, outside strings. ' escapes the next character.
  let inStr = false
  const open: number[] = []
  for (let i = 1; i < caret; i++) {
    const ch = text[i]
    if (!open.length && ch === '"') inStr = !inStr
    if (inStr) continue
    if (open.length && ch === "'") { i++; continue }
    if (ch === '[') open.push(i)
    else if (ch === ']') open.pop()
  }
  if (inStr || !open.length || open.length > 2) return null
  const next = text[caret]
  if (next !== undefined && /[\p{L}\p{N}_#]/u.test(next)) return null
  const name = /[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.exec(text.slice(0, open[0]))?.[0]
  const t: TableDef | undefined = name ? findTable(wb, name)?.table : tableAt(wb.getSheet(edit.sheetId), edit.row, edit.col)
  if (!t) return null
  const nested = open.length === 2
  let start = open[open.length - 1] + 1
  let at = false
  if (text[start] === '@') { at = true; start++ }
  const outerAt = nested && text[open[0] + 1] === '@'
  const prefix = text.slice(start, caret)
  if (/[[\],;]/.test(prefix)) return null
  const low = prefix.replace(/'(.)/g, '$1').toLowerCase()
  const items: StructuredItem[] = []
  for (const c of t.columns) {
    if (!c.name.toLowerCase().startsWith(low)) continue
    const esc = escapeColumn(c.name)
    // after "@" a name with spaces or symbols needs brackets of its own
    items.push({ name: c.name, description: at || outerAt ? `${c.name} in this row` : `Column of ${t.name}`, insert: at && !plain(c.name) ? `[${esc}]]` : `${esc}]` })
  }
  if (!at && !outerAt) {
    if (!nested && '@'.startsWith(low)) items.push({ name: '@ - This Row', description: 'The same row as the formula', insert: '@' })
    for (const [n, d] of ITEMS) {
      if (!n.toLowerCase().startsWith(low)) continue
      if ((n === '#Headers' && !t.headerRow) || (n === '#Totals' && !t.totalsRow)) continue
      items.push({ name: n, description: d, insert: `${n}]` })
    }
  }
  if (!items.length) return null
  return { start, prefix, items }
}

/** Tables offered while typing a name in a formula. */
export function tableNames(wb: Workbook, prefix: string): { name: string; description: string }[] {
  const up = prefix.toUpperCase()
  return wb.sheets.flatMap((s) => s.props.tables.filter((t) => t.name.toUpperCase().startsWith(up)).map((t) => ({ name: t.name, description: `Table on ${s.name}` })))
}

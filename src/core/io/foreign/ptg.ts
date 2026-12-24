/**
 * Formulas of binary workbooks (.xls and .xlsb) as text the way .xlsx files hold it. They are stored
 * as a stack program ("ptgs") that is nearly the same in all versions; only operand sizes differ.
 */
import { colToLetters as colName } from '../../model/address'
import { Bytes, errorText } from './bytes'
import { FUNCTIONS } from './functions'

/** 5: Excel 5/95, 8: Excel 97-2003, 12: .xlsb. */
export type Biff = 5 | 8 | 12
/** Something no text can be made of: the cell keeps its value. */
export class NoFormula extends Error {}

export interface FormulaContext {
  biff: Biff
  /** "Sheet1" or "Sheet1:Sheet3" of an external sheet index; null: deleted. Throws NoFormula for other workbooks. */
  sheets(index: number): string | null
  /** The same for Excel 5, where the formula names the sheets itself. */
  sheets5?(index: number, first: number, last: number): string | null
  /** Text of a defined name (1-based). */
  name(index: number): string
  /** A name of another sheet, workbook or add-in. */
  nameX(sheetIndex: number, index: number): string
  /** Structured reference: the table's name and column names. */
  table?(id: number): { name: string; columns: string[]; columnAt?: number } | undefined
  /** One-byte characters (Excel 5). */
  ansi?(b: Uint8Array): string
}

const BINARY = ['+', '-', '*', '/', '^', '&', '<', '<=', '=', '>=', '>', '<>', ' ', ',', ':']
/** Text longer than this is refused (Excel's own limit is 8192 characters). */
const MAX_TEXT = 65536

export const quoteSheet = (name: string): string => (/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !/^([a-z]{1,3}\d+|r\d*c?\d*|c\d*|true|false)$/i.test(name) ? name : `'${name.replace(/'/g, "''")}'`)
const quoteSheets = (names: string): string => {
  const parts = names.split(':')
  return parts.every((p) => quoteSheet(p) === p) ? names : `'${names.replace(/'/g, "''")}'`
}
const column = (s: string): string => s.replace(/['#[\]@]/g, "'$&")

/**
 * `at`: for shared formulas, conditional formats and the like, whose relative references are
 * distances from that cell. `extra` holds the array constants, which follow the formula.
 */
export function formulaText(code: Uint8Array, extra: Uint8Array, ctx: FormulaContext, at?: { row: number; col: number }): string {
  const { biff } = ctx, r = new Bytes(code), x = new Bytes(extra), stack: string[] = []
  const maxRow = biff === 12 ? 1048576 : biff === 8 ? 65536 : 16384, maxCol = biff === 12 ? 16384 : 256
  const home = at ?? { row: 0, col: 0 }
  const push = (s: string): void => { if (s.length > MAX_TEXT) throw new NoFormula('too long'); stack.push(s) }
  const pop = (): string => { const s = stack.pop(); if (s === undefined) throw new NoFormula('bad stack'); return s }
  const row = (): number => (biff === 12 ? r.u32() : r.u16())
  /** Row and column of a corner; `offset`: relative parts are distances from `at` (negative ones wrap around). */
  const corner = (rawRow: number, rawCol: number, offset: boolean): { row: number; col: number; absRow: boolean; absCol: boolean } => {
    let ro = rawRow, co = rawCol, relRow: boolean, relCol: boolean
    if (biff === 5) { relRow = (rawRow & 0x8000) !== 0; relCol = (rawRow & 0x4000) !== 0; ro = rawRow & 0x3fff; co = rawCol & 0xff }
    else { relRow = (rawCol & 0x8000) !== 0; relCol = (rawCol & 0x4000) !== 0; co = rawCol & (biff === 12 ? 0x3fff : 0xff) }
    if (offset && relRow) ro = (((ro + home.row) % maxRow) + maxRow) % maxRow
    if (offset && relCol) co = (((co + home.col) % maxCol) + maxCol) % maxCol
    if (ro >= maxRow) throw new NoFormula('row')
    return { row: ro, col: co, absRow: !relRow, absCol: !relCol }
  }
  const colNumber = (): number => (biff === 5 ? r.u8() : r.u16())
  const rowText = (c: ReturnType<typeof corner>): string => (c.absRow ? '$' : '') + (c.row + 1)
  const colText = (c: ReturnType<typeof corner>): string => (c.absCol ? '$' : '') + colName(c.col)
  const ref = (offset: boolean): string => { const ro = row(), c = corner(ro, colNumber(), offset); return colText(c) + rowText(c) }
  const area = (offset: boolean): string => {
    const r1 = row(), r2 = row(), c1 = colNumber(), c2 = colNumber(), a = corner(r1, c1, offset), b = corner(r2, c2, offset)
    if (a.row === 0 && b.row === maxRow - 1) return colText(a) + ':' + colText(b)
    if (a.col === 0 && b.col === maxCol - 1) return rowText(a) + ':' + rowText(b)
    return colText(a) + rowText(a) + ':' + colText(b) + rowText(b)
  }
  const REF_SIZE = biff === 12 ? 6 : biff === 8 ? 4 : 3, AREA_SIZE = REF_SIZE * 2
  /** The sheet prefix of a 3-D reference; null when the sheet is gone. */
  const prefix = (): string | null => {
    const i = r.u16()
    if (biff !== 5) { const s = ctx.sheets(i); return s === null ? null : quoteSheets(s) + '!' }
    r.skip(8)
    const first = r.u16(), last = r.u16(), s = ctx.sheets5?.((i << 16) >> 16, first, last) ?? null
    return s === null ? null : quoteSheets(s) + '!'
  }
  const call = (id: number, count: number): void => {
    let name: string
    if (id === 255) { name = ''; if (count < 1) throw new NoFormula('call') } else {
      const f = FUNCTIONS.get(id)
      if (!f) throw new NoFormula(`function ${id}`)
      name = f[0]
    }
    if (count > stack.length) throw new NoFormula('bad stack')
    const args = stack.splice(stack.length - count)
    if (id === 255) name = args.shift()!
    push(`${name}(${args.join(',')})`)
  }

  while (r.left) {
    const b = r.u8(), id = b & 0x60 ? (b & 0x1f) | 0x20 : b
    if (id >= 0x03 && id <= 0x11) { const right = pop(); push(pop() + BINARY[id - 3] + right); continue }
    switch (id) {
      case 0x12: push('+' + pop()); break
      case 0x13: push('-' + pop()); break
      case 0x14: push(pop() + '%'); break
      case 0x15: push('(' + pop() + ')'); break
      case 0x16: push(''); break
      case 0x17: {
        let s: string
        if (biff === 12) s = r.utf16(r.u16())
        else { const n = r.u8(); s = biff === 5 ? (ctx.ansi ?? ((v) => String.fromCharCode(...v)))(r.bytes(n)) : r.u8() & 1 ? r.utf16(n) : r.latin(n) }
        push('"' + s.replace(/"/g, '""') + '"')
        break
      }
      case 0x18: {
        if (r.u8() !== 0x19 || biff !== 12) throw new NoFormula('extended token')
        r.skip(2)
        const flags = r.u16(), table = ctx.table?.(r.u32()), c1 = r.u16(), c2 = r.u16()
        if (!table) throw new NoFormula('table')
        push(structured(table, flags, c1, c2))
        break
      }
      case 0x19: {
        const kind = r.u8()
        if (kind & 0x04) r.skip((r.u16() + 1) * 2)
        else { r.skip(2); if (kind & 0x10) call(4, 1) }
        break
      }
      case 0x1c: push(errorText(r.u8())); break
      case 0x1d: push(r.u8() ? 'TRUE' : 'FALSE'); break
      case 0x1e: push(String(r.u16())); break
      case 0x1f: push(numberText(r.f64())); break
      case 0x20: r.skip(biff === 12 ? 14 : 7); push(arrayText(x, biff, ctx)); break
      case 0x21: { const f = r.u16(), args = FUNCTIONS.get(f)?.[1]; if (args === undefined) throw new NoFormula(`function ${f}`); call(f, args); break }
      case 0x22: { const n = r.u8() & 0x7f, f = r.u16() & 0x7fff; call(f, n); break }
      case 0x23: { const i = biff === 5 ? r.u16() : r.u32(); if (biff === 5) r.skip(12); push(ctx.name(i)); break }
      case 0x24: push(ref(false)); break
      case 0x25: push(area(false)); break
      // Results kept with unions and the like; the expression itself follows.
      case 0x26: r.skip(6); x.skip(biff === 12 ? x.u32() * 16 : x.u16() * (biff === 8 ? 8 : 6)); break
      case 0x27: case 0x28: r.skip(6); break
      case 0x29: r.skip(2); break
      case 0x2a: r.skip(REF_SIZE); push('#REF!'); break
      case 0x2b: r.skip(AREA_SIZE); push('#REF!'); break
      case 0x2c: push(ref(true)); break
      case 0x2d: push(area(true)); break
      case 0x39: {
        if (biff === 5) { const s = r.i16(); r.skip(8); const n = r.u16(); r.skip(12); push(ctx.nameX(s, n)) }
        else { const s = r.u16(); push(ctx.nameX(s, r.u32())) }
        break
      }
      case 0x3a: { const p = prefix(), t = ref(at !== undefined); push(p === null ? '#REF!' : p + t); break }
      case 0x3b: { const p = prefix(), t = area(at !== undefined); push(p === null ? '#REF!' : p + t); break }
      case 0x3c: { const p = prefix(); r.skip(REF_SIZE); push((p ?? '') + '#REF!'); break }
      case 0x3d: { const p = prefix(); r.skip(AREA_SIZE); push((p ?? '') + '#REF!'); break }
      default: throw new NoFormula(`token ${b}`)
    }
  }
  if (stack.length !== 1) throw new NoFormula('bad stack')
  return stack[0]
}

export function numberText(n: number): string {
  if (!Number.isFinite(n)) return '#NUM!'
  return String(n).toUpperCase()
}

function arrayText(x: Bytes, biff: Biff, ctx: FormulaContext): string {
  let cols: number, rows: number
  if (biff === 12) { rows = x.u32(); cols = x.u32() } else { cols = x.u8(); cols = biff === 8 ? cols + 1 : cols || 256; rows = x.u16() + 1 }
  if (rows * cols > x.left || rows * cols > 1_000_000) throw new NoFormula('array')
  const lines: string[] = []
  for (let i = 0; i < rows; i++) {
    const line: string[] = []
    for (let j = 0; j < cols; j++) {
      const type = x.u8()
      let s: string
      if (biff === 12) {
        if (type === 0) s = numberText(x.f64())
        else if (type === 1) s = text(x.utf16(x.u16()))
        else if (type === 2) s = x.u8() ? 'TRUE' : 'FALSE'
        else if (type === 4) { s = errorText(x.u8()); x.skip(3) } else throw new NoFormula('array value')
      } else if (type === 1) s = numberText(x.f64())
      else if (type === 2) { const n = biff === 5 ? x.u8() : x.u16(); s = text(biff === 5 ? (ctx.ansi ?? ((v) => String.fromCharCode(...v)))(x.bytes(n)) : x.u8() & 1 ? x.utf16(n) : x.latin(n)) }
      else if (type === 4) { s = x.u8() ? 'TRUE' : 'FALSE'; x.skip(7) }
      else if (type === 16) { s = errorText(x.u8()); x.skip(7) }
      else if (type === 0) { s = '""'; x.skip(8) } else throw new NoFormula('array value')
      line.push(s)
    }
    lines.push(line.join(','))
  }
  return '{' + lines.join(';') + '}'
}
const text = (s: string): string => '"' + s.replace(/"/g, '""') + '"'

/** Table1[[#Headers],[Qty]:[Price]] */
function structured(t: { name: string; columns: string[]; columnAt?: number }, flags: number, c1: number, c2: number): string {
  // Column part: none, one, or a range; items: all, headers, data, totals, this row.
  const kind = flags & 3, items: string[] = []
  for (const [bit, name] of [[4, '#All'], [8, '#Headers'], [16, '#Data'], [32, '#Totals'], [64, '#This Row']] as const) if (flags & bit) items.push(`[${name}]`)
  const col = (i: number): string => { const n = t.columns[i]; if (n === undefined) throw new NoFormula('table column'); return `[${column(n)}]` }
  const cols = kind === 0 ? '' : kind === 1 ? col(c1) : `${col(c1)}:${col(c2)}`
  if (!items.length && !cols) return `${t.name}[]`
  if (!items.length && kind === 1) return t.name + cols
  if (items.length === 1 && !cols) return t.name + items[0]
  return `${t.name}[${[...items, ...(cols ? [cols] : [])].join(',')}]`
}

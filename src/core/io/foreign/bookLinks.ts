/** Links to other workbooks in binary files (.xls and .xlsb): their records, as entries of `Workbook.links`. */
import type { LinkCells, WorkbookLink } from '../../links/model'
import type { CellValue, ErrorCode } from '../../model/types'
import { colToLetters } from '../../model/address'
import { Bytes, errorText } from './bytes'
import { NoFormula, quoteSheet } from './ptg'

/** Path (and, in Excel 5, sheet) of the encoded form .xls files use. Undefined: data of another program (DDE, OLE). */
export function virtualPath(s: string, sheets = false): { path: string; sheet?: string } | undefined {
  let p: string
  const web = /^\x01\x05[^](.*)$/s.exec(s)
  if (web) p = web[1].replace(/\x03/g, '/')
  else if (s[0] === '\x01') p = s.slice(1).replace(/^\x01@/, '\\\\').replace(/^\x01([^])/, '$1:\\').replace(/^\x02/, '\\').replace(/\x04/g, '..\\').replace(/\x03/g, '\\')
  else if (s.includes('\x03')) return undefined
  else p = s
  p = p.replace(/[\0-\x1f]/g, '')
  const m = sheets ? /^(.*)\[([^[\]]+)\]([^[\]]*)$/s.exec(p) : null
  if (m) return { path: m[1] + m[2], sheet: m[3] || undefined }
  return p.trim() ? { path: p } : undefined
}

export class BookLink {
  private cells: LinkCells | null = null
  /** `number`: its place among the links of the workbook, as formulas say it. */
  constructor(readonly link: WorkbookLink, readonly number: number) {}

  private sheet(i: number): string | null { return this.link.sheets[i]?.name ?? null }
  /** "[1]Sheet1" or "[1]Sheet1:Sheet3"; null: that sheet was not found there. */
  sheets(first: number, last: number): string | null {
    const a = this.sheet(first), b = this.sheet(last)
    return a === null || b === null ? null : `[${this.number}]${a === b ? a : `${a}:${b}`}`
  }
  /** A name defined there (1-based), as a formula has it. */
  name(i: number): string {
    const n = this.link.names[i - 1]
    if (!n) throw new NoFormula('name')
    return `'[${this.number}]${(n.sheet ?? '').replace(/'/g, "''")}'!${n.name}`
  }
  /** `on`: 1-based number of the sheet the name belongs to, 0 for the workbook's. */
  addName(name: string, on: number, code?: Uint8Array): void {
    const sheet = on > 0 ? this.sheet(on - 1) ?? undefined : undefined, refersTo = code?.length ? this.reference(code) : undefined
    this.link.names.push({ name, ...(refersTo ? { refersTo } : {}), ...(sheet !== undefined ? { sheet } : {}) })
  }
  /** What a name there stands for: these files only say it for plain references. */
  private reference(code: Uint8Array): string | undefined {
    const r = new Bytes(code), kind = r.u8()
    if (kind === 0x1c) return errorText(r.u8())
    if (kind !== 0x3a && kind !== 0x3b) return kind === 0x3c || kind === 0x3d ? '#REF!' : undefined
    const a = this.sheet(r.i16()), b = this.sheet(r.i16())
    if (a === null || b === null) return '#REF!'
    const row1 = r.u16(), row2 = kind === 0x3b ? r.u16() : row1, col1 = r.u16(), col2 = kind === 0x3b ? r.u16() : col1
    const row = (n: number, c: number) => (c & 0x8000 ? '' : '$') + (n + 1), col = (c: number) => (c & 0x4000 ? '' : '$') + colToLetters(c & 0x3fff)
    const at = kind === 0x3a ? col(col1) + row(row1, col1)
      : row1 === 0 && row2 === 0xffff ? `${col(col1)}:${col(col2)}` : (col1 & 0x3fff) === 0 && (col2 & 0x3fff) === 0xff ? `${row(row1, col1)}:${row(row2, col2)}`
        : `${col(col1)}${row(row1, col1)}:${col(col2)}${row(row2, col2)}`
    return `${a === b ? quoteSheet(a) : `'${`${a}:${b}`.replace(/'/g, "''")}'`}!${at}`
  }

  /** The values of a sheet follow. */
  table(sheet: number, missing: boolean): void {
    this.cells = null
    const s = this.link.sheets[sheet]
    if (!s) return
    s.cells = this.cells = s.cells ?? { rows: [], cols: [], values: [] }
    if (missing) s.missing = true
  }
  cell(row: number, col: number, value: CellValue): void {
    const c = this.cells
    if (c && value !== null) { c.rows.push(row); c.cols.push(col); c.values.push(value) }
  }
  /** The model has cells by row and then by column, each once. */
  finish(): void {
    for (const { cells: c } of this.link.sheets) {
      if (!c || c.rows.every((r, i) => !i || r > c.rows[i - 1] || (r === c.rows[i - 1] && c.cols[i] > c.cols[i - 1]))) continue
      const at = new Map(c.rows.map((r, i) => [r * 16384 + c.cols[i], c.values[i]])), keys = [...at.keys()].sort((a, b) => a - b)
      c.rows = keys.map((k) => Math.floor(k / 16384)); c.cols = keys.map((k) => k % 16384); c.values = keys.map((k) => at.get(k)!)
    }
  }
}
export const linkError = (code: number): CellValue => ({ type: 'error', code: errorText(code) as ErrorCode })

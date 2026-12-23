/** Writing reports (scenario summary, Solver reports, analysis tools ...): cells, styles and widths. */
import { formatAddress, quoteSheetName, type CellAddress } from '../model/address'
import type { BorderEdge, CellData, CellStyle, CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import { validateSheetName } from './index'

export type ReportValue = CellValue | { formula: string }

const line = (style: BorderEdge['style'], color = '#000000'): BorderEdge => ({ style, color })
export const REPORT = {
  thin: line('thin'), medium: line('medium'), grayThin: line('thin', '#808080'), grayMedium: line('medium', '#808080')
}

/** A free sheet name: `base`, or `base 2`, `base 3` ... (`first` 1: always numbered). */
export function reportSheetName(wb: Workbook, base: string, first?: 1): string {
  for (let i = first ?? 0; ; i++) {
    const n = i === 0 ? '' : ` ${first ? i : i + 1}`
    const name = base.slice(0, 31 - n.length) + n
    if (!validateSheetName(wb, name)) return name
  }
}

/** Writes cells of a report. Use inside a transaction. */
export class Report {
  private width = new Map<number, number>()

  constructor(private wb: Workbook, readonly sheetId: string, readonly at: CellAddress = { row: 0, col: 0 }) {}

  private get sheet() { return this.wb.getSheet(this.sheetId)! }

  /** `fit: false`: the text may run over (titles, notes). */
  put(row: number, col: number, value: ReportValue, style?: CellStyle, fit = true): this {
    const r = this.at.row + row, c = this.at.col + col
    const old = this.sheet.cells.styleIdOf(r, c) ?? 0
    const styleId = style ? this.wb.styles.apply(old, style) : old
    const data: CellData = value !== null && typeof value === 'object' && 'formula' in value ? { value: null, formula: value.formula } : { value }
    if (styleId) data.styleId = styleId
    this.wb.setCell(this.sheetId, r, c, data)
    if (fit) this.note(row, col)
    return this
  }

  row(row: number, col: number, values: ReportValue[], style?: CellStyle, fit = true): this {
    values.forEach((v, i) => this.put(row, col + i, v, style, fit))
    return this
  }

  style(r1: number, c1: number, r2: number, c2: number, style: CellStyle): this {
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const row = this.at.row + r, col = this.at.col + c
      const cell = this.sheet.getCell(row, col)
      this.wb.setCell(this.sheetId, row, col, { value: cell?.value ?? null, ...(cell?.formula !== undefined ? { formula: cell.formula } : {}), styleId: this.wb.styles.apply(cell?.styleId, style) })
    }
    return this
  }

  private note(row: number, col: number): void {
    const r = this.at.row + row, c = this.at.col + col, sheet = this.sheet
    const style = this.wb.styles.get(sheet.styleIdAt(r, c))
    const v = sheet.getValue(r, c)
    const text = v === null ? '' : formatCellValue(v, style.numberFormat).text
    const px = Math.ceil(Math.min(text.length, 60) * 7 * ((style.font?.size ?? 11) / 11) * (style.font?.bold ? 1.08 : 1) + 10)
    this.width.set(c, Math.max(this.width.get(c) ?? 0, px))
  }

  /** Widen the columns to what was put into them; never narrower than they are, unless `exact`. */
  fit(exact = false): this {
    for (const [c, px] of this.width) if (exact || px > this.sheet.colWidth(c)) this.wb.setColWidth(this.sheetId, c, exact ? Math.max(24, px) : px)
    return this
  }
}

/** A cell for people to read: the name that stands for it, else `$B$3` (`Sheet2!$B$3` from another sheet). */
export function cellLabel(wb: Workbook, sheetId: string, cell: CellAddress, from = sheetId): string {
  const name = wb.getSheet(sheetId)?.name ?? '', at = formatAddress(cell, true, true)
  const refs = new Set([`${name}!${at}`.toLowerCase(), `${quoteSheetName(name)}!${at}`.toLowerCase()])
  const n = wb.names.find((x) => refs.has(x.formula.toLowerCase()) && !x.hidden && (!x.scopeSheetId || x.scopeSheetId === sheetId))
  return n?.name ?? (from === sheetId ? at : `${quoteSheetName(name)}!${at}`)
}

/** What Excel's reports call a cell: the text left of it and the text above it. */
export function describeCell(wb: Workbook, sheetId: string, cell: CellAddress): string {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return ''
  const text = (r: number, c: number) => { const v = sheet.getValue(r, c); return typeof v === 'string' && v.trim() ? v.trim() : null }
  let left: string | null = null, above: string | null = null
  for (let c = cell.col - 1; c >= 0 && !left; c--) left = text(cell.row, c)
  for (let r = cell.row - 1; r >= Math.max(0, cell.row - 1000) && !above; r--) above = text(r, cell.col)
  return [left, above].filter(Boolean).join(' ')
}

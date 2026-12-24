/** Data > Remove Duplicates and Text to Columns on a given range. */
import type { RangeAddress } from '../model/address'
import type { CellData } from '../model/types'
import type { TableDef } from '../model/types'
import type { Workbook } from '../model/workbook'
import { numberText } from '../engine/values'
import { invariantInput } from '../locale/formulaText'
import { region } from '../locale/region'
import { clearRange, setCellInput, type CmdOpts } from './index'
import { deleteTableRows } from './tables'

export interface DuplicateOptions {
  header?: boolean
  /** Sheet columns to compare (default: all of the range). */
  columns?: number[]
  /** The rows belong to this table, which gets shorter instead of keeping empty rows. */
  table?: TableDef
}

/** Keeps the first row of each combination of values and moves the rest up. */
export function removeDuplicateRows(wb: Workbook, sheetId: string, region: RangeAddress, o: DuplicateOptions = {}, opts?: CmdOpts): { removed: number; kept: number } {
  const sheet = wb.getSheet(sheetId)!, left = region.start.col, width = region.end.col - left + 1
  const compare = o.columns ?? Array.from({ length: width }, (_, i) => left + i)
  const start = region.start.row + (o.header ? 1 : 0)
  const seen = new Set<string>(), keep: number[] = []
  for (let r = start; r <= region.end.row; r++) {
    const key = JSON.stringify(compare.map((c) => {
      const v = sheet.getValue(r, c)
      return typeof v === 'string' ? v.toLowerCase() : v
    }))
    if (!seen.has(key)) {
      seen.add(key)
      keep.push(r)
    }
  }
  const removed = Math.max(0, region.end.row - start + 1 - keep.length)
  if (!removed) return { removed, kept: keep.length }
  const engine = wb.engine
  wb.transact(opts?.label ?? 'Remove duplicates', () => {
    const snaps = keep.map((r) => Array.from({ length: width }, (_, i) => sheet.getCell(r, left + i)).map((c) => (c ? { ...c } : undefined)))
    snaps.forEach((row, i) =>
      row.forEach((c, j) => {
        const dest = { row: start + i, col: left + j }
        if (!c) return wb.setCell(sheetId, dest.row, dest.col, undefined)
        const data: CellData = { value: c.formula !== undefined ? null : c.value }
        if (c.formula !== undefined) data.formula = engine ? engine.translateFormula(c.formula, { row: keep[i], col: dest.col }, dest) : c.formula
        if (c.styleId) data.styleId = c.styleId
        wb.setCell(sheetId, dest.row, dest.col, data)
      })
    )
    if (o.table) deleteTableRows(wb, o.table.id, start + keep.length, region.end.row)
    else clearRange(wb, sheetId, { start: { row: start + keep.length, col: left }, end: region.end }, 'all')
  }, opts?.origin ?? 'user')
  return { removed, kept: keep.length }
}

/** Splits the texts of one column into the columns from there on. Without a delimiter the likeliest is taken. */
export function splitColumn(wb: Workbook, sheetId: string, range: RangeAddress, delimiter?: string, opts?: CmdOpts): { delimiter: string; columns: number } {
  if (range.start.col !== range.end.col) throw new Error('Text to Columns can only convert one column at a time.')
  const sheet = wb.getSheet(sheetId)!, texts: string[] = []
  for (let row = range.start.row; row <= range.end.row; row++) {
    const v = sheet.getValue(row, range.start.col)
    texts.push(typeof v === 'string' ? v : v === null ? '' : typeof v === 'number' ? numberText(v, region()) : String(v))
  }
  const sample = texts.join('\n')
  // A comma between digits is a decimal sign in some regions, and those separate with semicolons.
  const r = region(), has = (d: string) => (d === ',' && r.decimal === ',' ? /,(?!\d)/.test(sample) : sample.includes(d))
  const by = delimiter ?? (r.list === ';' ? ['\t', ';', ',', '|'] : ['\t', ',', ';', '|']).find(has) ?? ' '
  let columns = 1
  wb.transact(opts?.label ?? 'Text to Columns', () => {
    texts.forEach((t, i) => {
      if (!t) return
      const parts = t.split(by).map((s) => s.trim())
      columns = Math.max(columns, parts.length)
      parts.forEach((p, j) => setCellInput(wb, sheetId, range.start.row + i, range.start.col + j, invariantInput(p)))
    })
  }, opts?.origin ?? 'user')
  return { delimiter: by, columns }
}

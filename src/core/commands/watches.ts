/** Formulas > Watch Window: cells to keep an eye on. Kept per sheet, as files store them. */
import { colToLetters, MAX_COLS, type CellAddress, type RangeAddress } from '../model/address'
import { formatCellValue } from '../format'
import { shownFormula } from '../model/protection'
import type { Workbook } from '../model/workbook'
import type { CmdOpts } from './index'

export interface WatchRow {
  sheetId: string
  sheet: string
  row: number
  col: number
  /** A name that stands for exactly this cell. */
  name: string
  value: string
  formula: string
}

const MAX_WATCHES = 1000

export function addWatches(wb: Workbook, sheetId: string, ranges: RangeAddress[], opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return
  const list: CellAddress[] = [...(sheet.props.watches ?? [])]
  const had = list.length
  const has = new Set(list.map((c) => `${c.row},${c.col}`))
  for (const r of ranges) for (let row = r.start.row; row <= r.end.row; row++) for (let col = r.start.col; col <= r.end.col; col++) {
    if (has.has(`${row},${col}`)) continue
    if (list.length >= MAX_WATCHES) throw new Error(`A sheet can have at most ${MAX_WATCHES} watched cells. Select fewer cells.`)
    has.add(`${row},${col}`)
    list.push({ row, col })
  }
  if (list.length === had) return
  wb.transact(opts?.label ?? 'Add watch', () => wb.setSheetProp(sheetId, 'watches', list), opts?.origin ?? 'user')
}

export function deleteWatches(wb: Workbook, cells: { sheetId: string; row: number; col: number }[], opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Delete watch', () => {
    for (const id of new Set(cells.map((c) => c.sheetId))) {
      const list = wb.getSheet(id)?.props.watches
      if (!list) continue
      const left = list.filter((w) => !cells.some((c) => c.sheetId === id && c.row === w.row && c.col === w.col))
      wb.setSheetProp(id, 'watches', left.length ? left : undefined)
    }
  }, opts?.origin ?? 'user')
}

export function watchRows(wb: Workbook): WatchRow[] {
  const plain = (s: string) => s.replace(/'/g, '').toLowerCase()
  return wb.sheets.flatMap((s) => (s.props.watches ?? []).map(({ row, col }) => {
    const c = s.cells.peek(row * MAX_COLS + col)
    const ref = plain(`${s.name}!$${colToLetters(col)}$${row + 1}`)
    const name = wb.names.find((n) => plain(n.formula) === ref)?.name ?? ''
    const value = c && c.value !== null ? formatCellValue(c.value, wb.styles.get(s.styleIdAt(row, col)).numberFormat).text : ''
    return { sheetId: s.id, sheet: s.name, row, col, name, value, formula: shownFormula(wb, s, row, col) === undefined ? '' : '=' + shownFormula(wb, s, row, col) }
  }))
}

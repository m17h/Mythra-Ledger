/**
 * Test support: the pre-rewrite sortRange (setCell of toCellData for every destination), kept as
 * the per-cell reference the permutation sort (Workbook.permuteRows) must match, and `OLD`, the
 * live core with that sort, for lockstep runs through the differential harness.
 */
import { LIVE, type Impl } from '../__diff__/impl'
import * as cmd from '.'
import { toCellData, type Workbook } from '../model/workbook'
import type { Cell, CellData, CellValue, SortKey } from '../model/types'
import type { RangeAddress } from '../model/address'

function compareValues(a: CellValue, b: CellValue): number {
  const rank = (v: CellValue) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3)
  const ra = rank(a), rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'string' && typeof b === 'string') return a.localeCompare(b, undefined, { sensitivity: 'base', numeric: false })
  if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b)
  return 0
}
const isBlank = (v: CellValue) => v === null || v === ''

/** The pre-rewrite sortRange, verbatim apart from the keyed-note helper. */
export function oldSortRange(wb: Workbook, sheetId: string, range: RangeAddress, keys: SortKey[], hasHeader = false): void {
  const sheet = wb.getSheet(sheetId)!
  const body: RangeAddress = hasHeader ? { start: { row: range.start.row + 1, col: range.start.col }, end: range.end } : range
  if (body.end.row <= body.start.row) return
  const rows: { src: number; cells: (Cell | undefined)[] }[] = []
  for (let r = body.start.row; r <= body.end.row; r++) {
    const cells: (Cell | undefined)[] = []
    for (let c = body.start.col; c <= body.end.col; c++) cells.push(sheet.getCell(r, c))
    rows.push({ src: r, cells })
  }
  const sorted = rows.map((r, i) => ({ r, i })).sort((x, y) => {
    for (const k of keys) {
      const va = x.r.cells[k.col - body.start.col]?.value ?? null
      const vb = y.r.cells[k.col - body.start.col]?.value ?? null
      const ba = isBlank(va), bb = isBlank(vb)
      if (ba || bb) { if (ba && bb) continue; return ba ? 1 : -1 }
      const cmp = compareValues(va, vb)
      if (cmp !== 0) return k.descending ? -cmp : cmp
    }
    return x.i - y.i
  }).map((x) => x.r)
  // Same refusal as the live sort (a sort may not split or move a legacy array).
  cmd.assertSortKeepsArrays(sheet, body, sorted.map((r) => r.src - body.start.row))
  const engine = wb.engine
  const inside = (k: number) => { const r = Math.floor(k / 16384), c = k % 16384; return r >= body.start.row && r <= body.end.row && c >= body.start.col && c <= body.end.col }
  const byKey = new Map<number, { row: number; col: number; comment?: unknown; link?: unknown }>()
  const entry = (k: number) => { let e = byKey.get(k); if (!e) byKey.set(k, (e = { row: Math.floor(k / 16384), col: k % 16384 })); return e }
  for (const [k, v] of sheet.comments) if (inside(k)) entry(k).comment = v
  for (const [k, v] of sheet.hyperlinks) if (inside(k)) entry(k).link = v
  const destOf = new Map(sorted.map((row, i) => [row.src, body.start.row + i]))
  wb.transact('Sort', () => {
    if (byKey.size) {
      cmd.clearRange(wb, sheetId, body, 'comments')
      cmd.clearRange(wb, sheetId, body, 'hyperlinks')
      for (const n of byKey.values()) {
        const row = destOf.get(n.row)!
        if (n.comment) wb.setComment(sheetId, row, n.col, n.comment as never)
        if (n.link) wb.setHyperlink(sheetId, row, n.col, n.link as never)
      }
    }
    sorted.forEach((row, i) => {
      const destRow = body.start.row + i
      row.cells.forEach((cell, j) => {
        const col = body.start.col + j
        const data: CellData | undefined = cell ? toCellData(cell) : undefined
        if (data?.formula !== undefined && engine && row.src !== destRow) data.formula = engine.translateFormula(data.formula, { row: row.src, col }, { row: destRow, col })
        wb.setCell(sheetId, destRow, col, data)
      })
    })
  })
}

export const OLD: Impl = { ...LIVE, cmd: { ...LIVE.cmd, sortRange: oldSortRange } as typeof LIVE.cmd }

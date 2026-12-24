/** Checkboxes in cells: a cell format under which TRUE and FALSE show as a box to tick. */
import { cellKey, iterateRange, MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'
import type { Cell, CellStyle } from '../model/types'
import type { DeepReadonly } from '../model/styles'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { assertWholeArrays } from './arrays'
import { clearRange, formatRange, type CmdOpts } from './index'

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'
const cellsOf = (r: RangeAddress) => (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1)
/** Above this many cells only those down to the last used row get a FALSE. */
const FILL_LIMIT = 100_000

/** Does a cell show a checkbox? */
export const showsCheckbox = (style: DeepReadonly<CellStyle>, value: unknown): value is boolean => style.checkbox === true && typeof value === 'boolean'

function clipped(sheet: Sheet, r: RangeAddress): RangeAddress {
  if (cellsOf(r) <= FILL_LIMIT) return r
  const used = sheet.usedRange()
  const end = { row: Math.min(r.end.row, used?.end.row ?? 0), col: Math.min(r.end.col, used?.end.col ?? 0) }
  return { start: r.start, end: { row: Math.max(r.start.row, end.row), col: Math.max(r.start.col, end.col) } }
}

/** Insert > Checkbox: the format on every cell, and FALSE in the empty ones. */
export function insertCheckboxes(wb: Workbook, sheetId: string, ranges: RangeAddress[], opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(opts?.label ?? 'Insert checkbox', () => {
    for (const r of ranges) {
      formatRange(wb, sheetId, r, { checkbox: true }, opts)
      for (const { row, col } of iterateRange(clipped(sheet, r))) {
        const cell = sheet.cells.peek(cellKey(row, col))
        if ((cell && (cell.value !== null || cell.formula !== undefined || cell.spillParent)) || hiddenByMerge(sheet, row, col)) continue
        wb.setCell(sheetId, row, col, { value: false, styleId: sheet.styleIdAt(row, col) })
      }
    }
  }, origin(opts))
}
const hiddenByMerge = (sheet: Sheet, row: number, col: number): boolean => {
  const m = sheet.props.merges.length ? sheet.mergeAt(row, col) : null
  return !!m && (m.start.row !== row || m.start.col !== col)
}

/** The checkboxes of `ranges` that can be ticked: formulas say what theirs show. */
function boxes(wb: Workbook, sheet: Sheet, ranges: RangeAddress[]): { row: number; col: number; cell: Cell }[] {
  const out: { row: number; col: number; cell: Cell }[] = [], seen = new Set<number>()
  for (const r of ranges) for (const [a, cell] of sheet.cellsInRange(r)) {
    if (cell.formula !== undefined || cell.spillParent || typeof cell.value !== 'boolean' || seen.has(cellKey(a.row, a.col))) continue
    if (!wb.styles.get(sheet.styleIdAt(a.row, a.col)).checkbox) continue
    seen.add(cellKey(a.row, a.col))
    out.push({ row: a.row, col: a.col, cell })
  }
  return out
}
const put = (wb: Workbook, sheetId: string, b: { row: number; col: number; cell: Cell }, value: boolean): void =>
  wb.setCell(sheetId, b.row, b.col, { value, ...(b.cell.styleId ? { styleId: b.cell.styleId } : {}) })

/** Space or a click: ticks all of them unless all are ticked already. */
export function toggleCheckboxes(wb: Workbook, sheetId: string, ranges: RangeAddress[], opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!, all = boxes(wb, sheet, ranges)
  if (!all.length) return
  const to = all.some((b) => b.cell.value === false)
  wb.transact(opts?.label ?? (to ? 'Check' : 'Uncheck'), () => { for (const b of all) if (b.cell.value !== to) put(wb, sheetId, b, to) }, origin(opts))
}

/** Tick or untick the checkboxes of `ranges`; how many changed. */
export function setCheckboxes(wb: Workbook, sheetId: string, ranges: RangeAddress[], value: boolean, opts?: CmdOpts): number {
  const todo = boxes(wb, wb.getSheet(sheetId)!, ranges).filter((b) => b.cell.value !== value)
  if (todo.length) wb.transact(opts?.label ?? (value ? 'Check' : 'Uncheck'), () => { for (const b of todo) put(wb, sheetId, b, value) }, origin(opts))
  return todo.length
}

/**
 * The Delete key: clears contents. Ticked checkboxes are only unticked; where none is ticked they
 * go, with their format, as in Excel.
 */
export function deleteContents(wb: Workbook, sheetId: string, ranges: RangeAddress[], opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!, some = wb.styles.all().some((s) => s.checkbox), all = some ? boxes(wb, sheet, ranges) : []
  for (const r of ranges) assertWholeArrays(sheet, r)
  wb.transact(opts?.label ?? 'Clear contents', () => {
    if (all.some((b) => b.cell.value === true)) {
      const keep = new Map(all.map((b) => [cellKey(b.row, b.col), { ...b, cell: { ...b.cell } }]))
      for (const r of ranges) clearRange(wb, sheetId, r, 'contents', opts)
      for (const b of keep.values()) put(wb, sheetId, b, false)
      return
    }
    for (const r of ranges) {
      clearRange(wb, sheetId, r, 'contents', opts)
      if (!some) continue
      const line = (r.start.row === 0 && r.end.row === MAX_ROWS - 1) || (r.start.col === 0 && r.end.col === MAX_COLS - 1)
      if (line) { if (hasLineBoxes(wb, sheet, r)) formatRange(wb, sheetId, r, { checkbox: undefined }, opts); else unbox(wb, sheet, r) } else unbox(wb, sheet, r)
    }
  }, origin(opts))
}
const hasLineBoxes = (wb: Workbook, sheet: Sheet, r: RangeAddress): boolean =>
  [...sheet.colStyles].some(([c, id]) => c >= r.start.col && c <= r.end.col && wb.styles.get(id).checkbox) || [...sheet.rowStyles].some(([row, id]) => row >= r.start.row && row <= r.end.row && wb.styles.get(id).checkbox)
function unbox(wb: Workbook, sheet: Sheet, r: RangeAddress): void {
  for (const [a] of [...sheet.cellsInRange(r)]) {
    const id = sheet.styleIdAt(a.row, a.col)
    if (wb.styles.get(id).checkbox) wb.setCellStyleId(sheet.id, a.row, a.col, wb.styles.apply(id, { checkbox: undefined }))
  }
}

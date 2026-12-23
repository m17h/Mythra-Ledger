/**
 * What-If data tables. As in Excel, the results of a data table are one array formula,
 * {=TABLE(row input cell, column input cell)}: every cell of the result box holds that formula and the
 * box as `arrayRange`, so undo, the replica, AutoRecover, structural edits and the "part of an
 * array" checks treat it like any other array formula. The axis values are the cells directly above and
 * left of the box; the function itself is in engine/functions/whatif.ts.
 */
import { cellKey, formatAddress, parseAddress, parseRange, type CellAddress, type RangeAddress } from './address'
import type { Sheet } from './sheet'
import type { Cell, WorkbookProps } from './types'

const SHAPE = /^\s*TABLE\(\s*((?:'(?:[^']|'')*'!)?[^,()]*?)\s*,\s*((?:'(?:[^']|'')*'!)?[^,()]*?)\s*\)\s*$/i

/** Excel's answer to TABLE typed by hand. */
export const TYPED_TABLE = "That function isn't valid. Use Data > What-If Analysis > Data Table to make a data table."

export interface TableFormula {
  /** Reference text of the row input cell ('' = none, '#REF!' = deleted), as stored in the formula. */
  row: string
  col: string
}

export function parseTableFormula(formula: string | undefined): TableFormula | null {
  if (formula === undefined || !/^\s*TABLE\(/i.test(formula)) return null
  const m = SHAPE.exec(formula)
  return m && { row: m[1], col: m[2] }
}

export const isTableFormula = (formula: string | undefined): boolean => parseTableFormula(formula) !== null

/** The formula of a data table; `null` = no such input cell, 'deleted' = its cell is gone. */
export function tableFormula(row: CellAddress | 'deleted' | null, col: CellAddress | 'deleted' | null): string {
  const text = (a: CellAddress | 'deleted' | null) => (a === null ? '' : a === 'deleted' ? '#REF!' : formatAddress(a))
  return `TABLE(${text(row)},${text(col)})`
}

/**
 * An input cell of the formula: its address, 'deleted' or null (none). It is always a cell of the
 * table's own sheet: the commands refuse everything that would part the two, and files cannot say
 * anything else.
 */
export function tableInput(ref: string): CellAddress | 'deleted' | null {
  return ref ? parseAddress(ref) ?? 'deleted' : null
}

/** The box of the data table a cell is part of. */
export const tableBox = (cell: Pick<Cell, 'formula' | 'arrayRange'> | undefined): RangeAddress | null =>
  cell?.arrayRange && isTableFormula(cell.formula) ? cell.arrayRange : null

// ----- in files: <f t="dataTable" ref="B2:D5" dt2D="1" dtr="1" r1="A9" r2="A10"/> ------------------

/**
 * The `<f>` of a cell of a data table: '' for all but the first cell of the box (they hold plain
 * values in a file). Undefined: not a data table.
 */
export function tableToFile(formula: string, ref: string, cell: string): string | undefined {
  const f = parseTableFormula(formula)
  if (!f) return undefined
  if (ref !== cell && !ref.startsWith(cell + ':')) return ''
  const row = tableInput(f.row), col = tableInput(f.col)
  if (!row && !col) return ''
  const two = row !== null && col !== null
  const inputs = two ? [row, col] : [row ?? col!]
  const attrs = inputs.map((a, i) => (a === 'deleted' ? ` del${i + 1}="1"` : '') + ` r${i + 1}="${a === 'deleted' ? 'A1' : formatAddress(a as CellAddress)}"`).join('')
  return `<f t="dataTable" ref="${ref}" dt2D="${two ? 1 : 0}" dtr="${row !== null ? 1 : 0}"${attrs}/>`
}

/** A data table read from a file. */
export interface FileTable {
  ref: string
  formula: string
}

/** Make the cells of the box members of the table; the results in the file stay in them. */
export function applyFileTables(tables: readonly FileTable[], sheet: Sheet): void {
  for (const t of tables) {
    const box = parseRange(t.ref)
    if (!box || (box.end.row - box.start.row + 1) * (box.end.col - box.start.col + 1) > MAX_TABLE_CELLS) continue
    for (let row = box.start.row; row <= box.end.row; row++) {
      for (let col = box.start.col; col <= box.end.col; col++) {
        const key = cellKey(row, col), old = sheet.cells.peek(key)
        const cell: Cell = { value: old?.value ?? null, formula: t.formula, arrayRange: { start: { ...box.start }, end: { ...box.end } } }
        if (old?.styleId) cell.styleId = old.styleId
        sheet.cells.set(key, cell)
      }
    }
  }
}
/** A box a hand-made file could claim without having the cells for it. */
const MAX_TABLE_CELLS = 2_000_000

/** calcMode of <calcPr>. */
export const calcModeToFile = (m: WorkbookProps['calcMode']): string => (m === 'automatic' ? 'auto' : m)
export const calcModeFromFile = (m: string | undefined): WorkbookProps['calcMode'] => (m === 'manual' || m === 'autoNoTable' ? m : 'automatic')

const on = (v: string | undefined) => v === '1' || v === 'true'

/** The formula for the attributes of a `<f t="dataTable">`. */
export function tableFromFile(a: Record<string, string | undefined>): string | null {
  const input = (i: 1 | 2): CellAddress | 'deleted' => (on(a[`del${i}`]) ? 'deleted' : parseAddress((a[`r${i}`] ?? '').replace(/\$/g, '')) ?? 'deleted')
  if (!a.ref) return null
  if (on(a.dt2D)) return tableFormula(input(1), input(2))
  return on(a.dtr) ? tableFormula(input(1), null) : tableFormula(null, input(1))
}

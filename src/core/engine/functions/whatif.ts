/** TABLE: the array formula behind a What-If data table (model/dataTable.ts). */
import type { RangeAddress } from '../../model/address'
import type { Cell } from '../../model/types'
import type { FormulaEngine } from '../engine'
import { resolveRef, type Ctx } from '../evaluator'
import type { Node } from '../parser'
import { ERR, Matrix, RefValue, type Scalar } from '../values'
import { Substitution } from '../whatif'
import { define } from './registry'

define('What-If', [
  {
    name: 'TABLE', sig: 'TABLE([row_input], [column_input])', desc: 'The results of a data table. Made by Data > What-If Analysis > Data Table.', kinds: 'l', min: 2, max: 2,
    fn: ([rowRef, colRef]: Node[], ctx) => dataTable(rowRef, colRef, ctx)
  }
])

/** An input cell of the formula: null when there is none. */
function input(node: Node, ctx: Ctx): { sheetId: string; row: number; col: number } | null {
  if (node.type === 'missing') return null
  if (node.type !== 'ref') throw ERR.REF
  const v = resolveRef(node.ref, ctx.host, ctx.sheetId)
  const a = v instanceof RefValue ? v.single : undefined
  if (!a) throw ERR.REF
  return { sheetId: a.sheetId, row: a.r1, col: a.c1 }
}

function dataTable(rowRef: Node, colRef: Node, ctx: Ctx): Scalar | Matrix {
  const { host, sheetId } = ctx
  const engine = host instanceof Substitution ? host.engine : (host as FormulaEngine)
  const sheet = host.workbook.getSheet(sheetId)
  const box = sheet?.getCell(ctx.row, ctx.col)?.arrayRange
  // Typed like any other function: only the What-If command makes one.
  if (!sheet || !box) return ERR.VALUE
  const top = box.start.row, left = box.start.col
  const rows = box.end.row - top + 1, cols = box.end.col - left + 1
  if (engine.keepsTables && host === engine) {
    const kept = shownValues(sheet.cellsInRange(box), box)
    if (kept) return kept
  }
  const rowIn = input(rowRef, ctx), colIn = input(colRef, ctx)
  if (!rowIn && !colIn) return ERR.REF
  if (!top || !left) return ERR.REF
  const inputs = [rowIn, colIn].filter((x) => x !== null)
  const trial = new Substitution(engine, inputs, host)
  const across = Array.from({ length: cols }, (_, c) => host.readCell(sheetId, top - 1, left + c))
  const down = Array.from({ length: rows }, (_, r) => host.readCell(sheetId, top + r, left - 1))
  const out: Scalar[] = new Array(rows * cols)
  if (rowIn && colIn) {
    const formula = { sheetId, row: top - 1, col: left - 1 }
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) out[r * cols + c] = trial.set([across[c], down[r]]).value(formula)
  } else if (colIn) {
    for (let r = 0; r < rows; r++) {
      trial.set([down[r]])
      for (let c = 0; c < cols; c++) out[r * cols + c] = trial.value({ sheetId, row: top - 1, col: left + c })
    }
  } else {
    for (let c = 0; c < cols; c++) {
      trial.set([across[c]])
      for (let r = 0; r < rows; r++) out[r * cols + c] = trial.value({ sheetId, row: top + r, col: left - 1 })
    }
  }
  return new Matrix(rows, cols, out)
}

/** The results already in the cells ("automatic except for data tables"); null while there are none. */
function shownValues(cells: Iterable<[{ row: number; col: number }, Cell]>, box: RangeAddress): Matrix | null {
  const cols = box.end.col - box.start.col + 1, n = (box.end.row - box.start.row + 1) * cols
  const out: Scalar[] = new Array(n).fill(null)
  for (const [a, c] of cells) out[(a.row - box.start.row) * cols + a.col - box.start.col] = c.value
  return out.some((v) => v === null) ? null : new Matrix(n / cols, cols, out)
}

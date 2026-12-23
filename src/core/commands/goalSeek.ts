/**
 * Data › What-If Analysis › Goal Seek.
 *
 * Find the value of a constant input cell that makes a formula cell reach a target. Like Excel it
 * iterates up to Maximum Iterations (default 100) until the formula is within Maximum Change
 * (default 0.001) of the target, using the secant method with a bracketing/bisection fallback.
 *
 * Trial values are written without undo history so the sheet shows the result while the
 * "Goal Seek Status" dialog is open; `acceptGoalSeek` commits it as ONE undo step and
 * `revertGoalSeek` restores the original input.
 */
import type { CellAddress } from '../model/address'
import { formatAddress } from '../model/address'
import type { CellData, CellValue } from '../model/types'
import { toCellData, type Workbook } from '../model/workbook'
import type { CmdOpts } from './index'
import { isCellLocked, PROTECTED_CELL } from '../model/protection'

export interface GoalSeekRequest {
  sheetId: string
  /** Formula cell that should reach `target` ("Set cell"). */
  setCell: CellAddress
  target: number
  /** Constant cell to vary ("By changing cell"); may be on another sheet. */
  changingSheetId?: string
  changingCell: CellAddress
  maxIterations?: number
  maxChange?: number
}

export interface GoalSeekResult {
  found: boolean
  /** Value placed in the changing cell. */
  value: number
  /** Resulting value of the set cell. */
  result: CellValue
  iterations: number
  /** The changing cell before Goal Seek (restore with revertGoalSeek). */
  original: CellData | undefined
  /** Excel-style status text, e.g. "Goal Seeking with Cell B3 found a solution." */
  message: string
}

export class GoalSeekError extends Error {}

/** Validate a request; returns an error message (Excel's wording) or null. */
export function validateGoalSeek(wb: Workbook, req: GoalSeekRequest): string | null {
  const sheet = wb.getSheet(req.sheetId)
  const csheet = wb.getSheet(req.changingSheetId ?? req.sheetId)
  if (!sheet || !csheet) return 'Reference isn’t valid.'
  if (sheet.getCell(req.setCell.row, req.setCell.col)?.formula === undefined) return 'Cell must contain a formula.'
  const ch = csheet.getCell(req.changingCell.row, req.changingCell.col)
  if (ch?.formula !== undefined) return 'Cell must contain a value.'
  if (ch?.spillParent) return 'Cell must contain a value.'
  if (wb.guards && isCellLocked(wb, csheet, req.changingCell.row, req.changingCell.col)) return PROTECTED_CELL
  if (!Number.isFinite(req.target)) return 'Invalid value: To value must be a number.'
  if (req.sheetId === (req.changingSheetId ?? req.sheetId) && req.setCell.row === req.changingCell.row && req.setCell.col === req.changingCell.col) return 'Cell must contain a value.'
  return null
}

export function goalSeek(wb: Workbook, req: GoalSeekRequest): GoalSeekResult {
  const problem = validateGoalSeek(wb, req)
  if (problem) throw new GoalSeekError(problem)
  const sheet = wb.getSheet(req.sheetId)!
  const cid = req.changingSheetId ?? req.sheetId
  const csheet = wb.getSheet(cid)!
  const { row, col } = req.changingCell
  const existing = csheet.getCell(row, col)
  const original = existing ? toCellData(existing) : undefined
  const maxIter = Math.max(1, req.maxIterations ?? wb.props.iterativeCalc?.maxIterations ?? 100)
  const tol = Math.max(1e-12, req.maxChange ?? wb.props.iterativeCalc?.maxChange ?? 0.001)
  const target = req.target
  let iterations = 0

  const write = (x: number) => {
    wb.withoutHistory(() => wb.setCell(cid, row, col, { ...(original ?? { value: null }), value: x }), 'system')
    if (wb.props.calcMode === 'manual') wb.engine?.recalculate(false)
  }
  const resultValue = (): CellValue => sheet.getValue(req.setCell.row, req.setCell.col)
  /** f(x) = set cell - target; NaN when the formula gives an error or non-number. */
  const f = (x: number): number => {
    iterations++
    write(x)
    const v = resultValue()
    return typeof v === 'number' ? v - target : NaN
  }

  const start = typeof original?.value === 'number' ? original.value : 0
  let best = { x: start, fx: f(start) }
  const consider = (x: number, fx: number) => {
    if (Number.isFinite(fx) && (!Number.isFinite(best.fx) || Math.abs(fx) < Math.abs(best.fx))) best = { x, fx }
  }
  consider(start, best.fx)

  let x0 = start
  let f0 = best.fx
  let x1 = start !== 0 ? start * 1.01 + 0.001 * Math.sign(start) : 0.01
  let f1 = f(x1)
  consider(x1, f1)
  // Bracket [lo, hi] with f(lo), f(hi) of opposite signs once found.
  let lo: { x: number; fx: number } | null = null
  let hi: { x: number; fx: number } | null = null
  const noteBracket = (a: { x: number; fx: number }, b: { x: number; fx: number }) => {
    if (Number.isFinite(a.fx) && Number.isFinite(b.fx) && Math.sign(a.fx) !== Math.sign(b.fx)) {
      lo = a
      hi = b
    }
  }
  noteBracket({ x: x0, fx: f0 }, { x: x1, fx: f1 })

  while (Math.abs(best.fx) > tol && iterations < maxIter) {
    let x2: number
    if (lo && hi) {
      const L = lo as { x: number; fx: number }
      const H = hi as { x: number; fx: number }
      // secant inside the bracket, else bisect
      const s = Number.isFinite(f0) && Number.isFinite(f1) && f1 !== f0 ? x1 - (f1 * (x1 - x0)) / (f1 - f0) : NaN
      const inside = Number.isFinite(s) && s > Math.min(L.x, H.x) && s < Math.max(L.x, H.x)
      x2 = inside ? s : (L.x + H.x) / 2
    } else if (Number.isFinite(f0) && Number.isFinite(f1) && f1 !== f0) {
      x2 = x1 - (f1 * (x1 - x0)) / (f1 - f0)
      // Damp wild jumps before a bracket exists.
      const limit = Math.max(1, Math.abs(x1)) * 1e6
      if (!Number.isFinite(x2) || Math.abs(x2 - x1) > limit) x2 = x1 + Math.sign(x2 - x1 || 1) * limit
    } else if (!Number.isFinite(f1)) {
      // error region: step back towards the last good point
      x2 = (x0 + x1) / 2
    } else {
      // flat: expand the search
      x2 = x1 + (x1 - x0 || 1) * 2
    }
    const f2 = f(x2)
    consider(x2, f2)
    if (lo && hi) {
      const L = lo as { x: number; fx: number }
      if (Number.isFinite(f2)) {
        if (Math.sign(f2) === Math.sign(L.fx)) lo = { x: x2, fx: f2 }
        else hi = { x: x2, fx: f2 }
      }
    } else noteBracket({ x: x1, fx: f1 }, { x: x2, fx: f2 })
    x0 = x1
    f0 = f1
    x1 = x2
    f1 = f2
    if (lo && hi && Math.abs((lo as { x: number }).x - (hi as { x: number }).x) < 1e-15 * Math.max(1, Math.abs(x1))) break
  }

  write(best.x)
  const found = Number.isFinite(best.fx) && Math.abs(best.fx) <= tol
  const name = formatAddress(req.setCell)
  return {
    found,
    value: best.x,
    result: resultValue(),
    iterations,
    original,
    message: found ? `Goal Seeking with Cell ${name} found a solution.` : `Goal Seeking with Cell ${name} may not have found a solution.`
  }
}

/** OK in the status dialog: keep the found value as one undo step. */
export function acceptGoalSeek(wb: Workbook, req: GoalSeekRequest, res: GoalSeekResult, opts?: CmdOpts): void {
  const cid = req.changingSheetId ?? req.sheetId
  const { row, col } = req.changingCell
  // Put the original back silently so the undo step records original -> result.
  wb.withoutHistory(() => wb.setCell(cid, row, col, res.original), 'system')
  wb.transact(opts?.label ?? 'Goal Seek', () => wb.setCell(cid, row, col, { ...(res.original ?? { value: null }), value: res.value }), opts?.origin ?? 'user')
}

/** Cancel in the status dialog: restore the changing cell. */
export function revertGoalSeek(wb: Workbook, req: GoalSeekRequest, res: GoalSeekResult): void {
  const cid = req.changingSheetId ?? req.sheetId
  wb.withoutHistory(() => wb.setCell(cid, req.changingCell.row, req.changingCell.col, res.original), 'system')
  if (wb.props.calcMode === 'manual') wb.engine?.recalculate(false)
}

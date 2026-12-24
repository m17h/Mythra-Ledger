/** Trace Precedents / Dependents / Error and the list of circular references. Read-only. */
import { cellKey, MAX_COLS, type CellAddress, type RangeAddress } from '../model/address'
import { isError } from '../model/types'
import { isFormulaHidden } from '../model/protection'
import type { Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import { getEngine } from '../engine'

export interface TraceArrow {
  from: { sheetId: string; range: RangeAddress }
  to: { sheetId: string; row: number; col: number }
  /** The cell the arrow comes from holds an error. */
  error: boolean
  /** 1 = direct. */
  level: number
}
export interface TraceResult {
  arrows: TraceArrow[]
  /** Levels that have arrows (at most the ones asked for). */
  levels: number
  /** The list was cut off. */
  more: boolean
}

const MAX_ARROWS = 2000
const one = (c: CellAddress): RangeAddress => ({ start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } })

function hasError(sheet: Sheet | undefined, r: RangeAddress): boolean {
  if (!sheet) return false
  const used = sheet.usedRange()
  if (!used) return false
  const rows = Math.min(r.end.row, used.end.row) - r.start.row + 1
  const cols = Math.min(r.end.col, used.end.col) - r.start.col + 1
  if (rows <= 0 || cols <= 0 || rows * cols > 200_000) return false
  for (let row = r.start.row; row < r.start.row + rows; row++) for (let col = r.start.col; col < r.start.col + cols; col++) if (isError(sheet.getValue(row, col))) return true
  return false
}

/** Formula cells inside a range, at most `limit`. */
function formulasIn(sheet: Sheet, r: RangeAddress, limit: number): CellAddress[] {
  const out: CellAddress[] = []
  const used = sheet.usedRange()
  if (!used) return out
  for (let col = r.start.col; col <= Math.min(r.end.col, used.end.col) && out.length < limit; col++)
    sheet.cells.someInColumn(col, (row, c) => {
      if (c.formula !== undefined) out.push({ row, col })
      return out.length >= limit
    }, r.start.row, Math.min(r.end.row, used.end.row))
  return out
}

/** What a cell reads. A formula hidden by sheet protection does not tell. */
function precedentsOf(wb: Workbook, sheetId: string, at: CellAddress): { sheetId: string; range: RangeAddress }[] {
  const s = wb.getSheet(sheetId)
  return s && isFormulaHidden(wb, s, at.row, at.col) ? [] : getEngine(wb)?.getPrecedents(sheetId, at.row, at.col) ?? []
}

/**
 * Arrows for `levels` levels of precedents or dependents of a cell. As in Excel the trail stops at
 * another sheet, unless `acrossSheets`.
 */
export function traceArrows(wb: Workbook, sheetId: string, at: CellAddress, kind: 'precedents' | 'dependents', levels = 1, acrossSheets = false): TraceResult {
  const engine = getEngine(wb)
  const arrows: TraceArrow[] = []
  if (!engine) return { arrows, levels: 0, more: false }
  const id = (s: string, c: CellAddress) => `${s}:${cellKey(c.row, c.col)}`
  const seen = new Set([id(sheetId, at)])
  let front: { sheetId: string; at: CellAddress }[] = [{ sheetId, at }]
  let reached = 0
  let more = false
  for (let level = 1; level <= levels && front.length && !more; level++) {
    const next: typeof front = []
    const visit = (s: string, c: CellAddress) => {
      if (seen.has(id(s, c)) || (s !== sheetId && !acrossSheets)) return
      seen.add(id(s, c))
      next.push({ sheetId: s, at: { row: c.row, col: c.col } })
    }
    const add = (a: Omit<TraceArrow, 'level'>) => {
      reached = level
      if (arrows.length >= MAX_ARROWS) more = true
      else arrows.push({ ...a, level })
    }
    for (const n of front) {
      if (kind === 'precedents') for (const p of precedentsOf(wb, n.sheetId, n.at)) {
        const s = wb.getSheet(p.sheetId)
        add({ from: { sheetId: p.sheetId, range: p.range }, to: { sheetId: n.sheetId, ...n.at }, error: hasError(s, p.range) })
        if (s && level < levels) for (const c of formulasIn(s, p.range, MAX_ARROWS)) visit(p.sheetId, c)
      } else {
        const error = hasError(wb.getSheet(n.sheetId), one(n.at))
        for (const d of engine.getDependents(n.sheetId, n.at.row, n.at.col)) {
          const s = wb.getSheet(d.sheetId)
          if (s && isFormulaHidden(wb, s, d.row, d.col)) continue
          add({ from: { sheetId: n.sheetId, range: one(n.at) }, to: d, error })
          visit(d.sheetId, d)
        }
      }
      if (more) break
    }
    front = next
  }
  return { arrows, levels: reached, more }
}

/** Trace Error: from a cell with an error back to where it comes from, and (as Excel) what that cell reads. */
export function traceError(wb: Workbook, sheetId: string, at: CellAddress): TraceArrow[] {
  const engine = getEngine(wb)
  if (!engine || !isError(wb.getSheet(sheetId)?.getValue(at.row, at.col))) return []
  const arrows: TraceArrow[] = []
  const seen = new Set([`${sheetId}:${cellKey(at.row, at.col)}`])
  let front: { sheetId: string; at: CellAddress }[] = [{ sheetId, at }]
  for (let level = 1; front.length && arrows.length < MAX_ARROWS; level++) {
    const next: typeof front = []
    for (const n of front) {
      const reads = precedentsOf(wb, n.sheetId, n.at)
      const bad = reads.filter((p) => hasError(wb.getSheet(p.sheetId), p.range))
      if (!bad.length) for (const p of reads) arrows.push({ from: { sheetId: p.sheetId, range: p.range }, to: { sheetId: n.sheetId, ...n.at }, error: false, level })
      for (const p of bad) {
        const s = wb.getSheet(p.sheetId)!
        const used = s.usedRange()!
        for (let row = p.range.start.row; row <= Math.min(p.range.end.row, used.end.row); row++) for (let col = p.range.start.col; col <= Math.min(p.range.end.col, used.end.col); col++) {
          if (!isError(s.getValue(row, col))) continue
          arrows.push({ from: { sheetId: p.sheetId, range: one({ row, col }) }, to: { sheetId: n.sheetId, ...n.at }, error: true, level })
          const key = `${p.sheetId}:${row * MAX_COLS + col}`
          // One error is enough to follow: Excel shows one trail.
          if (!seen.has(key)) next.push({ sheetId: p.sheetId, at: { row, col } })
          seen.add(key)
          col = MAX_COLS
          row = p.range.end.row
        }
      }
    }
    front = next
  }
  return arrows
}

/** Cells on a circular reference, the given sheet's first, in reading order. */
export function circularCells(wb: Workbook, sheetId?: string): { sheetId: string; row: number; col: number }[] {
  const list = wb.props.iterativeCalc?.enabled ? [] : (getEngine(wb)?.getCircularReferences() ?? [])
  const order = (id: string) => (id === sheetId ? -1 : wb.sheetIndex(id))
  return list.sort((a, b) => order(a.sheetId) - order(b.sheetId) || a.row - b.row || a.col - b.col)
}

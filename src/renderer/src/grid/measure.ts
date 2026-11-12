/**
 * Column AutoFit measurement, shared by the UI (DOM canvas) and the DocumentHost worker
 * (OffscreenCanvas): the rendered text of every visible cell, in its own font, exactly as the grid
 * draws it. No DOM or store imports, so the worker can run it over the whole document.
 */
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import { cssFont, formatted } from './render'

type Measure = { font: string; measureText(text: string): { width: number } }

/** Best width (px at zoom 1) per column in [from, to]; columns without content are absent. */
export function measureColumnWidthsWith(ctx: Measure, wb: Workbook, sheet: Sheet, from: number, to: number): Map<number, number> {
  const out = new Map<number, number>()
  for (let col = from; col <= to; col++) {
    sheet.cells.forEachInColumn(col, (row, cell) => {
      if (sheet.hiddenRows.has(row)) return
      if (cell.value === null && cell.formula === undefined) return
      if (sheet.mergeAt(row, col)) return
      const st = wb.styles.get(cell.styleId)
      const text = formatted(cell, st.numberFormat).text
      if (!text) return
      ctx.font = cssFont(st, wb, 1).font
      let w = 0
      for (const line of text.split('\n')) w = Math.max(w, ctx.measureText(line).width)
      w += 8 + (st.alignment?.indent ?? 0) * 9
      if (w > (out.get(col) ?? 0)) out.set(col, w)
    })
  }
  return out
}

/** A 2D context for measuring text off the DOM (workers), or null where there is none (Node). */
export function offscreenMeasure(): Measure | null {
  const OC = (globalThis as { OffscreenCanvas?: new (w: number, h: number) => { getContext(t: '2d'): Measure | null } }).OffscreenCanvas
  if (!OC) return null
  try { return new OC(1, 1).getContext('2d') } catch { return null }
}

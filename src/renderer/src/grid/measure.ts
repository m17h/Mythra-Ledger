/**
 * Column AutoFit measurement, shared by the UI (DOM canvas) and the DocumentHost worker
 * (OffscreenCanvas): the rendered text of every visible cell, in its own font, exactly as the grid
 * draws it. No DOM or store imports, so the worker can run it over the whole document.
 */
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import type { DeepReadonly } from '@core/model/styles'
import { pictureOf, type CellStyle } from '@core/model/types'
import { runsOf } from '@core/model/richText'
import { cssFont, fontCss, formatted, wrapLines } from './render'
import { layoutRuns } from './richLayout'

type Measure = { font: string; measureText(text: string): { width: number } }

const widthOf = (ctx: Measure) => (font: string, text: string) => { ctx.font = font; return ctx.measureText(text).width }

/** Column width (px at zoom 1) a cell's text needs. */
export function textWidth(ctx: Measure, wb: Workbook, st: DeepReadonly<CellStyle>, text: string): number {
  const runs = runsOf(st, text)
  let w = 0
  if (runs) w = layoutRuns(text, runs, st.font, wb, 1, 1, fontCss, widthOf(ctx), null).w
  else {
    ctx.font = cssFont(st, wb, 1).font
    for (const line of text.split('\n')) w = Math.max(w, ctx.measureText(line).width)
  }
  return w + 8 + (st.alignment?.indent ?? 0) * 9
}

/** Row height (px at zoom 1) a cell needs; `text` only where it matters: wrapped or with formatting inside. */
export function textHeight(ctx: CanvasRenderingContext2D, wb: Workbook, st: DeepReadonly<CellStyle>, text: string | undefined, colWidth: number): number {
  const wrap = !!st.alignment?.wrapText, room = Math.max(4, colWidth - 6), runs = runsOf(st, text)
  if (runs) return Math.ceil(layoutRuns(text!, runs, st.font, wb, 1, 1, fontCss, widthOf(ctx), wrap ? room : null, !wrap).h + 6)
  const { font, px } = cssFont(st, wb, 1)
  return Math.ceil((wrap && text !== undefined ? wrapLines(ctx, font, text, room).length : 1) * px * 1.2 + 6)
}

/** Best width (px at zoom 1) per column in [from, to]; columns without content are absent. */
export function measureColumnWidthsWith(ctx: Measure, wb: Workbook, sheet: Sheet, from: number, to: number): Map<number, number> {
  const out = new Map<number, number>()
  for (let col = from; col <= to; col++) {
    sheet.cells.forEachInColumn(col, (row, cell) => {
      if (sheet.hiddenRows.has(row)) return
      if (cell.value === null && cell.formula === undefined) return
      if (sheet.mergeAt(row, col)) return
      const st = wb.styles.get(cell.styleId)
      const text = pictureOf(cell.value) ? '' : formatted(cell, st.numberFormat).text
      if (!text) return
      const w = textWidth(ctx, wb, st, text)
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

/**
 * AutoFit column widths / row heights by measuring rendered text (DOM canvas).
 */
import { MAX_COLS } from '@core/model/address'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { cssFont, formatted, wrapLines } from './render'

let mctx: CanvasRenderingContext2D | null = null
function measureCtx(): CanvasRenderingContext2D {
  if (!mctx) mctx = document.createElement('canvas').getContext('2d')!
  return mctx
}

/** Best width (px at zoom 1) for each column in [from, to]; undefined = no content. */
export function measureColumnWidths(sheetId: string, from: number, to: number): Map<number, number> {
  const { workbook: wb } = useDoc.getState()
  const sheet = wb.getSheet(sheetId)!
  const ctx = measureCtx()
  const out = new Map<number, number>()
  for (const [key, cell] of sheet.cells) {
    const col = key % MAX_COLS
    if (col < from || col > to) continue
    const row = Math.floor(key / MAX_COLS)
    if (sheet.hiddenRows.has(row)) continue
    if (cell.value === null && cell.formula === undefined) continue
    if (sheet.mergeAt(row, col)) continue
    const st = wb.styles.get(cell.styleId)
    const text = formatted(cell, st.numberFormat).text
    if (!text) continue
    const { font } = cssFont(st, wb, 1)
    ctx.font = font
    let w = 0
    for (const line of text.split('\n')) w = Math.max(w, ctx.measureText(line).width)
    w += 8 + (st.alignment?.indent ?? 0) * 9
    if (w > (out.get(col) ?? 0)) out.set(col, w)
  }
  return out
}

export function autofitColumns(from: number, to: number, sheetId = useDoc.getState().activeSheetId): void {
  const { workbook: wb } = useDoc.getState()
  const widths = measureColumnWidths(sheetId, from, to)
  wb.transact('AutoFit columns', () => {
    for (let c = from; c <= to; c++) {
      const w = widths.get(c)
      if (w === undefined) continue
      cmd.setColWidths(wb, sheetId, c, c, Math.min(1500, Math.ceil(w)))
    }
  })
}

export function autofitRows(from: number, to: number, sheetId = useDoc.getState().activeSheetId): void {
  const { workbook: wb } = useDoc.getState()
  const sheet = wb.getSheet(sheetId)!
  const ctx = measureCtx()
  const heights = new Map<number, number>()
  for (const [key, cell] of sheet.cells) {
    const row = Math.floor(key / MAX_COLS)
    if (row < from || row > to) continue
    const col = key % MAX_COLS
    const st = wb.styles.get(cell.styleId)
    const { font, px } = cssFont(st, wb, 1)
    let lines = 1
    if (st.alignment?.wrapText && (cell.value !== null || cell.formula !== undefined) && !sheet.mergeAt(row, col)) {
      const text = formatted(cell, st.numberFormat).text
      lines = wrapLines(ctx, font, text, Math.max(4, sheet.colWidth(col) - 6)).length
    }
    const h = Math.ceil(lines * px * 1.2 + 6)
    if (h > (heights.get(row) ?? 0)) heights.set(row, h)
  }
  wb.transact('AutoFit rows', () => {
    for (let r = from; r <= to; r++) {
      if (sheet.hiddenRows.has(r)) continue
      const h = heights.get(r)
      const def = sheet.props.defaultRowHeight
      const target = h === undefined || h <= def ? undefined : Math.min(546, h)
      if (sheet.rowHeights.get(r) !== target) cmd.setRowHeights(wb, sheetId, r, r, target)
    }
  })
}

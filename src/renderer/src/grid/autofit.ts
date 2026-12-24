/**
 * AutoFit column widths / row heights by measuring rendered text (DOM canvas).
 */
import { pictureOf } from '@core/model/types'
import { MAX_COLS } from '@core/model/address'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { formatted } from './render'
import { hostFor } from '../host/current'
import type { FitText } from '../host/docOps'
import { measureColumnWidthsWith, textHeight, textWidth } from './measure'

let mctx: CanvasRenderingContext2D | null = null
function measureCtx(): CanvasRenderingContext2D {
  if (!mctx) mctx = document.createElement('canvas').getContext('2d')!
  return mctx
}

/** Best width (px at zoom 1) for each column in [from, to]; undefined = no content. */
export function measureColumnWidths(sheetId: string, from: number, to: number): Map<number, number> {
  const { workbook: wb } = useDoc.getState()
  return measureColumnWidthsWith(measureCtx(), wb, wb.getSheet(sheetId)!, from, to)
}

/** DocumentHost: widths from the host's longest-text candidates (the replica holds visible tiles only). */
function measureCandidates(wb: ReturnType<typeof useDoc.getState>['workbook'], items: FitText[]): Map<number, number> {
  const ctx = measureCtx()
  const out = new Map<number, number>()
  for (const it of items) {
    const st = wb.styles.get(it.styleId)
    const w = textWidth(ctx, wb, st, it.text)
    if (w > (out.get(it.col) ?? 0)) out.set(it.col, w)
  }
  return out
}

export function autofitColumns(from: number, to: number, sheetId = useDoc.getState().activeSheetId): void {
  const { workbook: wb } = useDoc.getState()
  if (hostFor(wb)) {
    const doc = useDoc.getState()
    // Measured exactly on the host (every cell) where it has OffscreenCanvas; else its candidates here.
    void hostFor(wb)!.query<FitText[] | { widths: [number, number][] }>('autofitColumns', { from, to }, { sheetId, selection: doc.selection })
      .then((r) => applyWidths(Array.isArray(r) ? measureCandidates(wb, r) : new Map(r.widths)))
    return
  }
  applyWidths(measureColumnWidths(sheetId, from, to))
  function applyWidths(widths: Map<number, number>): void {
  wb.transact('AutoFit columns', () => {
    for (let c = from; c <= to; c++) {
      const w = widths.get(c)
      if (w === undefined) continue
      cmd.setColWidths(wb, sheetId, c, c, Math.min(1500, Math.ceil(w)))
    }
  })
  }
}

export function autofitRows(from: number, to: number, sheetId = useDoc.getState().activeSheetId): void {
  const { workbook: wb } = useDoc.getState()
  const sheet = wb.getSheet(sheetId)!
  const ctx = measureCtx()
  const heights = new Map<number, number>()
  const add = (row: number, col: number, styleId: number | undefined, text: string | undefined) => {
    const h = textHeight(ctx, wb, wb.styles.get(styleId), text, sheet.colWidth(col))
    if (h > (heights.get(row) ?? 0)) heights.set(row, h)
  }
  const host = hostFor(wb)
  if (host) {
    const doc = useDoc.getState()
    void host.query<{ row: number; col: number; styleId: number; text?: string }[]>('autofitRows', { from, to }, { sheetId, selection: doc.selection }).then((cells) => {
      for (const c of cells) add(c.row, c.col, c.styleId, c.text)
      applyHeights()
    })
    return
  }
  for (const [key, cell] of sheet.cells) {
    const row = Math.floor(key / MAX_COLS)
    if (row < from || row > to) continue
    const col = key % MAX_COLS
    const st = wb.styles.get(cell.styleId)
    const read = (st.alignment?.wrapText || st.rich) && (cell.value !== null || cell.formula !== undefined) && !sheet.mergeAt(row, col)
    add(row, col, cell.styleId, read && !pictureOf(cell.value) ? formatted(cell, st.numberFormat).text : undefined)
  }
  applyHeights()
  function applyHeights(): void {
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
}

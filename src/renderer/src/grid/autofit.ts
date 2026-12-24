/**
 * AutoFit column widths / row heights by measuring rendered text (DOM canvas).
 */
import { setAutoHeights } from '@core/commands'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { hostFor } from '../host/current'
import { docOp } from '../host/route'
import type { FitText } from '../host/docOps'
import { measureColumnWidthsWith, textMeasure, textWidth } from './measure'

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

/** Rows become as high as their contents need, and follow them from then on. */
export function autofitRows(spans: { from: number; to: number }[]): void {
  void docOp('autofitRows', { spans })
}

/** The window measures for the document while it lives here; with the DocumentHost on its worker does (documentHost.worker.ts). */
export const followContents = (): void => setAutoHeights(textMeasure(measureCtx()))

import { MAX_COLS } from '@core/model/address'
import { FLASH_MS, flashTime } from '../state/flash'
import { cellRect, panes, type Viewport } from './layout'

/** Transparent animation layer. Work is bounded by visible cells, even for million-cell edits. */
export function drawFlash(ctx: CanvasRenderingContext2D, vp: Viewport, sheetId: string, color: string, now: number): boolean {
  ctx.clearRect(0, 0, vp.width, vp.height)
  let animating = false
  const g = vp.geom
  ctx.fillStyle = color
  for (const pane of panes(vp)) {
    ctx.save()
    ctx.beginPath()
    ctx.rect(pane.clip.x, pane.clip.y, pane.clip.w, pane.clip.h)
    ctx.clip()
    for (let row = g.rows.nextVisible(pane.rows.first); row <= pane.rows.last; row = g.rows.nextVisible(row + 1)) {
      if (!g.rows.size(row)) continue
      for (let col = g.cols.nextVisible(pane.cols.first); col <= pane.cols.last; col = g.cols.nextVisible(col + 1)) {
        if (!g.cols.size(col)) continue
        const t = flashTime(sheetId, row * MAX_COLS + col)
        if (t === undefined || now - t >= FLASH_MS) continue
        animating = true
        ctx.globalAlpha = 0.38 * (1 - Math.max(0, now - t) / FLASH_MS)
        const r = cellRect(vp, row, col)
        ctx.fillRect(r.x, r.y, Math.max(0, r.w - 1), Math.max(0, r.h - 1))
      }
    }
    ctx.restore()
  }
  return animating
}

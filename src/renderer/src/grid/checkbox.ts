/** Checkboxes in cells: where the box is, and drawing it on the grid and on paper. Sizes as in Excel. */
import type { CellStyle } from '@core/model/types'
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import type { DeepReadonly } from '@core/model/styles'
import { showsCheckbox } from '@core/commands/checkboxes'
import { isDark } from './fills'
import { cellRect, type Rect, type Viewport } from './layout'
import { cssFont, mergeRect } from './render'

/** The box in the cell `rc`, for text of `px` pixels. */
export function boxIn(rc: Rect, st: DeepReadonly<CellStyle>, px: number, zoom: number): { x: number; y: number; s: number } {
  const s = Math.max(4, Math.min(Math.round(px * 0.97), rc.h - 2, rc.w - 2)), pad = Math.max(2, Math.round(3 * zoom)), h = st.alignment?.horizontal, v = st.alignment?.vertical ?? 'bottom'
  const indent = (st.alignment?.indent ?? 0) * Math.round(9 * zoom)
  const x = h === 'left' || h === 'justify' || h === 'fill' ? rc.x + pad + indent : h === 'right' ? rc.x + rc.w - pad - indent - s : rc.x + (rc.w - s) / 2
  const y = v === 'top' ? rc.y + pad / 2 : v === 'bottom' ? rc.y + rc.h - s - Math.max(2, Math.round(2 * zoom)) : rc.y + (rc.h - s) / 2
  return { x: Math.round(x), y: Math.round(y), s }
}

/** The tick is white, unless the box is light (white text of a dark theme). */
const tick = (color: string): string => (isDark(color) ? '#ffffff' : '#1f1f1f')
export function drawCheckbox(ctx: CanvasRenderingContext2D, b: { x: number; y: number; s: number }, on: boolean, color: string): void {
  const { x, y, s } = b, line = Math.max(1, s * 0.11), r = s * 0.16
  ctx.save()
  ctx.lineJoin = 'round'
  ctx.lineCap = 'round'
  ctx.fillStyle = ctx.strokeStyle = color
  ctx.lineWidth = line
  ctx.beginPath()
  ctx.roundRect(x + line / 2, y + line / 2, s - line, s - line, Math.max(0, r - line / 2))
  if (on) ctx.fill()
  ctx.stroke()
  if (on) {
    ctx.strokeStyle = tick(color)
    ctx.lineWidth = Math.max(1.2, s * 0.1)
    ctx.beginPath()
    ctx.moveTo(x + s * 0.23, y + s * 0.53)
    ctx.lineTo(x + s * 0.42, y + s * 0.71)
    ctx.lineTo(x + s * 0.78, y + s * 0.31)
    ctx.stroke()
  }
  ctx.restore()
}
/** The same for printed pages; `em` is the size of the text around it. */
export const checkboxSvg = (on: boolean, color: string): string =>
  `<svg viewBox="0 0 100 100" role="img" aria-label="${on ? 'Checked' : 'Unchecked'}" style="width:.97em;height:.97em;flex:none;display:block"><rect x="5.5" y="5.5" width="89" height="89" rx="11" fill="${on ? color : 'none'}" stroke="${color}" stroke-width="11"/>${on ? '<path d="M23 53 42 71 78 31" fill="none" stroke="${tick(color)}" stroke-width="10" stroke-linecap="round" stroke-linejoin="round"/>' : ''}</svg>`

/** Is the point on the box of a checkbox that can be ticked? */
export function onCheckbox(wb: Workbook, sheet: Sheet, vp: Viewport, row: number, col: number, x: number, y: number): boolean {
  const m = sheet.props.merges.length ? sheet.mergeAt(row, col) : null, at = m?.start ?? { row, col }
  const st = wb.styles.get(sheet.styleIdAt(at.row, at.col))
  if (!st.checkbox) return false
  const cell = sheet.getCell(at.row, at.col)
  if (!cell || cell.formula !== undefined || cell.spillParent || !showsCheckbox(st, cell.value)) return false
  const b = boxIn(m ? mergeRect(vp, m) : cellRect(vp, at.row, at.col), st, cssFont(st, wb, vp.geom.zoom).px, vp.geom.zoom)
  return x >= b.x - 2 && x <= b.x + b.s + 2 && y >= b.y - 2 && y <= b.y + b.s + 2
}

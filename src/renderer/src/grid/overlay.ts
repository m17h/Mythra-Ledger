/**
 * Overlay layer: selection, fill handle, marching ants, formula reference
 * boxes, drag previews, spill outline. Redrawn often (cheap).
 */
import type { RangeAddress } from '@core/model/address'
import type { Selection } from '../state/doc'
import { clipRangeToPane, panes, rangeRect, paneRangeRect, cellInPane, type Rect, type Viewport } from './layout'
import type { Theme } from './render'

export interface OverlayParams {
  vp: Viewport
  theme: Theme
  selection: Selection
  /** Hide selection chrome (e.g. while pointing at refs on another sheet). */
  showSelection: boolean
  showFillHandle: boolean
  ants: { range: RangeAddress; ranges?: RangeAddress[]; phase: number } | null
  refs: { range: RangeAddress; color: string; dashed?: boolean }[]
  fillPreview: RangeAddress | null
  movePreview: RangeAddress | null
  spill: RangeAddress | null
  /** Active cell is being edited: don't shade it. */
  editing: boolean
  /** Range covered by the active cell (its merge, if any). */
  activeRange: RangeAddress
}

function hexA(hex: string, a: number): string {
  const n = parseInt(hex.replace('#', ''), 16)
  return `rgba(${(n >> 16) & 255},${(n >> 8) & 255},${n & 255},${a})`
}

/** Fill-handle square (screen px), or null if not visible. */
export function fillHandleRect(vp: Viewport, sel: Selection): Rect | null {
  if (sel.ranges.length !== 1) return null
  const r = sel.ranges[0]
  const rr = rangeRect(vp, r)
  const s = 7
  const x = rr.x + rr.w - 1 - s / 2
  const y = rr.y + rr.h - 1 - s / 2
  const g = vp.geom
  if (x < g.headerW || y < g.headerH || x > vp.width || y > vp.height) return null
  const centerX = x + s / 2, centerY = y + s / 2
  if (!panes(vp).some(p => cellInPane(vp, p, r.end.row, r.end.col) && centerX >= p.clip.x && centerY >= p.clip.y && centerX <= p.clip.x + p.clip.w && centerY <= p.clip.y + p.clip.h)) return null
  return { x, y, w: s, h: s }
}

export function drawOverlay(ctx: CanvasRenderingContext2D, p: OverlayParams): void {
  const { vp, theme, selection } = p
  ctx.clearRect(0, 0, vp.width, vp.height)
  const g = vp.geom
  for (const pane of panes(vp)) {
    ctx.save()
    ctx.beginPath()
    ctx.rect(pane.clip.x, pane.clip.y, pane.clip.w, pane.clip.h)
    ctx.clip()
    const part = (r: RangeAddress) => {
      const c = clipRangeToPane(r, pane, g)
      if (!c) return null
      const rect = paneRangeRect(vp, c, pane)
      return rect.w > 0 && rect.h > 0 ? rect : null
    }
    const full = (r: RangeAddress) => paneRangeRect(vp, r, pane)

    // spill outline
    if (p.spill && part(p.spill)) {
      const rr = full(p.spill)
      ctx.strokeStyle = '#4a86c8'
      ctx.lineWidth = 1
      ctx.setLineDash([3, 2])
      ctx.strokeRect(rr.x - 0.5, rr.y - 0.5, rr.w, rr.h)
      ctx.setLineDash([])
    }

    if (p.showSelection) {
      // shading (excluding the active cell)
      const multi = selection.ranges.length > 1 || selection.ranges.some((r) => r.start.row !== r.end.row || r.start.col !== r.end.col)
      if (multi) {
        ctx.fillStyle = hexA(theme.accent, 0.13)
        const a = selection.active
        for (const r of selection.ranges) {
          const rr = part(r)
          if (!rr) continue
          ctx.fillRect(rr.x, rr.y, rr.w - 1, rr.h - 1)
        }
        // clear the active cell shading
        const ar = part(p.activeRange ?? { start: a, end: a })
        if (ar) {
          ctx.clearRect(ar.x, ar.y, ar.w - 1, ar.h - 1)
        }
      }
      // border around the last range (Excel draws it around the current area)
      const last = selection.ranges[selection.ranges.length - 1]
      if (last && part(last)) {
        const rr = full(last)
        ctx.strokeStyle = theme.accent
        ctx.lineWidth = 2
        ctx.strokeRect(rr.x - 1, rr.y - 1, rr.w, rr.h)
        if (selection.ranges.length > 1) {
          const ar = full(p.activeRange)
          ctx.lineWidth = 1
          ctx.strokeRect(ar.x - 0.5, ar.y - 0.5, ar.w, ar.h)
        }
        if (p.showFillHandle && selection.ranges.length === 1 && cellInPane(vp, pane, last.end.row, last.end.col)) {
          const fh = fillHandleRect(vp, selection)
          if (fh) {
            ctx.fillStyle = '#ffffff'
            ctx.fillRect(fh.x - 1, fh.y - 1, fh.w + 2, fh.h + 2)
            ctx.fillStyle = theme.accent
            ctx.fillRect(fh.x, fh.y, fh.w, fh.h)
          }
        }
      }
    }

    // formula reference boxes
    for (const ref of p.refs) {
      if (!part(ref.range)) continue
      const rr = full(ref.range)
      ctx.fillStyle = hexA(ref.color, 0.1)
      ctx.fillRect(rr.x, rr.y, rr.w - 1, rr.h - 1)
      ctx.strokeStyle = ref.color
      ctx.lineWidth = ref.dashed ? 2 : 1.5
      if (ref.dashed) ctx.setLineDash([4, 3])
      ctx.strokeRect(rr.x - 0.5, rr.y - 0.5, rr.w, rr.h)
      ctx.setLineDash([])
      // corner handles
      ctx.fillStyle = ref.color
      const s = 5
      for (const [cx, cy] of [[rr.x, rr.y], [rr.x + rr.w - 1, rr.y], [rr.x, rr.y + rr.h - 1], [rr.x + rr.w - 1, rr.y + rr.h - 1]])
        ctx.fillRect(cx - s / 2, cy - s / 2, s, s)
    }

    // marching ants (copy/cut)
    for (const r of p.ants ? p.ants.ranges ?? [p.ants.range] : []) {
      if (!part(r)) continue
      const rr = full(r)
      ctx.lineWidth = 2
      ctx.strokeStyle = '#ffffff'
      ctx.setLineDash([])
      ctx.strokeRect(rr.x - 1, rr.y - 1, rr.w, rr.h)
      ctx.strokeStyle = theme.accent
      ctx.setLineDash([4, 4])
      ctx.lineDashOffset = -p.ants!.phase
      ctx.strokeRect(rr.x - 1, rr.y - 1, rr.w, rr.h)
      ctx.setLineDash([])
      ctx.lineDashOffset = 0
    }

    // drag previews
    for (const prev of [p.fillPreview, p.movePreview]) {
      if (!prev || !part(prev)) continue
      const rr = full(prev)
      ctx.strokeStyle = '#5f6368'
      ctx.lineWidth = 1.5
      ctx.setLineDash([3, 3])
      ctx.strokeRect(rr.x - 0.5, rr.y - 0.5, rr.w, rr.h)
      ctx.setLineDash([])
    }
    ctx.restore()
  }
}

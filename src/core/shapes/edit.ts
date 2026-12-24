/** Changing the size and turn of objects with their handles. Pure TS; px of the sheet. */
import type { HandleId } from '../charts/anchor'
import type { Place } from './place'

const turn = (x: number, y: number, deg: number) => { const a = (deg * Math.PI) / 180, c = Math.cos(a), s = Math.sin(a); return { x: x * c - y * s, y: x * s + y * c } }

/**
 * `p` after its handle was moved by (dx, dy). `keep`: corners keep the proportions; `center`: the
 * middle stays instead of the other side. Pulled over the other side the object is mirrored.
 */
export function resizePlace(p: Place, grip: HandleId, dx: number, dy: number, o: { keep?: boolean; center?: boolean } = {}): Place {
  const d = turn(dx, dy, -p.rot), left = grip.includes('w'), right = grip.includes('e'), top = grip.startsWith('n'), bottom = grip.startsWith('s'), k = o.center ? 2 : 1
  let w = p.w + (right ? d.x : left ? -d.x : 0) * k, h = p.h + (bottom ? d.y : top ? -d.y : 0) * k
  if (o.keep && (left || right) && (top || bottom) && p.w > 0 && p.h > 0) {
    const sx = w / p.w, sy = h / p.h, s = Math.max(Math.abs(sx), Math.abs(sy))
    w = p.w * s * (Math.sign(sx) || 1); h = p.h * s * (Math.sign(sy) || 1)
  }
  // The middle goes along with the sides that moved.
  const mx = o.center ? 0 : ((right ? 1 : left ? -1 : 0) * (w - p.w)) / 2, my = o.center ? 0 : ((bottom ? 1 : top ? -1 : 0) * (h - p.h)) / 2
  const m = turn(mx, my, p.rot), cx = p.x + p.w / 2 + m.x, cy = p.y + p.h / 2 + m.y, aw = Math.abs(w), ah = Math.abs(h)
  return { x: cx - aw / 2, y: cy - ah / 2, w: aw, h: ah, rot: p.rot, flipH: p.flipH !== w < 0, flipV: p.flipV !== h < 0 }
}
/** Size several objects by the share the grabbed one changed, each from its own other side. */
export function resizeLike(p: Place, grip: HandleId, from: Place, to: Place, o: { center?: boolean } = {}): Place {
  const sx = from.w ? (to.w / from.w) * (from.flipH === to.flipH ? 1 : -1) : 1, sy = from.h ? (to.h / from.h) * (from.flipV === to.flipV ? 1 : -1) : 1
  const k = o.center ? 0.5 : 1, x = (sx - 1) * p.w * k * (grip.includes('w') ? -1 : 1), y = (sy - 1) * p.h * k * (grip.startsWith('n') ? -1 : 1), d = turn(x, y, p.rot)
  return resizePlace(p, grip, d.x, d.y, o)
}
/** Turn an object about its middle. */
export const turnPlace = (p: Place, by: number): Place => ({ ...p, rot: (((p.rot + by) % 360) + 360) % 360 })

/** The box a drag from (x0, y0) to (x1, y1) draws; `square`: equal sides, `center`: from the middle. */
export function drawnBox(x0: number, y0: number, x1: number, y1: number, o: { square?: boolean; center?: boolean } = {}): Place {
  let dx = x1 - x0, dy = y1 - y0
  if (o.square) { const s = Math.max(Math.abs(dx), Math.abs(dy)); dx = s * (Math.sign(dx) || 1); dy = s * (Math.sign(dy) || 1) }
  const x = o.center ? x0 - Math.abs(dx) : Math.min(x0, x0 + dx), y = o.center ? y0 - Math.abs(dy) : Math.min(y0, y0 + dy), k = o.center ? 2 : 1
  return { x, y, w: Math.abs(dx) * k, h: Math.abs(dy) * k, rot: 0, flipH: dx < 0, flipV: dy < 0 }
}
/** The end of a line drawn at a multiple of 45 degrees (Shift). */
export function straightened(x0: number, y0: number, x1: number, y1: number): { x: number; y: number } {
  const a = Math.round(Math.atan2(y1 - y0, x1 - x0) / (Math.PI / 4)) * (Math.PI / 4), l = (x1 - x0) * Math.cos(a) + (y1 - y0) * Math.sin(a)
  return { x: x0 + l * Math.cos(a), y: y0 + l * Math.sin(a) }
}

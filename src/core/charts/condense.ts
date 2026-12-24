/**
 * Charts of thousands of points without a trend line to thin out (bubbles, slices, tiles, boxes):
 * shapes of one element that look the same are drawn as one path, so the window stays quick.
 */
import { r1, type Shape } from './shapes'

/** Below this many shapes every point keeps a shape of its own. */
const MANY = 3000

function outline(s: Exclude<Shape, { t: 'text' }>): string {
  if (s.t === 'path') return s.d
  if (s.t === 'rect') return `M${s.x} ${s.y}h${s.w}v${s.h}h${-s.w}Z`
  return `M${r1(s.cx - s.r)} ${s.cy}a${s.r} ${s.r} 0 1 0 ${r1(s.r * 2)} 0a${s.r} ${s.r} 0 1 0 ${r1(-s.r * 2)} 0Z`
}

/** The same picture in fewer shapes; what a small chart draws is returned as it is. */
export function condense(shapes: Shape[]): Shape[] {
  if (shapes.length < MANY) return shapes
  const out: Shape[] = []
  // Shapes with one gradient share the object.
  const grads = new Map<object, number>(), grad = (g: object | undefined) => (g ? grads.get(g) ?? (grads.set(g, grads.size), grads.size - 1) : '')
  let run = new Map<string, { shape: Shape & { t: 'path' }; parts: string[] }>(), el: string | undefined
  const flush = () => {
    for (const { shape, parts } of run.values()) { shape.d = parts.join(''); out.push(shape) }
    run = new Map()
  }
  for (const s of shapes) {
    // Texts and rounded boxes stay; an element is never drawn over the one before it in another order.
    if (s.t === 'text' || (s.t === 'rect' && s.r)) { flush(); out.push(s); continue }
    if (s.el !== el) { flush(); el = s.el }
    const opacity = s.t === 'path' ? s.opacity : undefined
    // Bubbles lie over each other: the light rim of each would hide all the others.
    const stroke = s.t === 'circle' && s.stroke === 'bg' ? undefined : s.stroke
    const key = `${s.fill}|${stroke}|${s.sw}|${s.dash}|${s.fo}|${s.so}|${s.clip}|${opacity}|${grad(s.grad)}|${grad(s.sgrad)}`
    let same = run.get(key)
    if (!same) {
      const { fill, sw, dash, fo, so, clip, grad, sgrad } = s
      const look = Object.fromEntries(Object.entries({ el: s.el, fill, stroke, sw, dash, fo, so, clip, grad, sgrad, opacity }).filter(([, v]) => v !== undefined))
      run.set(key, (same = { shape: { t: 'path', d: '', ...look }, parts: [] }))
    }
    same.parts.push(outline(s))
  }
  flush()
  return out
}

/** Gradient fills and lines of charts and shapes: their SVG, and how one format lies over another. */
import type { ThemeColors } from '../model/theme'
import { chartColor } from './colors'
import type { FillFormat, Gradient, LineFormat } from './types'

/**
 * `own` over `base`: what a point says over what its series says. A colour (or none) of its own ends
 * the gradient below it.
 */
export function layered<T extends FillFormat & LineFormat>(base: T | undefined, own: T | undefined): T {
  const out = { ...base, ...own } as T
  if (own && (own.color !== undefined || own.none) && !own.gradient) delete out.gradient
  return out
}

const r2 = (n: number) => String(Math.round(n * 100) / 100)
const r4 = (n: number) => String(Math.round(n * 10000) / 10000)

/** The stops of a gradient as SVG. */
export const stopsSvg = (g: Gradient, theme: ThemeColors): string =>
  [...g.stops].sort((a, b) => a.at - b.at).map((s) => `<stop offset="${r2(s.at * 100)}%" stop-color="${chartColor(s.color, theme)}"${s.transparency ? ` stop-opacity="${r2(1 - s.transparency)}"` : ''}/>`).join('')

/** The gradient over a box of the drawing, or (without one) over the bounding box of whatever it paints. */
export function gradientSvg(g: Pick<Gradient, 'angle' | 'path' | 'center'>, stops: string, id: string, box?: { x: number; y: number; w: number; h: number }): string {
  const { x, y, w, h } = box ?? { x: 0, y: 0, w: 1, h: 1 }, n = box ? r2 : r4
  let shape: string
  if (g.path) {
    const [u, v] = g.center ?? [0.5, 0.5], cx = u * w, cy = v * h, rx = Math.max(cx, w - cx), ry = Math.max(cy, h - cy)
    // Rectangular gradients are drawn as ellipses.
    shape = g.path === 'circle' ? `cx="${n(x + cx)}" cy="${n(y + cy)}" r="${n(Math.hypot(rx, ry))}"` : `r="1" cx="0" cy="0" gradientTransform="translate(${n(x + cx)} ${n(y + cy)}) scale(${n(rx * 1.1)} ${n(ry * 1.1)})"`
  } else {
    const a = ((g.angle ?? 0) * Math.PI) / 180, l = (Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a))) / 2, dx = Math.cos(a) * l, dy = Math.sin(a) * l
    shape = `x1="${n(x + w / 2 - dx)}" y1="${n(y + h / 2 - dy)}" x2="${n(x + w / 2 + dx)}" y2="${n(y + h / 2 + dy)}"`
  }
  const tag = g.path ? 'radialGradient' : 'linearGradient'
  return `<${tag} id="${id}"${box ? ' gradientUnits="userSpaceOnUse"' : ''} ${shape}>${stops}</${tag}>`
}

/** Bounding box of path data as charts write it (curves by their control points, arcs by their ends). */
export function pathBox(d: string): { x: number; y: number; w: number; h: number } {
  let x = 0, y = 0, sx = 0, sy = 0, x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity
  const see = (a: number, b: number) => { if (a < x0) x0 = a; if (a > x1) x1 = a; if (b < y0) y0 = b; if (b > y1) y1 = b }
  for (const m of d.matchAll(/([a-z])([^a-z]*)/gi)) {
    const c = m[1].toUpperCase(), rel = m[1] !== c, v = (m[2].match(/-?\d*\.?\d+/g) ?? []).map(Number)
    if (c === 'Z') { x = sx; y = sy; continue }
    const size = c === 'H' || c === 'V' ? 1 : c === 'C' ? 6 : c === 'Q' || c === 'S' ? 4 : c === 'A' ? 7 : 2
    for (let i = 0; i + size <= v.length; i += size) {
      const ox = rel ? x : 0, oy = rel ? y : 0
      if (c === 'H') x = ox + v[i]
      else if (c === 'V') y = oy + v[i]
      else {
        if (c !== 'A') for (let j = i; j + 2 < i + size; j += 2) see(ox + v[j], oy + v[j + 1])
        x = ox + v[i + size - 2]; y = oy + v[i + size - 1]
        if (c === 'M' && i === 0) { sx = x; sy = y }
      }
      see(x, y)
    }
  }
  return x0 === Infinity ? { x: 0, y: 0, w: 0, h: 0 } : { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }
}

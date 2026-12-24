/**
 * A chart scene as SVG text: one writer for the screen, print and pictures. On screen the colour
 * tokens are CSS variables (dark mode); elsewhere they are the light colours.
 */
import type { ChartScene } from './scene'
import { gradientSvg, pathBox } from './gradient'
import type { Box, GradientPaint, Paint, Shape } from './shapes'

export const LIGHT: Record<string, string> = { bg: '#FFFFFF', text: '#404040', muted: '#595959', grid: '#D9D9D9', axis: '#BFBFBF', border: '#D9D9D9' }
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!)
const FONT = 'Calibri, Carlito, "Segoe UI", system-ui, sans-serif'

let clips = 0

/** The shapes of a scene, without the <svg> around them. */
export function shapesSvg(scene: ChartScene, screen: boolean): string {
  const paint = (p: Paint | undefined) => (p === undefined ? 'none' : p in LIGHT ? (screen ? `var(--chart-${p})` : LIGHT[p]) : p)
  const id = `chart-clip-${(clips = (clips + 1) % 1e9)}`
  const grads = new Map<GradientPaint, Map<string, string>>()
  let defs = '', count = 0
  /** Upright gradients over the shape's own box are one definition for all of them; others need the box. */
  const gradient = (g: GradientPaint, box: Box | null): string => {
    const key = box ? `${box.x},${box.y},${box.w},${box.h}` : ''
    let ids = grads.get(g)
    if (!ids) grads.set(g, (ids = new Map()))
    let gid = ids.get(key)
    if (!gid) { ids.set(key, (gid = `${id}-g${count++}`)); defs += gradientSvg(g, g.stops, gid, box ?? undefined) }
    return `url(#${gid})`
  }
  const boxOf = (s: Exclude<Shape, { t: 'text' }>): Box => (s.t === 'rect' ? s : s.t === 'circle' ? { x: s.cx - s.r, y: s.cy - s.r, w: s.r * 2, h: s.r * 2 } : pathBox(s.d))
  const fillPaint = (s: Exclude<Shape, { t: 'text' }>): string => {
    if (!s.grad) return paint(s.fill)
    const upright = s.grad.path ? s.grad.path !== 'circle' : (s.grad.angle ?? 0) % 90 === 0
    return gradient(s.grad, s.t === 'path' || (upright && (s.t === 'circle' || (s.w > 0 && s.h > 0))) ? null : boxOf(s))
  }
  const attrs = (s: Shape): string => {
    let out = ''
    if (s.t !== 'text') {
      // Style, not attributes: presentation attributes do not take CSS variables everywhere.
      out = ` style="fill:${fillPaint(s)};stroke:${s.sgrad ? gradient(s.sgrad, boxOf(s)) : paint(s.stroke)}${s.sw !== undefined ? `;stroke-width:${s.sw}` : ''}${s.dash ? `;stroke-dasharray:${s.dash}` : ''}${s.t === 'path' && s.opacity !== undefined ? `;opacity:${s.opacity}` : ''}${s.fo !== undefined ? `;fill-opacity:${s.fo}` : ''}${s.so !== undefined ? `;stroke-opacity:${s.so}` : ''}${s.t === 'path' ? `;stroke-linejoin:round${s.fill || s.dash ? '' : ';stroke-linecap:round'}` : ''}"`
    }
    if (screen && s.el) out += ` data-el="${esc(s.el)}"`
    if (s.clip) out += ` clip-path="url(#${id})"`
    return out
  }
  let clipped = false
  const body = scene.shapes.map((s) => {
    if (s.clip) clipped = true
    switch (s.t) {
      case 'rect': return `<rect x="${s.x}" y="${s.y}" width="${s.w}" height="${s.h}"${s.r ? ` rx="${s.r}"` : ''}${attrs(s)}/>`
      case 'path': return `<path d="${s.d}"${attrs(s)}/>`
      case 'circle': return `<circle cx="${s.cx}" cy="${s.cy}" r="${s.r}"${attrs(s)}/>`
      case 'text': {
        // Manual baseline offsets: dominant-baseline support differs between engines.
        const dy = s.baseline === 'top' ? s.size * 0.8 : s.baseline === 'middle' ? s.size * 0.35 : -s.size * 0.22
        const size = Math.round(s.size * 100) / 100
        return `<text x="${s.x}" y="${s.y}" dy="${Math.round(dy * 100) / 100}" text-anchor="${s.anchor}"${s.rotate ? ` transform="rotate(${s.rotate} ${s.x} ${s.y})"` : ''} style="fill:${paint(s.fill)};font-size:${size}px${s.bold ? ';font-weight:600' : ''}${s.italic ? ';font-style:italic' : ''}${s.font ? `;font-family:${esc(cssFont(s.font))}` : ''}"${screen && s.el ? ` data-el="${esc(s.el)}"` : ''}>${esc(s.text)}</text>`
      }
    }
  }).join('')
  const { x, y, w, h } = scene.plot
  if (clipped) defs = `<clipPath id="${id}"><rect x="${x - 1}" y="${y - 1}" width="${Math.max(0, w + 2)}" height="${Math.max(0, h + 2)}"/></clipPath>` + defs
  return `${defs ? `<defs>${defs}</defs>` : ''}${body}`
}
const cssFont = (f: string) => `'${f.replace(/['\\;{}<>]/g, '')}', ${FONT.replace(/"/g, "'")}`

/** A standalone picture of the chart in light colours. */
export function chartSvg(scene: ChartScene, width = scene.width, height = scene.height): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${scene.width} ${scene.height}" preserveAspectRatio="none" style="font-family:${FONT.replace(/"/g, "'")}">${shapesSvg(scene, false)}</svg>`
}

/**
 * Cell fills other than one colour: OOXML patterns and gradients. One description of each, drawn on
 * the grid's canvas and as SVG in print. Colours must be real ones (`wb.shownStyle`).
 */
import type { DeepReadonly } from '@core/model/styles'
import type { FillStyle, GradientFill } from '@core/model/types'

type Fill = DeepReadonly<FillStyle>
type Gradient = DeepReadonly<GradientFill>

/** Pixels of the pattern's lines, one repeat of it. */
const PATTERNS: Record<string, string[]> = {
  darkGray: ['0111', '1101'],
  mediumGray: ['10', '01'],
  lightGray: ['1000', '0010'],
  gray125: ['1000', '0000', '0010', '0000'],
  gray0625: ['10000000', '00000000', '00001000', '00000000'],
  darkHorizontal: ['1', '1', '0', '0'],
  darkVertical: ['1100'],
  darkDown: ['1100', '0110', '0011', '1001'],
  darkUp: ['0011', '0110', '1100', '1001'],
  darkGrid: ['1100', '1100', '0011', '0011'],
  darkTrellis: ['1111', '0110', '1111', '1001'],
  lightHorizontal: ['1', '0', '0', '0'],
  lightVertical: ['1000'],
  lightDown: ['1000', '0100', '0010', '0001'],
  lightUp: ['0001', '0010', '0100', '1000'],
  lightGrid: ['1111', '1000', '1000', '1000'],
  lightTrellis: ['1000', '0101', '0010', '0101']
}
/** The patterns in the order of Excel's Pattern Style list, with its names for them. */
export const PATTERN_NAMES: [string, string][] = [
  ['solid', 'Solid'], ['darkGray', '75% Gray'], ['mediumGray', '50% Gray'], ['lightGray', '25% Gray'], ['gray125', '12.5% Gray'], ['gray0625', '6.25% Gray'],
  ['darkHorizontal', 'Horizontal Stripe'], ['darkVertical', 'Vertical Stripe'], ['darkDown', 'Reverse Diagonal Stripe'], ['darkUp', 'Diagonal Stripe'], ['darkGrid', 'Diagonal Crosshatch'], ['darkTrellis', 'Thick Diagonal Crosshatch'],
  ['lightHorizontal', 'Thin Horizontal Stripe'], ['lightVertical', 'Thin Vertical Stripe'], ['lightDown', 'Thin Reverse Diagonal Stripe'], ['lightUp', 'Thin Diagonal Stripe'], ['lightGrid', 'Thin Horizontal Crosshatch'], ['lightTrellis', 'Thin Diagonal Crosshatch']
]

/** What to paint: one colour, or more than that; null for no fill. `ink` stands for an automatic line colour. */
export type Paint = string | { pattern: string; lines: string; back: string | null } | Gradient
export function paintOf(fill: Fill | undefined, ink: string): Paint | null {
  if (!fill) return null
  if (fill.gradient) return fill.gradient
  const p = fill.pattern
  if (p === undefined || p === 'solid') return fill.color ?? (p ? fill.patternColor ?? ink : null)
  if (p === 'none') return null
  return PATTERNS[p] ? { pattern: p, lines: fill.color ?? ink, back: fill.patternColor ?? null } : fill.color ?? fill.patternColor ?? null
}

/** The one colour that stands for a fill where there is room for only one (filter lists, contrast). */
export function mainColor(fill: Fill | undefined): string | undefined {
  if (!fill) return undefined
  if (fill.gradient) return fill.gradient.stops[0]?.color
  return fill.pattern !== undefined && PATTERNS[fill.pattern] ? fill.patternColor ?? fill.color : fill.color
}

const rgb = (hex: string) => { const n = parseInt(hex.slice(1, 7), 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255] }
export function isDark(hex: string): boolean {
  const [r, g, b] = rgb(hex)
  return 0.299 * r + 0.587 * g + 0.114 * b < 128
}
function blend(lines: string, back: string, part: number): string {
  const a = rgb(lines), b = rgb(back)
  return `rgb(${a.map((v, i) => Math.round(v * part + b[i] * (1 - part))).join(',')})`
}

/** Areas of a gradient, each with one linear gradient from (x1,y1) to (x2,y2). */
export interface GradientArea { points: [number, number][]; line: [number, number, number, number] }
export function gradientAreas(g: Gradient, w: number, h: number): GradientArea[] {
  if (g.type === 'linear') {
    // Excel turns the direction in a square and stretches that over the cell.
    const a = ((g.degree ?? 0) * Math.PI) / 180, cos = Math.cos(a), sin = Math.sin(a)
    const nx = cos / w, ny = sin / h, k = (Math.abs(cos) + Math.abs(sin)) / 2 / (nx * nx + ny * ny)
    return [{ points: [[0, 0], [w, 0], [w, h], [0, h]], line: [w / 2 - nx * k, h / 2 - ny * k, w / 2 + nx * k, h / 2 + ny * k] }]
  }
  // From an inner rectangle (usually a corner or the centre) to the four edges.
  const x1 = (g.left ?? 0) * w, x2 = Math.max(x1, (g.right ?? 0) * w), y1 = (g.top ?? 0) * h, y2 = Math.max(y1, (g.bottom ?? 0) * h)
  const out: GradientArea[] = []
  if (x2 > x1 && y2 > y1) out.push({ points: [[x1, y1], [x2, y1], [x2, y2], [x1, y2]], line: [x1, y1, x1 - 1, y1] })
  if (y1 > 0) out.push({ points: [[0, 0], [w, 0], [x2, y1], [x1, y1]], line: [0, y1, 0, 0] })
  if (y2 < h) out.push({ points: [[0, h], [w, h], [x2, y2], [x1, y2]], line: [0, y2, 0, h] })
  if (x1 > 0) out.push({ points: [[0, 0], [0, h], [x1, y2], [x1, y1]], line: [x1, 0, 0, 0] })
  if (x2 < w) out.push({ points: [[w, 0], [w, h], [x2, y2], [x2, y1]], line: [x2, 0, w, 0] })
  return out
}

const tiles = new Map<string, CanvasPattern | null>()
function tile(ctx: CanvasRenderingContext2D, p: string, lines: string, back: string): CanvasPattern | null {
  const key = `${p}|${lines}|${back}`
  let t = tiles.get(key)
  if (t === undefined) {
    t = null
    if (typeof document !== 'undefined') {
      const rows = PATTERNS[p], c = document.createElement('canvas')
      c.width = rows[0].length; c.height = rows.length
      const k = c.getContext('2d')
      if (k) {
        k.fillStyle = back; k.fillRect(0, 0, c.width, c.height)
        k.fillStyle = lines
        rows.forEach((row, y) => [...row].forEach((v, x) => { if (v === '1') k.fillRect(x, y, 1, 1) }))
        t = ctx.createPattern(c, 'repeat') ?? null
      }
    }
    if (tiles.size > 200) tiles.clear()
    tiles.set(key, t)
  }
  return t
}

/** Fill a cell. `bg`: the sheet's own colour, seen through patterns without a background. */
export function drawPaint(ctx: CanvasRenderingContext2D, paint: Paint, x: number, y: number, w: number, h: number, bg: string): void {
  if (typeof paint === 'string') { ctx.fillStyle = paint; ctx.fillRect(x, y, w, h); return }
  if ('pattern' in paint) {
    const back = paint.back ?? bg, t = tile(ctx, paint.pattern, paint.lines, back)
    if (!t) {
      const rows = PATTERNS[paint.pattern].join('')
      ctx.fillStyle = blend(paint.lines, back, [...rows].filter((v) => v === '1').length / rows.length)
    } else ctx.fillStyle = t
    // The tile hangs on the cell, so that it scrolls along with it.
    ctx.save()
    ctx.translate(x, y)
    ctx.fillRect(0, 0, w, h)
    ctx.restore()
    return
  }
  ctx.save()
  ctx.beginPath()
  ctx.rect(x, y, w, h)
  ctx.clip()
  ctx.translate(x, y)
  for (const a of gradientAreas(paint, w, h)) {
    const g = ctx.createLinearGradient(...a.line)
    for (const s of paint.stops) g.addColorStop(Math.min(1, Math.max(0, s.position)), s.color)
    ctx.fillStyle = g
    ctx.beginPath()
    a.points.forEach(([px, py], i) => (i ? ctx.lineTo(px, py) : ctx.moveTo(px, py)))
    ctx.closePath()
    ctx.fill()
    if (a.points.length && paint.type === 'path') { ctx.strokeStyle = g; ctx.lineWidth = 1; ctx.stroke() } // no hairlines between the areas
  }
  ctx.restore()
}

let ids = 0
/** The same fill as an SVG image of w×h, for print. */
const safe = (c: string) => (/^#[0-9a-f]{3,8}$/i.test(c) ? c : '#000000')
export function paintSvg(paint: Exclude<Paint, string>, w: number, h: number): string {
  const id = `f${++ids}`, n = (v: number) => Math.round(v * 100) / 100
  let defs = '', body = ''
  if ('pattern' in paint) {
    const rows = PATTERNS[paint.pattern]
    const dots = rows.map((row, y) => [...row].map((v, x) => (v === '1' ? `M${x} ${y}h1v1h-1z` : '')).join('')).join('')
    defs = `<pattern id="${id}" width="${rows[0].length}" height="${rows.length}" patternUnits="userSpaceOnUse">${paint.back ? `<rect width="8" height="8" fill="${safe(paint.back)}"/>` : ''}<path d="${dots}" fill="${safe(paint.lines)}"/></pattern>`
    body = `<rect width="100%" height="100%" fill="url(#${id})"/>`
  } else {
    gradientAreas(paint, w, h).forEach((a, i) => {
      const [x1, y1, x2, y2] = a.line
      defs += `<linearGradient id="${id}-${i}" gradientUnits="userSpaceOnUse" x1="${n(x1)}" y1="${n(y1)}" x2="${n(x2)}" y2="${n(y2)}">${paint.stops.map((s) => `<stop offset="${Number(s.position)}" stop-color="${safe(s.color)}"/>`).join('')}</linearGradient>`
      body += `<polygon points="${a.points.map(([px, py]) => `${n(px)},${n(py)}`).join(' ')}" fill="url(#${id}-${i})"${paint.type === 'path' ? ` stroke="url(#${id}-${i})"` : ''}/>`
    })
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${n(w)}" height="${n(h)}"><defs>${defs}</defs>${body}</svg>`
}

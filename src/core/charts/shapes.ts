/** Drawing primitives of a chart scene, and the painter that turns chart formats into them. */
import type { ChartDef } from '../model/types'
import { OFFICE_THEME, type ThemeColors } from '../model/theme'
import { formatCellValue } from '../format'
import { chartColor } from './colors'
import { stopsSvg } from './gradient'
import type { ChartData } from './data'
import type { DashStyle, FillFormat, Gradient, LineFormat, MarkerFormat, MarkerSymbol, ShapeFormat, TextFormat } from './types'

/** "#rrggbb", or a token ('bg', 'text', 'muted', 'grid', 'axis', 'border') the renderer maps to its theme. */
export type Paint = string

/** A gradient with its colours resolved. One object for all shapes that have it. */
export interface GradientPaint extends Pick<Gradient, 'angle' | 'path' | 'center'> { stops: string }

interface Common {
  /** Chart element the shape belongs to (see ChartScene.elements). */
  el?: string
  /** Fill / line opacity. */
  fo?: number
  so?: number
  /** Gradient instead of the fill / line colour. */
  grad?: GradientPaint
  sgrad?: GradientPaint
  /** Cut off at the edges of the plot area. */
  clip?: boolean
}
export type Shape = Common & (
  | { t: 'rect'; x: number; y: number; w: number; h: number; r?: number; fill?: Paint; stroke?: Paint; sw?: number; dash?: string }
  | { t: 'path'; d: string; fill?: Paint; stroke?: Paint; sw?: number; dash?: string; opacity?: number }
  | { t: 'text'; x: number; y: number; text: string; size: number; fill: Paint; anchor: 'start' | 'middle' | 'end'; baseline: 'top' | 'middle' | 'bottom'; bold?: boolean; italic?: boolean; font?: string; rotate?: number }
  | { t: 'circle'; cx: number; cy: number; r: number; fill?: Paint; stroke?: Paint; sw?: number; dash?: string })

export interface Box { x: number; y: number; w: number; h: number }

export interface SceneElement extends Box { id: string; label: string }

/** Where the points of a series are drawn: for tooltips, selection and label placement. */
export interface SceneMarks {
  /** Index in ChartDef.series, -1 for points that belong to no single one. */
  series: number
  index: number[]
  x: number[]
  y: number[]
  /** Bars and boxes: their size, (x, y) being the top left corner. Other points are found by distance. */
  w?: number[]
  h?: number[]
  /** Bubbles: radius. */
  r?: number[]
  /** Slices: centre, radii and angles. */
  arcs?: { cx: number; cy: number; r0: number; r1: number; a0: number; a1: number }[]
  /** Tooltip of the k-th mark. */
  tip(k: number): string
}

export const TITLE_SIZE = 18.5
export const LABEL_SIZE = 12
/** Points to CSS pixels. */
export const PT = 4 / 3

export const r1 = (v: number) => Math.round(v * 10) / 10
/** Math.max over an array without spreading (spread overflows the call stack on huge arrays). */
export function maxOf(xs: readonly number[]): number { let m = -Infinity; for (const x of xs) if (x > m) m = x; return m }

/** Advance widths of the characters 32-126 in the chart font (Calibri and Carlito), in hundredths of the size. */
const WIDTHS = [23, 33, 40, 50, 51, 71, 68, 22, 30, 30, 50, 50, 25, 31, 25, 39, 51, 51, 51, 51, 51, 51, 51, 51, 51, 51, 27, 27, 50, 50, 50, 46, 89, 58, 54, 53, 62, 49, 46, 63, 62, 25, 32, 52, 42, 85, 65, 66, 52, 67, 54, 46, 49, 64, 57, 89, 52, 49, 47, 31, 39, 31, 50, 50, 29, 48, 53, 42, 53, 50, 31, 47, 53, 23, 24, 45, 23, 80, 53, 53, 53, 53, 35, 39, 33, 53, 45, 71, 43, 45, 40, 31, 46, 31, 50]
/** Text width without a DOM. Letters outside ASCII count as an average one, East Asian ones as a full square. */
export function textWidth(text: string, size: number): number {
  let w = 0
  for (const ch of text) { const c = ch.codePointAt(0)!; w += c < 32 ? 0 : c < 127 ? WIDTHS[c - 32] : c >= 0x1100 && c < 0x1ffff && !(c >= 0x2000 && c < 0x2e80) ? 100 : 54 }
  return (w * size) / 100
}

export function ellipsize(text: string, size: number, max: number): string {
  if (textWidth(text, size) <= max) return text
  let t = text
  while (t.length > 1 && textWidth(t + '…', size) > max) t = t.slice(0, -1)
  return t + '…'
}

/** Break a text at spaces into lines no wider than `max`; the last allowed line is cut. */
export function wrap(text: string, size: number, max: number, lines = 3): string[] {
  const out: string[] = []
  for (const part of text.split('\n')) {
    let line = ''
    for (const word of part.split(' ')) {
      const next = line ? `${line} ${word}` : word
      if (line && textWidth(next, size) > max) { out.push(line); line = word } else line = next
    }
    out.push(line)
  }
  if (out.length > lines) return [...out.slice(0, lines - 1), out.slice(lines - 1).join(' ')].map((l) => ellipsize(l, size, max))
  return out.map((l) => ellipsize(l, size, max))
}

/** Format with binary noise removed relative to the value's own magnitude (1e-12 stays 1e-12). */
export const fmtNum = (v: number, fmt: string | undefined): string => {
  const f = fmt && fmt !== '@' && fmt !== 'General' ? fmt : undefined
  return formatCellValue(Number.isFinite(v) ? Number(v.toPrecision(12)) : v, f).text.trim()
}

const DASH: Record<DashStyle, number[]> = { solid: [], sysDot: [1, 1], sysDash: [3, 1], dash: [4, 3], dashDot: [4, 3, 1, 3], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3] }
export const dashArray = (d: DashStyle | undefined, width: number): string | undefined => (d && d !== 'solid' ? DASH[d].map((n) => r1(n * Math.max(1, width))).join(' ') : undefined)

export interface TextStyle { size: number; fill: Paint; bold?: boolean; italic?: boolean; font?: string }

/** Collects the shapes of a scene. `el` is put on everything drawn until it changes. */
export class Painter {
  shapes: Shape[] = []
  elements: SceneElement[] = []
  marks: SceneMarks[] = []
  readonly theme: ThemeColors
  el: string | undefined
  clip = false
  constructor(readonly def: ChartDef, readonly data: ChartData, readonly width: number, readonly height: number) {
    this.theme = data.theme ?? OFFICE_THEME
  }

  /** The same picture drawn from another definition (a histogram is drawn as a column chart of its bins). */
  with(def: ChartDef, data: ChartData): Painter {
    const p = new Painter(def, data, this.width, this.height)
    p.shapes = this.shapes
    p.elements = this.elements
    p.marks = this.marks
    return p
  }

  color(c: string | undefined, auto: Paint): Paint { return c === undefined ? auto : chartColor(c, this.theme) }

  add(s: Shape): void {
    if (this.el !== undefined && s.el === undefined) s.el = this.el
    if (this.clip) s.clip = true
    this.shapes.push(s)
  }
  /** Run `fn` with everything drawn in it belonging to `el`. */
  as(el: string | undefined, fn: () => void): void {
    const was = this.el
    this.el = el
    fn()
    this.el = was
  }
  element(id: string, label: string, b: Box): void { this.elements.push({ id, label, x: r1(b.x), y: r1(b.y), w: r1(Math.max(0, b.w)), h: r1(Math.max(0, b.h)) }) }

  private readonly grads = new Map<Gradient, GradientPaint>()
  private gradient(g: Gradient | undefined): GradientPaint | undefined {
    if (!g?.stops.length) return undefined
    let paint = this.grads.get(g)
    if (!paint) this.grads.set(g, (paint = { stops: stopsSvg(g, this.theme), ...(g.path ? { path: g.path, ...(g.center ? { center: g.center } : {}) } : { angle: g.angle ?? 0 }) }))
    return paint
  }

  fill(f: FillFormat | undefined, auto: Paint | undefined): { fill?: Paint; fo?: number; grad?: GradientPaint } {
    if (f?.none) return {}
    const grad = this.gradient(f?.gradient), fill = f?.color === undefined ? auto ?? (grad && this.color(f!.gradient!.stops[0].color, 'muted')) : this.color(f.color, 'muted')
    return { ...(grad ? { grad } : {}), ...(fill === undefined ? {} : { fill }), ...(f?.transparency ? { fo: 1 - f.transparency } : {}) }
  }
  /** Line of `width` px unless the format says otherwise; `auto` undefined = no line by default. */
  line(l: LineFormat | undefined, auto: Paint | undefined, width = 1): { stroke?: Paint; sw?: number; dash?: string; so?: number; sgrad?: GradientPaint } {
    const sgrad = this.gradient(l?.gradient)
    if (l?.none || (auto === undefined && l?.color === undefined && !sgrad)) return {}
    const sw = l?.width === undefined ? width : Math.max(0.25, l.width * PT), dash = dashArray(l?.dash, sw)
    return { ...(sgrad ? { sgrad } : {}), stroke: this.color(l?.color, auto ?? 'muted'), sw, ...(dash ? { dash } : {}), ...(l?.transparency ? { so: 1 - l.transparency } : {}) }
  }
  box(f: ShapeFormat | undefined, b: Box, autoFill?: Paint, autoLine?: Paint, r?: number): void {
    const fill = this.fill(f?.fill, autoFill), line = this.line(f?.line, autoLine)
    if (fill.fill || line.stroke) this.add({ t: 'rect', x: r1(b.x), y: r1(b.y), w: r1(Math.max(0, b.w)), h: r1(Math.max(0, b.h)), ...(r ? { r } : {}), ...fill, ...line })
  }
  /** Text style: the element's own over the whole chart's over the default size. */
  text(t: TextFormat | undefined, size: number, fill: Paint = 'muted', bold = false): TextStyle {
    const all = this.def.text
    const pt = t?.size ?? (all?.size === undefined ? undefined : size === TITLE_SIZE ? all.size * 1.2 : all.size)
    return { size: pt === undefined ? size : pt * PT, fill: this.color(t?.color ?? all?.color, fill), ...((t?.bold ?? all?.bold ?? bold) ? { bold: true } : {}), ...((t?.italic ?? all?.italic) ? { italic: true } : {}), ...((t?.font ?? all?.font) ? { font: t?.font ?? all?.font } : {}) }
  }
  write(text: string, x: number, y: number, st: TextStyle, anchor: 'start' | 'middle' | 'end' = 'middle', baseline: 'top' | 'middle' | 'bottom' = 'middle', rotate?: number): void {
    this.add({ t: 'text', x: r1(x), y: r1(y), text, anchor, baseline, ...st, ...(rotate ? { rotate } : {}) })
  }

  /** A marker; plain round ones are circles, the others paths. */
  marker(x: number, y: number, m: MarkerFormat | undefined, symbol: MarkerSymbol, color: Paint, el?: string): void {
    if (symbol === 'none') return
    const d = (m?.size ?? 5) * PT, r = d / 2, open = symbol === 'x' || symbol === 'star' || symbol === 'plus'
    const fill = open ? {} : this.fill(m?.fill, color), line = this.line(m?.line, open ? color : undefined, open ? 1.25 : 1)
    const at = el ?? this.el
    const tag = at === undefined ? {} : { el: at }
    if (symbol === 'circle' || symbol === 'auto') return this.add({ t: 'circle', cx: r1(x), cy: r1(y), r: r1(r), ...fill, ...line, ...tag })
    this.add({ t: 'path', d: markerPath(symbol, x, y, r), ...fill, ...line, ...tag })
  }
}

/** Automatic symbols by series, in Office's order. */
export const AUTO_SYMBOLS: MarkerSymbol[] = ['circle', 'square', 'diamond', 'triangle', 'x', 'star', 'plus', 'dot', 'dash']

export function markerPath(s: MarkerSymbol, x: number, y: number, r: number): string {
  const p = (dx: number, dy: number) => `${r1(x + dx)} ${r1(y + dy)}`
  switch (s) {
    case 'square': return `M${p(-r, -r)}L${p(r, -r)}L${p(r, r)}L${p(-r, r)}Z`
    case 'diamond': return `M${p(0, -r)}L${p(r, 0)}L${p(0, r)}L${p(-r, 0)}Z`
    case 'triangle': return `M${p(0, -r)}L${p(r, r)}L${p(-r, r)}Z`
    case 'x': return `M${p(-r, -r)}L${p(r, r)}M${p(r, -r)}L${p(-r, r)}`
    case 'plus': return `M${p(-r, 0)}L${p(r, 0)}M${p(0, -r)}L${p(0, r)}`
    case 'star': return `M${p(-r, -r)}L${p(r, r)}M${p(r, -r)}L${p(-r, r)}M${p(0, -r)}L${p(0, r)}`
    case 'dash': return `M${p(-r, -r / 3)}L${p(r, -r / 3)}L${p(r, r / 3)}L${p(-r, r / 3)}Z`
    case 'dot': return `M${p(-r / 2, -r / 3)}L${p(r / 2, -r / 3)}L${p(r / 2, r / 3)}L${p(-r / 2, r / 3)}Z`
    default: return `M${p(-r, 0)}A${r1(r)} ${r1(r)} 0 1 1 ${p(r, 0)}A${r1(r)} ${r1(r)} 0 1 1 ${p(-r, 0)}Z`
  }
}

/**
 * Polyline through points (null = gap). Very long series are decimated to min/max per pixel
 * column so a 100k-point line stays cheap to draw.
 */
export function linePath(pts: ([number, number] | null)[], widthPx: number): string {
  const n = pts.length
  if (n > widthPx * 2 && widthPx > 0) {
    let d = ''
    let bucket = -1
    let lo: [number, number] | null = null
    let hi: [number, number] | null = null
    let pen = false
    const flush = () => {
      if (!lo || !hi) return
      const [a, b] = lo[0] <= hi[0] ? [lo, hi] : [hi, lo]
      d += `${pen ? 'L' : 'M'}${r1(a[0])} ${r1(a[1])}L${r1(b[0])} ${r1(b[1])}`
      pen = true
    }
    for (const p of pts) {
      if (!p) {
        flush()
        lo = hi = null
        pen = false
        continue
      }
      const b = Math.floor(p[0])
      if (b !== bucket || !lo) {
        flush()
        bucket = b
        lo = hi = p
      } else {
        if (p[1] < lo[1]) lo = p
        if (p[1] > hi![1]) hi = p
      }
    }
    flush()
    return d
  }
  let d = ''
  let pen = false
  for (const p of pts) {
    if (!p) {
      pen = false
      continue
    }
    d += `${pen ? 'L' : 'M'}${r1(p[0])} ${r1(p[1])}`
    pen = true
  }
  return d
}

/** A curve through the points (null = gap), as Excel's "smoothed line". */
export function smoothPath(pts: ([number, number] | null)[]): string {
  let d = ''
  let run: [number, number][] = []
  const flush = () => {
    if (run.length === 1) d += `M${r1(run[0][0])} ${r1(run[0][1])}`
    if (run.length > 1) {
      d += `M${r1(run[0][0])} ${r1(run[0][1])}`
      for (let i = 0; i < run.length - 1; i++) {
        const p0 = run[i - 1] ?? run[i], p1 = run[i], p2 = run[i + 1], p3 = run[i + 2] ?? p2
        // Control points no further than a third of the way, so steep neighbours do not overshoot sideways.
        const c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6], c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6]
        d += `C${r1(c1[0])} ${r1(c1[1])} ${r1(c2[0])} ${r1(c2[1])} ${r1(p2[0])} ${r1(p2[1])}`
      }
    }
    run = []
  }
  for (const p of pts) if (p) run.push(p); else flush()
  flush()
  return d
}

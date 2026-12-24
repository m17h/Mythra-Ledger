/**
 * Shape geometry: the DrawingML guide formulas and paths of preset (and custom) shapes, evaluated
 * for a size. Pure TS.
 *
 * A geometry is one line of text, both in presets.data.ts and in `ShapeGeom.path`:
 *   adjust values | guides | adjust handles | connection sites | text rectangle | paths
 * Lists are separated by ";". Adjust values are "name number", a guide is a formula without a name
 * (later ones refer to it as $0, $1 … in base 36), the formulas are "* x y z" (x*y/z), "+ x y z"
 * (x+y-z), "/ x y z" ((x+y)/z), "? x y z" (x > 0 ? y : z), a plain value, or a function by name.
 * Handles are "x refX minX maxX refY minY maxY posX posY" or "p refR minR maxR refAng minAng maxAng
 * posX posY"; sites "angle x y"; a path "width,height,fill,stroke:commands". Lengths are EMU, angles
 * 1/60000 degree.
 */
import { PRESET_DATA } from './presets.data'
import type { ShapeGeom } from './types'

export const EMU = 9525
const DEG = 60000

type Seg =
  | { op: 'M' | 'L'; x: number; y: number }
  | { op: 'C'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { op: 'Q'; x1: number; y1: number; x: number; y: number }
  /** Elliptical arc of at most half a turn. */
  | { op: 'A'; rx: number; ry: number; sweep: boolean; x: number; y: number; cx: number; cy: number }
  | { op: 'Z' }
export type PathSegment = Seg
export type FillShade = 'norm' | 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess'
export interface ShapePath { segs: Seg[]; fill: FillShade; stroke: boolean }
export interface Site { x: number; y: number; /** Direction a connector leaves in, degrees clockwise from right. */ angle: number }
export interface Handle { x: number; y: number; index: number }
export interface Outline {
  paths: ShapePath[]
  /** Where text goes. */
  text: { l: number; t: number; r: number; b: number }
  sites: Site[]
  handles: Handle[]
}

interface Formula { op: string; args: string[] }
interface HandleDef { polar: boolean; a: string; minA: string; maxA: string; b: string; minB: string; maxB: string; x: string; y: string }
interface Geometry {
  av: [string, number][]
  gd: Formula[]
  ah: HandleDef[]
  cx: { ang: string; x: string; y: string }[]
  rect: string[]
  paths: { w: string; h: string; fill: FillShade; stroke: boolean; cmds: { op: string; args: string[] }[] }[]
}

const list = (s: string) => (s ? s.split(';') : [])
const OPERATORS = new Set(['*', '+', '/', '?', 'abs', 'at2', 'cat2', 'cos', 'max', 'min', 'mod', 'pin', 'sat2', 'sin', 'sqrt', 'tan', 'val'])

function parse(text: string): Geometry {
  const [av = '', gd = '', ah = '', cx = '', rect = '', paths = ''] = text.split('|')
  return {
    av: list(av).map((s) => { const [n, v] = s.split(' '); return [n, Number(v) || 0] }),
    gd: list(gd).map((s) => { const p = s.split(' '); return OPERATORS.has(p[0]) ? { op: p[0], args: p.slice(1) } : { op: 'val', args: p } }),
    ah: list(ah).map((s) => { const [k, a, minA, maxA, b, minB, maxB, x, y] = s.split(' '); return { polar: k === 'p', a, minA, maxA, b, minB, maxB, x, y } }),
    cx: list(cx).map((s) => { const [ang, x, y] = s.split(' '); return { ang, x, y } }),
    rect: rect ? rect.split(' ') : [],
    paths: list(paths).map((s) => {
      const at = s.indexOf(':'), [w, h, fill, stroke] = s.slice(0, at).split(',')
      const cmds: { op: string; args: string[] }[] = []
      for (const t of s.slice(at + 1).split(' ')) { if (/^[MLCQAZ]$/.test(t)) cmds.push({ op: t, args: [] }); else if (t) cmds[cmds.length - 1]?.args.push(t) }
      return { w, h, fill: (fill || 'norm') as FillShade, stroke: stroke !== '0', cmds }
    })
  }
}

let presets: Map<string, string> | undefined
const texts = () => (presets ??= new Map(PRESET_DATA.split('\n').map((l) => { const i = l.indexOf('|'); return [l.slice(0, i), l.slice(i + 1)] })))
const parsed = new Map<string, Geometry>()
function geometryOf(g: ShapeGeom): Geometry {
  const text = g.path ?? texts().get(g.preset ?? 'rect') ?? texts().get('rect')!
  let p = parsed.get(text)
  if (!p) {
    if (parsed.size > 400) parsed.clear()
    parsed.set(text, (p = parse(text)))
  }
  return p
}

export const isPreset = (name: string): boolean => texts().has(name)
export const presetNames = (): string[] => [...texts().keys()]
/** Adjust values a shape has when it does not say otherwise. */
export const defaultAdjust = (g: ShapeGeom): Record<string, number> => Object.fromEntries(geometryOf(g).av)

const CONST: Record<string, number> = { cd2: 180 * DEG, cd4: 90 * DEG, cd8: 45 * DEG, '3cd4': 270 * DEG, '3cd8': 135 * DEG, '5cd8': 225 * DEG, '7cd8': 315 * DEG }
const rad = (a: number) => (a / DEG) * (Math.PI / 180)
const ang = (r: number) => ((r * 180) / Math.PI) * DEG

/** Values of the names in a geometry, for a size in EMU. */
function scope(geo: Geometry, adj: Record<string, number> | undefined, w: number, h: number): (ref: string) => number {
  const ss = Math.min(w, h)
  const names: Record<string, number> = { w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls: Math.max(w, h) }
  for (const [n, v] of geo.av) names[n] = adj?.[n] ?? v
  const guides: number[] = []
  const get = (ref: string): number => {
    if (ref.charCodeAt(0) === 36) return guides[parseInt(ref.slice(1), 36)] ?? 0
    const v = names[ref] ?? CONST[ref]
    if (v !== undefined) return v
    const part = /^(w|h|ss)d(\d+)$/.exec(ref)
    if (part) return (names[ref] = names[part[1]] / Number(part[2]))
    const n = Number(ref)
    return Number.isFinite(n) ? n : 0
  }
  for (const { op, args } of geo.gd) guides.push(calc(op, get(args[0] ?? '0'), get(args[1] ?? '0'), get(args[2] ?? '0')))
  return get
}
function calc(op: string, x: number, y: number, z: number): number {
  switch (op) {
    case '*': return z ? (x * y) / z : 0
    case '+': return x + y - z
    case '/': return z ? (x + y) / z : 0
    case '?': return x > 0 ? y : z
    case 'abs': return Math.abs(x)
    case 'at2': return ang(Math.atan2(y, x))
    case 'cat2': return x * Math.cos(Math.atan2(z, y))
    case 'sat2': return x * Math.sin(Math.atan2(z, y))
    case 'cos': return x * Math.cos(rad(y))
    case 'sin': return x * Math.sin(rad(y))
    case 'tan': return x * Math.tan(rad(y))
    case 'max': return Math.max(x, y)
    case 'min': return Math.min(x, y)
    case 'mod': return Math.sqrt(x * x + y * y + z * z)
    case 'pin': return y < x ? x : y > z ? z : y
    case 'sqrt': return Math.sqrt(Math.max(0, x))
    default: return x
  }
}

function outlineOf(geo: Geometry, adj: Record<string, number> | undefined, width: number, height: number): Outline {
  const w = width * EMU, h = height * EMU, v = scope(geo, adj, w, h)
  const paths = geo.paths.map((p): ShapePath => {
    // A path may have a coordinate system of its own.
    const pw = p.w ? v(p.w) : 0, ph = p.h ? v(p.h) : 0
    const sx = (pw ? w / pw : 1) / EMU, sy = (ph ? h / ph : 1) / EMU
    const segs: Seg[] = []
    let x = 0, y = 0, x0 = 0, y0 = 0
    for (const { op, args } of p.cmds) {
      const n = args.map(v)
      if (op === 'Z') { segs.push({ op: 'Z' }); x = x0; y = y0; continue }
      if (op === 'M' || op === 'L') for (let i = 0; i + 1 < n.length; i += 2) {
        x = n[i] * sx; y = n[i + 1] * sy
        if (op === 'M') { x0 = x; y0 = y }
        segs.push({ op, x, y })
      }
      else if (op === 'C') for (let i = 0; i + 5 < n.length; i += 6) { x = n[i + 4] * sx; y = n[i + 5] * sy; segs.push({ op, x1: n[i] * sx, y1: n[i + 1] * sy, x2: n[i + 2] * sx, y2: n[i + 3] * sy, x, y }) }
      else if (op === 'Q') for (let i = 0; i + 3 < n.length; i += 4) { x = n[i + 2] * sx; y = n[i + 3] * sy; segs.push({ op, x1: n[i] * sx, y1: n[i + 1] * sy, x, y }) }
      else if (op === 'A') {
        const [wR, hR, st, sw] = n
        // The angles are those of the drawn ray; the ellipse needs its own parameter.
        const turn = (a: number) => { const r = rad(a), full = Math.round(r / (2 * Math.PI)) * 2 * Math.PI; return wR && hR ? Math.atan2(wR * Math.sin(r), hR * Math.cos(r)) + full : r }
        const near = (a: number, to: number) => { while (a - to > Math.PI) a -= 2 * Math.PI; while (to - a > Math.PI) a += 2 * Math.PI; return a }
        const a0 = near(turn(st), rad(st)), a1 = Math.abs(sw) >= 360 * DEG ? a0 + Math.sign(sw) * 2 * Math.PI : near(turn(st + sw), rad(st + sw))
        const rx = Math.abs(wR * sx), ry = Math.abs(hR * sy), cx = x - rx * Math.cos(a0), cy = y - ry * Math.sin(a0)
        const steps = Math.max(1, Math.ceil(Math.abs(a1 - a0) / (Math.PI - 1e-6)))
        for (let i = 1; i <= steps; i++) {
          const a = a0 + ((a1 - a0) * i) / steps
          x = cx + rx * Math.cos(a); y = cy + ry * Math.sin(a)
          segs.push({ op: 'A', rx, ry, sweep: a1 > a0, x, y, cx, cy })
        }
      }
    }
    return { segs, fill: p.fill, stroke: p.stroke }
  })
  const [l, t, r, b] = geo.rect.length === 4 ? geo.rect.map((x) => v(x) / EMU) : [0, 0, width, height]
  return {
    paths,
    text: { l, t, r, b },
    sites: geo.cx.map((c) => ({ x: v(c.x) / EMU, y: v(c.y) / EMU, angle: v(c.ang) / DEG })),
    handles: geo.ah.map((a, index) => ({ x: v(a.x) / EMU, y: v(a.y) / EMU, index }))
  }
}

const outlines = new Map<string, Outline>()
/** The outline of a shape `width` by `height` px large. */
export function outline(g: ShapeGeom, width: number, height: number): Outline {
  const key = `${g.path ?? g.preset}|${g.adj ? JSON.stringify(g.adj) : ''}|${Math.round(width * 100)}|${Math.round(height * 100)}`
  let o = outlines.get(key)
  if (!o) {
    if (outlines.size > 1000) outlines.clear()
    outlines.set(key, (o = outlineOf(geometryOf(g), g.adj, Math.max(0, width), Math.max(0, height))))
  }
  return o
}

const FAR = 2e9
/** Adjust values that bring handle `index` as near to (x, y) as they can. */
export function dragHandle(g: ShapeGeom, width: number, height: number, index: number, x: number, y: number): Record<string, number> {
  const geo = geometryOf(g), a = geo.ah[index]
  const adj = { ...Object.fromEntries(geo.av), ...g.adj }
  if (!a) return adj
  const w = width * EMU, h = height * EMU, tx = x * EMU, ty = y * EMU
  const place = (k: string, value: number) => { const v = scope(geo, { ...adj, [k]: value }, w, h); return [v(a.x) - tx, v(a.y) - ty] }
  const miss = (k: string, value: number) => { const [dx, dy] = place(k, value); return dx * dx + dy * dy }
  const solve = (k: string, min: string, max: string) => {
    if (k === '-') return
    const v = scope(geo, adj, w, h)
    let lo = min === '-' ? -FAR : v(min), hi = max === '-' ? FAR : v(max)
    if (lo <= -FAR || hi >= FAR) { // callout points: straight lines without limits
      const [x0, y0] = place(k, 0), [x1, y1] = place(k, 1e5), dx = x1 - x0, dy = y1 - y0, d = dx * dx + dy * dy
      if (d) adj[k] = Math.round((-(x0 * dx + y0 * dy) / d) * 1e5)
      return
    }
    if (hi < lo) [lo, hi] = [hi, lo]
    let best = adj[k], least = Infinity
    for (let round = 0; round < 6 && hi > lo; round++) {
      const step = (hi - lo) / 40
      for (let i = 0; i <= 40; i++) { const at = lo + step * i, m = miss(k, at); if (m < least - 1e-6) { least = m; best = at } }
      lo = Math.max(lo, best - step); hi = Math.min(hi, best + step)
    }
    adj[k] = Math.round(best)
  }
  for (let i = 0; i < (a.a !== '-' && a.b !== '-' ? 3 : 1); i++) { solve(a.a, a.minA, a.maxA); solve(a.b, a.minB, a.maxB) }
  return adj
}

const num = (n: number) => String(Math.round(n * 100) / 100)
/** The path as SVG path data. */
export function pathData(segs: readonly Seg[]): string {
  let d = ''
  for (const s of segs) {
    if (s.op === 'Z') d += 'Z'
    else if (s.op === 'C') d += `C${num(s.x1)} ${num(s.y1)} ${num(s.x2)} ${num(s.y2)} ${num(s.x)} ${num(s.y)}`
    else if (s.op === 'Q') d += `Q${num(s.x1)} ${num(s.y1)} ${num(s.x)} ${num(s.y)}`
    else if (s.op === 'A') d += `A${num(s.rx)} ${num(s.ry)} 0 0 ${s.sweep ? 1 : 0} ${num(s.x)} ${num(s.y)}`
    else d += `${s.op}${num(s.x)} ${num(s.y)}`
  }
  return d
}

/** Geometry text of a custom shape through `points` (0..1 of its size): lines, or curves with `smooth`. */
export function freeform(points: readonly (readonly [number, number])[], closed: boolean, curve = false): string {
  const S = 100000, p = points.map(([x, y]) => [Math.round(x * S), Math.round(y * S)] as const)
  let c = `M ${p[0]?.join(' ') ?? '0 0'}`
  if (!curve || p.length < 3) c += p.slice(1).map((q) => ` L ${q.join(' ')}`).join('')
  else for (let i = 0; i < p.length - (closed ? 0 : 1); i++) { // Catmull-Rom as Bézier curves
    const at = (k: number) => (closed ? p[(k + p.length) % p.length] : p[Math.max(0, Math.min(p.length - 1, k))]), a = at(i - 1), b = at(i), d = at(i + 1), e = at(i + 2)
    c += ` C ${[b[0] + (d[0] - a[0]) / 6, b[1] + (d[1] - a[1]) / 6, d[0] - (e[0] - b[0]) / 6, d[1] - (e[1] - b[1]) / 6, d[0], d[1]].map(Math.round).join(' ')}`
  }
  return `|||||${S},${S},${closed ? '' : 'none'},:${c}${closed ? ' Z' : ''}`
}

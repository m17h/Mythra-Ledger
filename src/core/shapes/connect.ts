/**
 * Connectors: the way from one connection site to another as Excel draws it, written as one of its
 * connector presets (straight, elbow with 2 to 5 parts, or the curved ones with the same corners).
 * Pure TS; px of the sheet.
 */
import { outline, type Site } from './geometry'
import { boundsOf, pointAt, type DrawingObject, type Place } from './place'
import type { Box, ShapeDef, ShapeGeom } from './types'

/** How far a connector keeps from the shapes it goes around. */
const AWAY = 24
/** Excel never makes a connector flatter than this (12700 EMU); adjust values are parts of its size. */
const LEAST = 4 / 3

export interface RouteEnd {
  x: number
  y: number
  /** Direction the connector leaves the shape in, degrees clockwise from right; absent = free. */
  angle?: number
  /** What to go around. */
  box?: Box
}

type Style = 'straight' | 'elbow' | 'curved'
export const connectorStyle = (g: ShapeGeom | undefined): Style => (/^bent/.test(g?.preset ?? '') ? 'elbow' : /^curved/.test(g?.preset ?? '') ? 'curved' : 'straight')

/** Connection sites of an object; charts and pictures have those of a rectangle. */
export function sitesOf(o: DrawingObject, w: number, h: number): Site[] {
  const s = o as ShapeDef
  if (s.kind === 'group' || s.kind === 'line' || s.kind === 'other') return []
  return outline((o as { geom?: ShapeGeom }).geom ?? { preset: 'rect' }, w, h).sites
}
/** Connection site `index` on the sheet. */
export function siteAt(o: DrawingObject, p: Place, index: number): RouteEnd | null {
  const s = sitesOf(o, p.w, p.h)[index]
  if (!s) return null
  let angle = s.angle
  if (p.flipH) angle = 180 - angle
  if (p.flipV) angle = -angle
  return { ...pointAt(p, s.x, s.y), angle: angle + p.rot, box: boundsOf(p) }
}

/** 0 right, 1 down, 2 left, 3 up */
const DX = [1, 0, -1, 0], DY = [0, 1, 0, -1]
const heading = (angle: number) => ((Math.round(angle / 90) % 4) + 4) % 4

/** Corners from a to b with square turns: as few as possible, then short, in the middle between the shapes. */
function corners(a: RouteEnd, b: RouteEnd): [number, number][] {
  const A = a.box ?? { x: a.x, y: a.y, w: 0, h: 0 }, B = b.box ?? { x: b.x, y: b.y, w: 0, h: 0 }
  const lines = (pa: number, pb: number, a0: number, a1: number, b0: number, b1: number) => {
    const at = new Map<number, number>()
    const add = (v: number, dislike: number) => { const k = Math.round(v * 100) / 100; at.set(k, Math.min(dislike, at.get(k) ?? 9)) }
    add(pa, 0); add(pb, 0)
    for (const v of [a0 - AWAY, a1 + AWAY, b0 - AWAY, b1 + AWAY]) add(v, 1)
    add((pa + pb) / 2, 2)
    if (b0 > a1) add((a1 + b0) / 2, 0)
    if (a0 > b1) add((b1 + a0) / 2, 0)
    return [...at].sort((x, y) => x[0] - y[0])
  }
  const xs = lines(a.x, b.x, A.x, A.x + A.w, B.x, B.x + B.w), ys = lines(a.y, b.y, A.y, A.y + A.h, B.y, B.y + B.h)
  const nx = xs.length, ny = ys.length
  const find = (list: [number, number][], v: number) => list.reduce((best, x, i) => (Math.abs(x[0] - v) < Math.abs(list[best][0] - v) ? i : best), 0)
  const inside = (r: Box, x1: number, y1: number, x2: number, y2: number) => Math.max(x1, x2) > r.x + 1 && Math.min(x1, x2) < r.x + r.w - 1 && Math.max(y1, y2) > r.y + 1 && Math.min(y1, y2) < r.y + r.h - 1
  const start = find(xs, a.x) + nx * find(ys, a.y), goal = find(xs, b.x) + nx * find(ys, b.y)
  const last = b.angle === undefined ? -1 : (heading(b.angle) + 2) % 4, first = a.angle === undefined ? -1 : heading(a.angle)
  // Dijkstra over (crossing, direction); small enough for a plain scan.
  const N = nx * ny * 4, cost = new Float64Array(N).fill(Infinity), from = new Int32Array(N).fill(-1), done = new Uint8Array(N)
  const open: number[] = []
  const step = (state: number, d: number, base: number) => {
    const node = state < 0 ? start : state >> 2, i = node % nx, j = (node - i) / nx, i2 = i + DX[d], j2 = j + DY[d]
    if (i2 < 0 || j2 < 0 || i2 >= nx || j2 >= ny) return
    const x1 = xs[i][0], y1 = ys[j][0], x2 = xs[i2][0], y2 = ys[j2][0], to = (i2 + nx * j2) * 4 + d
    const turned = state >= 0 && (state & 3) !== d
    if (state >= 0 && (state & 3) === (d + 2) % 4) return
    const through = (inside(A, x1, y1, x2, y2) ? 1 : 0) + (inside(B, x1, y1, x2, y2) ? 1 : 0)
    const c = base + Math.abs(x2 - x1) + Math.abs(y2 - y1) + (turned ? 1e4 : 0) + (turned || state < 0 ? (d % 2 ? xs[i][1] : ys[j][1]) : 0) + through * 1e6
    if (c < cost[to]) { cost[to] = c; from[to] = state; open.push(to) }
  }
  for (let d = 0; d < 4; d++) if (first < 0 || d === first) step(-1, d, 0)
  let end = -1, best = Infinity
  while (open.length) {
    let k = 0
    for (let i = 1; i < open.length; i++) if (cost[open[i]] < cost[open[k]]) k = i
    const s = open[k]
    open[k] = open[open.length - 1]; open.pop()
    if (done[s]) continue
    done[s] = 1
    if (cost[s] >= best) break
    if (s >> 2 === goal) { const c = cost[s] + (last < 0 || (s & 3) === last ? 0 : 1e5); if (c < best) { best = c; end = s } }
    for (let d = 0; d < 4; d++) step(s, d, cost[s])
  }
  if (end < 0) return [[a.x, a.y], [b.x, b.y]]
  const pts: [number, number][] = [[b.x, b.y]]
  for (let s = end; s >= 0; s = from[s]) {
    const prev = from[s], node = prev < 0 ? start : prev >> 2, i = node % nx
    if (prev < 0) pts.push([a.x, a.y])
    else if ((prev & 3) !== (s & 3)) pts.push([xs[i][0], ys[(node - i) / nx][0]])
  }
  return pts.reverse()
}

export interface Route { place: Place; geom: ShapeGeom }

/** Place and geometry of a connector from `a` to `b`. `was`: its geometry until now. */
export function route(a: RouteEnd, b: RouteEnd, was: ShapeGeom | undefined): Route {
  const style = connectorStyle(was), cx = (a.x + b.x) / 2, cy = (a.y + b.y) / 2
  if (style === 'straight') {
    const w = Math.abs(b.x - a.x), h = Math.abs(b.y - a.y)
    return { place: { x: cx - w / 2, y: cy - h / 2, w, h, rot: 0, flipH: b.x < a.x, flipV: b.y < a.y }, geom: was ?? { preset: 'line' } }
  }
  const name = style === 'elbow' ? 'bentConnector' : 'curvedConnector'
  let p = corners(a, b)
  const turn = Math.abs(p[1][0] - p[0][0]) < Math.abs(p[1][1] - p[0][1]) // leaves up or down
  if (p.length > 6) p = [...p.slice(0, 5), p[p.length - 1]]
  const dx = b.x - a.x, dy = b.y - a.y
  const w = Math.max(LEAST, Math.abs(turn ? dy : dx)), h = Math.max(turn || p.length !== 2 ? LEAST : 0, Math.abs(turn ? dx : dy))
  // Along the first part and across it, as parts of the size.
  const along = (q: [number, number]) => Math.round(((turn ? q[1] - a.y : q[0] - a.x) * (Math.sign(turn ? dy : dx) || 1) * 1e5) / w)
  const across = (q: [number, number]) => Math.round(((turn ? q[0] - a.x : q[1] - a.y) * (Math.sign(turn ? dx : dy) || 1) * 1e5) / h)
  const place: Place = { x: cx - w / 2, y: cy - h / 2, w, h, rot: turn ? 90 : 0, flipH: (turn ? dy : dx) < 0, flipV: turn ? dx > 0 : dy < 0 }
  const adj: Record<string, number> = {}
  const parts = p.length - 1
  if (parts === 2) return { place, geom: { preset: name + '2' } }
  if (parts >= 3) adj.adj1 = along(p[1])
  if (parts >= 4) adj.adj2 = across(p[2])
  if (parts >= 5) adj.adj3 = along(p[3])
  // Someone moved the middle part of a plain connection: it stays there.
  if (parts === 3 && adj.adj1 === 50000 && was?.preset === name + '3' && (was.adj?.adj1 ?? -1) > 0 && was.adj!.adj1 < 1e5) adj.adj1 = was.adj!.adj1
  for (const k of Object.keys(adj)) if (adj[k] === 50000) delete adj[k]
  return { place, geom: { preset: name + (parts < 3 ? 3 : Math.min(5, parts)), ...(Object.keys(adj).length ? { adj } : {}) } }
}

/** Where a connector or line starts and ends on the sheet. */
export function lineEnds(p: Place): { start: { x: number; y: number }; end: { x: number; y: number } } {
  return { start: pointAt(p, 0, 0), end: pointAt(p, p.w, p.h) }
}

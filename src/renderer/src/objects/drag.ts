/** What dragging an object, or one of its handles, does to the selected objects. Pure TS; px of the sheet at zoom 1. */
import type { HandleId } from '@core/charts/anchor'
import type { ObjectChange } from '@core/commands/objects'
import { route, siteAt, sitesOf, lineEnds, type RouteEnd } from '@core/shapes/connect'
import { resizeLike, resizePlace, straightened, turnPlace } from '@core/shapes/edit'
import { dragHandle } from '@core/shapes/geometry'
import { boundsOf, pointIn, unionOf, type Axes, type Place, type Placed } from '@core/shapes/place'
import type { ShapeDef } from '@core/shapes/types'
import { snapped } from './scene'

export type Grip = 'move' | 'turn' | 'start' | 'end' | `adjust:${number}` | HandleId
export interface Drag {
  grip: Grip
  /** The object that was grabbed. */
  lead: string
  /** Everything that goes along, the grabbed one too. */
  ids: readonly string[]
  from: { x: number; y: number }
  /** Places when the drag started. */
  items: ReadonlyMap<string, Placed>
}
export interface Keys { shift: boolean; alt: boolean; mod: boolean }
export interface Dragged {
  changes: ObjectChange[]
  /** Copies are made this far away; the originals stay. */
  copy?: { x: number; y: number }
  /** Shape whose connection sites show, and the one that was hit. */
  sites?: { id: string; hit?: number }
}

const turns = (p: Placed) => p.ref.kind === 'image' || (p.ref.kind === 'shape' && !['control', 'slicer', 'other'].includes(p.ref.obj.kind))
const mirrors = turns

/** The connection site near a point (`reach` px), or the shape that is there. */
export function siteNear(items: Iterable<Placed>, x: number, y: number, reach: number, not?: string): { id: string; hit?: number; end?: RouteEnd } | null {
  let over: string | null = null, best: { id: string; hit: number; end: RouteEnd } | null = null, least = reach
  for (const p of items) {
    const o = p.ref.obj
    if (p.hidden || o.id === not) continue
    const b = boundsOf(p.place)
    if (x < b.x - reach || y < b.y - reach || x > b.x + b.w + reach || y > b.y + b.h + reach) continue
    const n = sitesOf(o, p.place.w, p.place.h).length
    if (n) over = o.id
    for (let i = 0; i < n; i++) {
      const end = siteAt(o, p.place, i)!, d = Math.hypot(end.x - x, end.y - y)
      if (d <= least) { least = d; best = { id: o.id, hit: i, end } }
    }
  }
  return best ?? (over ? { id: over } : null)
}

export function dragged(d: Drag, now: { x: number; y: number }, keys: Keys, axes: Axes, zoom: number): Dragged {
  const lead = d.items.get(d.lead)
  if (!lead) return { changes: [] }
  const all = d.ids.flatMap((id) => d.items.get(id) ?? []), p = lead.place
  let dx = now.x - d.from.x, dy = now.y - d.from.y
  if (d.grip === 'move') {
    const u = unionOf(all.map((i) => boundsOf(i.place)))
    if (keys.shift) { if (Math.abs(dx) >= Math.abs(dy)) dy = 0; else dx = 0 }
    if (keys.alt) { if (dx || !keys.shift) dx = snapped(axes.cols, u.x + dx) - u.x; if (dy || !keys.shift) dy = snapped(axes.rows, u.y + dy) - u.y }
    dx = Math.max(dx, -Math.max(0, u.x)); dy = Math.max(dy, -Math.max(0, u.y))
    return { changes: all.map((i) => ({ id: i.ref.obj.id, place: { x: i.place.x + dx, y: i.place.y + dy } })), ...(keys.mod ? { copy: { x: dx, y: dy } } : {}) }
  }
  if (d.grip === 'turn') {
    const cx = p.x + p.w / 2, cy = p.y + p.h / 2, at = (q: { x: number; y: number }) => (Math.atan2(q.y - cy, q.x - cx) * 180) / Math.PI
    let by = at(now) - at(d.from)
    if (keys.shift) by = Math.round((p.rot + by) / 15) * 15 - p.rot
    return { changes: all.filter(turns).map((i) => ({ id: i.ref.obj.id, place: { rot: Math.round(turnPlace(i.place, by).rot * 10) / 10 } })) }
  }
  const s = lead.ref.obj as ShapeDef
  if (d.grip.startsWith('adjust:')) {
    const q = pointIn(p, now.x, now.y)
    return { changes: s.geom ? [{ id: s.id, set: { geom: { ...s.geom, adj: dragHandle(s.geom, p.w, p.h, Number(d.grip.slice(7)), q.x, q.y) } } }] : [] }
  }
  if (d.grip === 'start' || d.grip === 'end') {
    const other = d.grip === 'start' ? 'end' : 'start', ends = lineEnds(p), glued = s.ends?.[other], there = glued && d.items.get(glued.id)
    const stay: RouteEnd = (there && siteAt(there.ref.obj, there.place, glued.site)) || ends[other]
    const near = keys.alt ? null : siteNear(d.items.values(), now.x, now.y, 12 / zoom, s.id), here: RouteEnd = near?.end ?? (keys.shift ? straightened(stay.x, stay.y, now.x, now.y) : now)
    const r = d.grip === 'start' ? route(here, stay, s.geom) : route(stay, here, s.geom), left = { ...(glued ? { [other]: glued } : {}), ...(near?.end ? { [d.grip]: { id: near.id, site: near.hit! } } : {}) }
    return { changes: [{ id: s.id, set: { geom: r.geom, ends: Object.keys(left).length ? left : undefined }, place: r.place }], ...(near ? { sites: { id: near.id, hit: near.hit } } : {}) }
  }
  const grip = d.grip as HandleId, keep = (lead.ref.kind === 'image') !== keys.shift
  let to = resizePlace(p, grip, dx, dy, { keep, center: keys.mod })
  if (keys.alt && !p.rot) to = { ...to, ...snapBox(to, grip, axes) }
  return { changes: all.map((i) => {
    const q = i === lead ? to : resizeLike(i.place, grip, p, to, { center: keys.mod })
    return { id: i.ref.obj.id, place: { ...q, w: Math.max(1, q.w), h: Math.max(1, q.h), ...(mirrors(i) ? {} : { flipH: i.place.flipH, flipV: i.place.flipV }) } }
  }) }
}
/** The sides being pulled go to the nearest edges between cells. */
function snapBox(p: Place, grip: HandleId, axes: Axes): Partial<Place> {
  let l = p.x, r = p.x + p.w, t = p.y, b = p.y + p.h
  if (grip.includes('w')) l = snapped(axes.cols, l)
  if (grip.includes('e')) r = snapped(axes.cols, r)
  if (grip.startsWith('n')) t = snapped(axes.rows, t)
  if (grip.startsWith('s')) b = snapped(axes.rows, b)
  return { x: Math.min(l, r), y: Math.min(t, b), w: Math.abs(r - l), h: Math.abs(b - t) }
}

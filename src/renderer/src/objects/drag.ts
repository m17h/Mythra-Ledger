/** What dragging an object, or one of its handles, does to the selected objects. Pure TS; px of the sheet at zoom 1. */
import type { HandleId } from '@core/charts/anchor'
import type { ObjectChange } from '@core/commands/objects'
import { route, siteAt, sitesOf, lineEnds, type RouteEnd } from '@core/shapes/connect'
import { resizeLike, resizePlace, straightened, turnPlace } from '@core/shapes/edit'
import { dragHandle } from '@core/shapes/geometry'
import { boundsOf, pointIn, unionOf, uprightOf, type Axes, type Place, type Placed } from '@core/shapes/place'
import type { Box, ShapeDef } from '@core/shapes/types'
import { guidesAt, snapTo, type Guide, type Pull } from './guides'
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
  /** What the object lines up with. */
  guides?: Guide[]
}

/** Within so many px of the screen an object goes to a guide. */
const REACH = 5
/** What an object may line up with: the others beside it in its group or on the sheet, as far as they show. */
function around(d: Drag, view: Box | undefined): Box[] {
  const parent = d.items.get(d.lead)!.groups.at(-1), ids = new Set(d.ids), out: Box[] = []
  for (const p of d.items.values()) {
    if (p.hidden || ids.has(p.ref.obj.id) || p.groups.at(-1) !== parent || (p.ref.kind === 'shape' && p.ref.obj.kind === 'line')) continue
    const b = boundsOf(p.place)
    if (!view || (b.x < view.x + view.w && b.x + b.w > view.x && b.y < view.y + view.h && b.y + b.h > view.y)) out.push(b)
  }
  return out
}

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

export function dragged(d: Drag, now: { x: number; y: number }, keys: Keys, axes: Axes, zoom: number, view?: Box): Dragged {
  const lead = d.items.get(d.lead)
  if (!lead) return { changes: [] }
  const all = d.ids.flatMap((id) => d.items.get(id) ?? []), p = lead.place
  let dx = now.x - d.from.x, dy = now.y - d.from.y
  if (d.grip === 'move') {
    const u = unionOf(all.map((i) => boundsOf(i.place)))
    if (keys.shift) { if (Math.abs(dx) >= Math.abs(dy)) dy = 0; else dx = 0 }
    if (keys.alt) { if (dx || !keys.shift) dx = snapped(axes.cols, u.x + dx) - u.x; if (dy || !keys.shift) dy = snapped(axes.rows, u.y + dy) - u.y }
    const pull: { x: Pull; y: Pull } = { x: keys.shift && !dx ? null : 'all', y: keys.shift && !dy ? null : 'all' }, near = keys.alt ? [] : around(d, view)
    if (near.length) { const by = snapTo({ ...u, x: u.x + dx, y: u.y + dy }, near, pull, REACH / zoom); dx += by.dx; dy += by.dy }
    dx = Math.max(dx, -Math.max(0, u.x)); dy = Math.max(dy, -Math.max(0, u.y))
    return { changes: all.map((i) => ({ id: i.ref.obj.id, place: { x: i.place.x + dx, y: i.place.y + dy } })), ...(keys.mod ? { copy: { x: dx, y: dy } } : {}), ...(near.length ? { guides: guidesAt({ ...u, x: u.x + dx, y: u.y + dy }, near, pull) } : {}) }
  }
  const still = uprightOf([...d.items.values()].flatMap((i) => (i.ref.kind === 'shape' ? [i.ref.obj] : []))), turns = (i: Placed) => i.ref.kind !== 'chart' && !still.has(i.ref.obj.id)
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
  const near = keys.alt || p.rot ? [] : around(d, view), pull: { x: Pull; y: Pull } = { x: /w/.test(grip) ? 'lo' : /e/.test(grip) ? 'hi' : null, y: /n/.test(grip) ? 'lo' : /s/.test(grip) ? 'hi' : null }
  if (near.length && to.flipH === p.flipH && to.flipV === p.flipV) {
    const by = snapTo(to, near, pull, REACH / zoom), sx = pull.x === 'lo' ? -1 : 1, sy = pull.y === 'lo' ? -1 : 1, both = keys.mod ? 2 : 1
    if (keep && pull.x && pull.y && p.w && p.h) {
      // The other side follows: only the nearer of the two lines can be met.
      const wide = by.dx && (!by.dy || Math.abs(by.dx) <= Math.abs(by.dy)), k = wide ? (to.w + sx * by.dx * both) / p.w : by.dy ? (to.h + sy * by.dy * both) / p.h : 0
      if (k > 0) to = resizePlace(p, grip, (sx * p.w * (k - 1)) / both, (sy * p.h * (k - 1)) / both, { keep, center: keys.mod })
    } else if (by.dx || by.dy) to = resizePlace(p, grip, dx + by.dx, dy + by.dy, { keep, center: keys.mod })
  }
  if (keys.alt && !p.rot) to = { ...to, ...snapBox(to, grip, axes) }
  return { changes: all.map((i) => {
    const q = i === lead ? to : resizeLike(i.place, grip, p, to, { center: keys.mod })
    return { id: i.ref.obj.id, place: { ...q, w: Math.max(1, q.w), h: Math.max(1, q.h), ...(turns(i) ? {} : { flipH: i.place.flipH, flipV: i.place.flipV }) } }
  }), ...(near.length ? { guides: guidesAt(to, near, pull) } : {}) }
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

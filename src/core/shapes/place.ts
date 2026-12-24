/**
 * Where drawing objects are: how they follow the cells under them, members of groups inside their
 * group, and what turning does to a box. Pure TS; everything in px at zoom 1 unless a zoom is given.
 */
import { MAX_COLS, MAX_ROWS } from '../model/address'
import { Axis } from '../model/axis'
import type { Sheet } from '../model/sheet'
import type { ChartDef, ImageDef, SheetProps } from '../model/types'
import { anchorRect, rectToAnchor, type AxisLike } from '../charts/anchor'
import type { Box, ObjectAnchor, Placement, ShapeDef, Turned } from './types'

export type DrawingObject = ChartDef | ImageDef | ShapeDef
export type ObjectRef = { kind: 'chart'; obj: ChartDef } | { kind: 'image'; obj: ImageDef } | { kind: 'shape'; obj: ShapeDef }
export interface Axes { cols: AxisLike; rows: AxisLike }
/** The unturned box of an object and how it is mirrored and turned about its middle. */
export interface Place extends Box { rot: number; flipH: boolean; flipV: boolean }

/** Column and row positions of a sheet at zoom 1. */
export function sheetAxes(sheet: Sheet): { rows: Axis; cols: Axis } {
  const sizes = (custom: Iterable<[number, number]>, hidden: Iterable<number>) => {
    const out: [number, number][] = [...custom]
    for (const i of hidden) out.push([i, 0])
    return out
  }
  return {
    cols: new Axis(MAX_COLS, sheet.props.defaultColWidth, sizes(sheet.colWidths, sheet.hiddenCols)),
    rows: new Axis(MAX_ROWS, sheet.props.defaultRowHeight, sizes(sheet.rowHeights, sheet.hiddenRows), sheet.props.hiddenFrom)
  }
}

/** Anchors describe an object turned by about a quarter by the box it fills on the sheet. */
export const quarter = (rot = 0): boolean => { const r = ((rot % 180) + 180) % 180; return r >= 45 && r < 135 }
/** The box with its sides swapped about the middle. */
export const swapBox = (b: Box): Box => ({ x: b.x + (b.w - b.h) / 2, y: b.y + (b.h - b.w) / 2, w: b.h, h: b.w })

const turnOf = (o: DrawingObject): Turned => (o as Turned)
const sideways = (o: DrawingObject) => quarter(turnOf(o).rot)

export const placementOf = (a: ObjectAnchor): Placement => (a.at ? 'free' : a.ext ? 'move' : 'moveAndSize')
/** `corners` following the cells the way `placement` says. */
export function withPlacement(corners: ObjectAnchor, placement: Placement, box: Box): ObjectAnchor {
  const { from, to } = corners, size = { w: round(box.w), h: round(box.h) }
  return placement === 'moveAndSize' ? { from, to } : placement === 'move' ? { from, to, ext: size } : { from, to, ext: size, at: { x: round(box.x), y: round(box.y) } }
}
const round = (v: number) => Math.round(v * 100) / 100

/** Unturned box of an object that is in no group. */
export function boxOf(o: DrawingObject, axes: Axes, zoom = 1): Box {
  const r = anchorRect(o.anchor, axes.cols, axes.rows, zoom)
  return sideways(o) ? swapBox(r) : r
}
/** Anchor that puts an object's unturned box at `box` (px at `zoom`), following the cells as `placement` (default: as before). */
export function anchorFor(o: Pick<DrawingObject, 'anchor'> & Turned, box: Box, axes: Axes, zoom = 1, placement: Placement = placementOf(o.anchor)): ObjectAnchor {
  const b = quarter(o.rot) ? swapBox(box) : box
  const on = { ...b, x: Math.max(0, b.x), y: Math.max(0, b.y) }
  return withPlacement(rectToAnchor(on, axes.cols, axes.rows, zoom), placement, { x: on.x / zoom, y: on.y / zoom, w: b.w / zoom, h: b.h / zoom })
}

const deg = (r: number) => ((r % 360) + 360) % 360
/** Place on the sheet of a member with `box` in the coordinates (`space`) of a group at `g`. */
export function placeInGroup(o: DrawingObject, g: Place, space: { w: number; h: number }): Place {
  const b = o.inGroup ?? { x: 0, y: 0, w: space.w, h: space.h }, t = turnOf(o)
  const sx = space.w ? g.w / space.w : 1, sy = space.h ? g.h / space.h : 1
  let dx = (b.x + b.w / 2 - space.w / 2) * sx, dy = (b.y + b.h / 2 - space.h / 2) * sy
  if (g.flipH) dx = -dx
  if (g.flipV) dy = -dy
  const a = (g.rot * Math.PI) / 180, cos = Math.cos(a), sin = Math.sin(a), q = quarter(t.rot)
  const w = b.w * (q ? sy : sx), h = b.h * (q ? sx : sy)
  const cx = g.x + g.w / 2 + dx * cos - dy * sin, cy = g.y + g.h / 2 + dx * sin + dy * cos
  return { x: cx - w / 2, y: cy - h / 2, w, h, rot: deg(g.rot + (g.flipH !== g.flipV ? -(t.rot ?? 0) : t.rot ?? 0)), flipH: g.flipH !== !!t.flipH, flipV: g.flipV !== !!t.flipV }
}
/** The other way round: box and turn a member needs in the group to be at `p` on the sheet. */
export function boxInGroup(p: Place, g: Place, space: { w: number; h: number }): { inGroup: Box; rot: number; flipH: boolean; flipV: boolean } {
  const sx = space.w ? g.w / space.w : 1, sy = space.h ? g.h / space.h : 1
  const X = p.x + p.w / 2 - g.x - g.w / 2, Y = p.y + p.h / 2 - g.y - g.h / 2
  const a = (-g.rot * Math.PI) / 180
  let dx = X * Math.cos(a) - Y * Math.sin(a), dy = X * Math.sin(a) + Y * Math.cos(a)
  if (g.flipH) dx = -dx
  if (g.flipV) dy = -dy
  const rot = deg(g.flipH !== g.flipV ? g.rot - p.rot : p.rot - g.rot), q = quarter(rot)
  const w = p.w / ((q ? sy : sx) || 1), h = p.h / ((q ? sx : sy) || 1)
  return { inGroup: { x: (dx / (sx || 1)) + space.w / 2 - w / 2, y: dy / (sy || 1) + space.h / 2 - h / 2, w, h }, rot, flipH: g.flipH !== p.flipH, flipV: g.flipV !== p.flipV }
}

/** The upright rectangle around a turned box. */
export function boundsOf(p: Box & { rot?: number }): Box {
  const a = ((p.rot ?? 0) * Math.PI) / 180, c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a)), w = p.w * c + p.h * s, h = p.w * s + p.h * c
  return { x: p.x + (p.w - w) / 2, y: p.y + (p.h - h) / 2, w, h }
}
export function unionOf(boxes: readonly Box[]): Box {
  const x = Math.min(...boxes.map((b) => b.x)), y = Math.min(...boxes.map((b) => b.y))
  return { x, y, w: Math.max(...boxes.map((b) => b.x + b.w)) - x, h: Math.max(...boxes.map((b) => b.y + b.h)) - y }
}
/** A point of the unturned box (relative to its corner) on the sheet. */
export function pointAt(p: Place, x: number, y: number): { x: number; y: number } {
  let dx = x - p.w / 2, dy = y - p.h / 2
  if (p.flipH) dx = -dx
  if (p.flipV) dy = -dy
  const a = (p.rot * Math.PI) / 180
  return { x: p.x + p.w / 2 + dx * Math.cos(a) - dy * Math.sin(a), y: p.y + p.h / 2 + dx * Math.sin(a) + dy * Math.cos(a) }
}
/** A point of the sheet in the unturned box. */
export function pointIn(p: Place, x: number, y: number): { x: number; y: number } {
  const X = x - p.x - p.w / 2, Y = y - p.y - p.h / 2, a = (-p.rot * Math.PI) / 180
  let dx = X * Math.cos(a) - Y * Math.sin(a), dy = X * Math.sin(a) + Y * Math.cos(a)
  if (p.flipH) dx = -dx
  if (p.flipV) dy = -dy
  return { x: dx + p.w / 2, y: dy + p.h / 2 }
}

// ---------------------------------------------------------------------------
// The objects of a sheet
// ---------------------------------------------------------------------------

export interface ObjectNode { ref: ObjectRef; /** Members of a group, back to front. */ kids: ObjectNode[] }

/** Objects of a sheet, back to front, with the members of groups below them. */
/** Shapes that stand upright whatever happens: controls and slicers, objects shown as a frame, and the groups they are in. */
export function uprightOf(shapes: readonly ShapeDef[]): Set<string> {
  const byId = new Map(shapes.map((s) => [s.id, s])), out = new Set<string>()
  for (const s of shapes) if (s.kind === 'control' || s.kind === 'slicer' || s.kind === 'other') for (let x: ShapeDef | undefined = s; x && !out.has(x.id); x = x.group === undefined ? undefined : byId.get(x.group)) out.add(x.id)
  return out
}
export function objectTree(p: Pick<SheetProps, 'charts' | 'images' | 'shapes'>): ObjectNode[] {
  const all: ObjectRef[] = [...p.images.map((obj) => ({ kind: 'image' as const, obj })), ...p.charts.map((obj) => ({ kind: 'chart' as const, obj })), ...(p.shapes ?? []).map((obj) => ({ kind: 'shape' as const, obj }))]
  const groups = new Map<string, ObjectNode>()
  const nodes = all.map((ref, i) => { const n = { ref, kids: [] as ObjectNode[], i }; if (ref.kind === 'shape' && ref.obj.kind === 'group') groups.set(ref.obj.id, n); return n })
  const top: typeof nodes = [], order = (list: ObjectNode[]) => (list as typeof nodes).sort((a, b) => (a.ref.obj.z ?? a.i) - (b.ref.obj.z ?? b.i) || a.i - b.i)
  for (const n of nodes) {
    const g = n.ref.obj.group === undefined ? undefined : groups.get(n.ref.obj.group)
    if (g && g !== n) g.kids.push(n)
    else top.push(n)
  }
  for (const g of groups.values()) order(g.kids)
  return order(top)
}
export function flatten(nodes: readonly ObjectNode[]): ObjectRef[] {
  return nodes.flatMap((n) => [n.ref, ...flatten(n.kids)])
}

export interface Placed { ref: ObjectRef; place: Place; /** Outermost group first. */ groups: string[]; hidden: boolean }
/** Every object with its place on the sheet (px at `zoom`), back to front; groups come before their members. */
export function placeAll(p: Pick<SheetProps, 'charts' | 'images' | 'shapes'>, axes: Axes, zoom = 1): Placed[] {
  const out: Placed[] = []
  const visit = (n: ObjectNode, place: Place, groups: string[], hidden: boolean) => {
    const o = n.ref.obj, off = hidden || !!o.hidden
    out.push({ ref: n.ref, place, groups, hidden: off })
    if (!n.kids.length) return
    const space = (o as ShapeDef).space ?? { w: place.w / zoom, h: place.h / zoom }, inner = [...groups, o.id]
    for (const k of n.kids) visit(k, placeInGroup(k.ref.obj, place, space), inner, off)
  }
  for (const n of objectTree(p)) {
    const t = turnOf(n.ref.obj)
    visit(n, { ...boxOf(n.ref.obj, axes, zoom), rot: deg(t.rot ?? 0), flipH: !!t.flipH, flipV: !!t.flipV }, [], false)
  }
  return out
}

/** Corners of an anchor on the cells as they are now (an object that keeps its size may have grown out of `to`). */
export function cornersNow(a: ObjectAnchor, axes: Axes): ObjectAnchor {
  return a.ext ? { ...rectToAnchor(anchorRect(a, axes.cols, axes.rows, 1), axes.cols, axes.rows, 1), ext: a.ext, ...(a.at ? { at: a.at } : {}) } : a
}

/**
 * An anchor after lines were inserted or deleted; null when the object went with its cells. Corners
 * on deleted lines come to stand where those were.
 */
export function shiftAnchor(a: ObjectAnchor, axis: 'row' | 'col', at: number, count: number, insert: boolean): ObjectAnchor | null {
  if (a.at) return a
  const d = axis === 'row' ? 'dy' : 'dx', last = (axis === 'row' ? MAX_ROWS : MAX_COLS) - 1
  const pt = (q: ObjectAnchor['from']): ObjectAnchor['from'] => {
    const i = q[axis]
    if (i < at) return q
    // It ends where the new lines begin: they come after it.
    if (insert && i === at && q === a.to && !q[d] && a.from[axis] < at) return q
    if (insert) return { ...q, [axis]: Math.min(last, i + count) }
    return i < at + count ? { ...q, [axis]: at, ...(q[d] ? { [d]: 0 } : {}) } : { ...q, [axis]: i - count }
  }
  const gone = (q: ObjectAnchor['from']) => !insert && q[axis] >= at && (q[axis] < at + count || (q[axis] === at + count && !q[d]))
  if (!a.ext && gone(a.to) && gone(a.from)) return null
  const from = pt(a.from), to = pt(a.to)
  if (!a.ext) return from === a.from && to === a.to ? a : { ...a, from, to }
  // It keeps its size: the other corner only follows.
  return from === a.from ? a : { ...a, from, to: { ...a.to, [axis]: Math.max(from[axis], Math.min(last, a.to[axis] + from[axis] - a.from[axis])) } }
}

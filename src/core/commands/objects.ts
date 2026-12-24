/**
 * Undoable commands for the drawing objects of a sheet: charts, pictures, shapes, groups.
 * Each exported command is one undo step.
 */
import { parseSheetRange, type RangeAddress } from '../model/address'
import { newId, type Workbook } from '../model/workbook'
import type { ChartDef, ChartType, ImageDef, SheetProps } from '../model/types'
import { anchorRect, rectToAnchor, type Anchor } from '../charts/anchor'
import { chartFromRange, type SeriesLayout } from '../charts/fromRange'
import { lineEnds, route, siteAt, type RouteEnd } from '../shapes/connect'
import {
  anchorFor, boundsOf, boxInGroup, flatten, objectTree, placeAll, placementOf, pointAt, quarter, sheetAxes, unionOf, withPlacement,
  type Axes, type DrawingObject, type ObjectNode, type ObjectRef as DrawnRef, type Place, type Placed
} from '../shapes/place'
import { shapeLabel } from '../shapes/make'
import { mapObjectRefs, qualifyRef } from '../shapes/refs'
import type { Box, ControlDef, ObjectAnchor, Placement, ShapeDef } from '../shapes/types'
import { liveData } from '../shapes/live'
import { CONTROL_NAMES, controlState, linkedCell, useControl, type ControlAct } from '../shapes/controls'
import type { SlicerCache } from '../slicers/types'
import { setCellInput, type CmdOpts } from './index'
import { freeViewName, reviveSlicerCache, viewNames } from './slicers'

export type ObjectKind = 'chart' | 'image' | 'shape'

export interface ObjectRef {
  kind: ObjectKind
  id: string
}

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'

function sheetOf(wb: Workbook, sheetId: string) {
  const s = wb.getSheet(sheetId)
  if (!s) throw new Error(`Unknown sheet ${sheetId}`)
  return s
}

/** All objects of a sheet in back-to-front paint order; groups come right before their members. */
export function sheetObjects(wb: Workbook, sheetId: string): DrawnRef[] {
  const s = wb.getSheet(sheetId)
  return s ? flatten(objectTree(s.props)) : []
}

function nextZ(wb: Workbook, sheetId: string): number {
  return Math.max(-1, ...objectTree(sheetOf(wb, sheetId).props).map((n, i) => n.ref.obj.z ?? i)) + 1
}

/** An object by its id, or by its name when only one has it: ids are given anew when a file opens, names stay. */
export function objectNamed(wb: Workbook, sheetId: string, key: string): DrawnRef | null {
  const hit = findObject(wb, sheetId, key)
  if (hit) return hit
  const named = sheetObjects(wb, sheetId).filter((r) => r.obj.name?.toLowerCase() === key.trim().toLowerCase())
  if (named.length > 1) throw new Error(`${named.length} objects are called ${key}. Use the id.`)
  return named[0] ?? null
}
export function findObject(wb: Workbook, sheetId: string, id: string): DrawnRef | null {
  const p = wb.getSheet(sheetId)?.props
  if (!p) return null
  const chart = p.charts.find((x) => x.id === id)
  if (chart) return { kind: 'chart', obj: chart }
  const image = p.images.find((x) => x.id === id)
  if (image) return { kind: 'image', obj: image }
  const shape = p.shapes?.find((x) => x.id === id)
  return shape ? { kind: 'shape', obj: shape } : null
}

const noRoom = (wb: Workbook, sheetId: string) => { if (sheetOf(wb, sheetId).props.chartSheet) throw new Error('A chart sheet holds one chart and nothing else. Choose a worksheet.') }

/** Without the fields a change took away. */
function given<T extends object>(c: T): T {
  const out = { ...c } as Record<string, unknown>
  for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k]
  return out as T
}

const KEY = { chart: 'charts', image: 'images', shape: 'shapes' } as const
type Edits = Map<string, DrawingObject | null>
/** Put changed objects back (null = delete). Runs inside a transaction. */
function put(wb: Workbook, sheetId: string, edits: Edits): void {
  if (!edits.size) return
  for (const key of ['charts', 'images', 'shapes'] as const) {
    const list = (sheetOf(wb, sheetId).props[key] ?? []) as DrawingObject[]
    if (!list.some((o) => edits.has(o.id) && edits.get(o.id) !== o)) continue
    const next = list.flatMap((o) => { const e = edits.get(o.id); return e === undefined ? [o] : e ? [e] : [] })
    wb.setSheetProp(sheetId, key, (key === 'shapes' && !next.length ? undefined : next) as SheetProps[typeof key])
  }
}
function add(wb: Workbook, sheetId: string, made: readonly DrawnRef[]): void {
  for (const kind of ['chart', 'image', 'shape'] as const) {
    const list = made.filter((m) => m.kind === kind).map((m) => m.obj)
    if (list.length) wb.setSheetProp(sheetId, KEY[kind], [...(sheetOf(wb, sheetId).props[KEY[kind]] ?? []), ...list] as SheetProps[(typeof KEY)[typeof kind]])
  }
}

export function addChart(wb: Workbook, sheetId: string, chart: Omit<ChartDef, 'id'> & { id?: string }, opts?: CmdOpts): string {
  noRoom(wb, sheetId)
  const id = chart.id ?? newId('chart')
  wb.transact(opts?.label ?? 'Insert chart', () => add(wb, sheetId, [{ kind: 'chart', obj: { ...chart, id, z: chart.z ?? nextZ(wb, sheetId) } }]), origin(opts))
  return id
}

/** Insert a chart built from a block of cells (Insert › Chart). */
export function insertChartFromRange(wb: Workbook, sheetId: string, range: RangeAddress, type: ChartType | undefined, anchor: Anchor, layout?: Partial<SeriesLayout>, opts?: CmdOpts): string {
  const def = chartFromRange(wb, sheetOf(wb, sheetId), range, type, layout)
  return addChart(wb, sheetId, { ...def, anchor }, opts)
}

export function updateChart(wb: Workbook, sheetId: string, id: string, patch: Partial<Omit<ChartDef, 'id'>>, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Change chart', () => {
    const s = sheetOf(wb, sheetId)
    if (!s.props.charts.some((c) => c.id === id)) throw new Error('Chart not found')
    wb.setSheetProp(sheetId, 'charts', s.props.charts.map((c) => (c.id === id ? given({ ...c, ...patch, id }) : c)))
  }, origin(opts))
}

const PICTURE = /^data:image\/(png|jpe?g|gif|webp|bmp|svg\+xml);base64,/i
export function addImage(wb: Workbook, sheetId: string, image: Omit<ImageDef, 'id'> & { id?: string }, opts?: CmdOpts): string {
  if (!PICTURE.test(image.src)) throw new Error('Unsupported picture format')
  noRoom(wb, sheetId)
  const id = image.id ?? newId('image')
  wb.transact(opts?.label ?? 'Insert picture', () => add(wb, sheetId, [{ kind: 'image', obj: { ...image, id, z: image.z ?? nextZ(wb, sheetId) } }]), origin(opts))
  return id
}

export function updateImage(wb: Workbook, sheetId: string, id: string, patch: Partial<Omit<ImageDef, 'id'>>, opts?: CmdOpts): void {
  if (patch.src !== undefined && !PICTURE.test(patch.src)) throw new Error('Unsupported picture format')
  wb.transact(opts?.label ?? 'Format picture', () => {
    const s = sheetOf(wb, sheetId)
    if (!s.props.images.some((c) => c.id === id)) throw new Error('Picture not found')
    wb.setSheetProp(sheetId, 'images', s.props.images.map((c) => (c.id === id ? given({ ...c, ...patch, id }) : c)))
  }, origin(opts))
}

// ---------------------------------------------------------------------------
// Shapes
// ---------------------------------------------------------------------------

/** What Excel calls an object nobody named. */
export function defaultLabel(r: DrawnRef): string {
  if (r.kind === 'chart') return 'Chart'
  if (r.kind === 'image') return 'Picture'
  const s = r.obj
  if (s.kind === 'group') return 'Group'
  if (s.kind === 'other') return s.other?.what ?? 'Object'
  if (s.kind === 'slicer') return s.slicer?.level ? 'Timeline' : 'Slicer'
  if (s.kind === 'control') return CONTROL_NAMES[s.control?.type ?? 'button']
  if (s.kind === 'line') return /^(bent|curved)Connector/.test(s.geom?.preset ?? '') ? 'Connector' : 'Straight Connector'
  if (s.textBox) return 'TextBox'
  const p = s.geom?.preset
  if (!p) return 'Freeform'
  return shapeLabel(p)
}
/** "Oval 3": a name no object of the sheet has. */
function freeName(taken: Set<string>, label: string): string {
  let n = 1
  while (taken.has(`${label} ${n}`)) n++
  taken.add(`${label} ${n}`)
  return `${label} ${n}`
}
const namesOf = (wb: Workbook, sheetId: string) => new Set(sheetObjects(wb, sheetId).flatMap((r) => (r.obj.name ? [r.obj.name] : [])))

/** Insert a shape, text box, line or control at `at` (px of the sheet at zoom 1, unturned) or on an anchor. */
export function addShape(wb: Workbook, sheetId: string, shape: Omit<ShapeDef, 'id' | 'anchor'> & { id?: string }, at: Box | ObjectAnchor, opts?: CmdOpts): string {
  noRoom(wb, sheetId)
  const id = shape.id ?? newId('shape')
  wb.transact(opts?.label ?? 'Insert shape', () => {
    const anchor = 'from' in at ? at : anchorFor({ ...shape, anchor: NOWHERE }, at, sheetAxes(sheetOf(wb, sheetId)))
    const def: ShapeDef = given({ ...shape, id, anchor, z: shape.z ?? nextZ(wb, sheetId) })
    def.name ??= freeName(namesOf(wb, sheetId), defaultLabel({ kind: 'shape', obj: def }))
    add(wb, sheetId, [{ kind: 'shape', obj: def }])
    if (def.ends) reroute(wb, sheetId, new Set([id]))
  }, origin(opts))
  return id
}
const NOWHERE: ObjectAnchor = { from: { row: 0, col: 0 }, to: { row: 0, col: 0 } }

export interface ObjectChange {
  id: string
  /** Fields to set; undefined removes one. */
  set?: Partial<Omit<ShapeDef, 'id' | 'anchor' | 'kind' | 'group' | 'inGroup' | 'space'>> | Partial<Omit<ChartDef, 'id' | 'anchor'>> | Partial<Omit<ImageDef, 'id' | 'anchor'>>
  /** New place on the sheet in px at zoom 1: the unturned box, turn and flips. */
  place?: Partial<Place>
  placement?: Placement
}

const turnFields = (p: Place, o: DrawingObject): Record<string, unknown> => {
  if ('series' in o) return {}
  return { rot: p.rot ? Math.round(p.rot * 1000) / 1000 : undefined, flipH: p.flipH || undefined, flipV: p.flipV || undefined }
}

type Drawn = Pick<SheetProps, 'charts' | 'images' | 'shapes'>
/** The objects of a sheet as `edits` leave them. */
export function withEdits(p: Drawn, edits: Edits): Drawn {
  const now = <T extends DrawingObject>(list: readonly T[]): T[] => list.flatMap((o) => { const e = edits.get(o.id); return e === undefined ? [o] : e ? [e as T] : [] })
  return { charts: now(p.charts), images: now(p.images), shapes: p.shapes && now(p.shapes) }
}
const layoutOf = (wb: Workbook, sheetId: string) => { const s = sheetOf(wb, sheetId); return new Layout(s.props, sheetAxes(s)) }

/** Places of the objects of a sheet while a command changes them. */
class Layout {
  readonly edits: Edits = new Map()
  private readonly items: Map<string, Placed>
  constructor(private readonly props: Drawn, readonly axes: Axes) {
    this.items = new Map(placeAll(props, axes).map((p) => [p.ref.obj.id, p]))
  }
  get(id: string): DrawingObject | undefined { const e = this.edits.get(id); return e === null ? undefined : e ?? this.items.get(id)?.ref.obj }
  place(id: string): Place | undefined { return this.items.get(id)?.place }
  all(): Placed[] { return [...this.items.values()] }
  set(id: string, patch: object): void {
    const o = this.get(id)
    if (o) this.edits.set(id, given({ ...o, ...patch }) as DrawingObject)
  }
  /** Give an object a place on the sheet; what is in a group moves inside it. */
  move(id: string, p: Place, placement?: Placement): void {
    const o = this.get(id)
    if (!o) return
    const from = this.place(id)!
    const parent = o.group === undefined ? undefined : this.items.get(o.group)
    if (parent) {
      const { inGroup, rot, flipH, flipV } = boxInGroup(p, parent.place, this.space(o.group!))
      this.set(id, { inGroup: tidyBox(inGroup), ...turnFields({ ...p, rot, flipH, flipV }, o) })
    } else {
      const same = !placement && from.x === p.x && from.y === p.y && from.w === p.w && from.h === p.h && quarter(from.rot) === quarter(p.rot)
      this.set(id, { ...(same ? {} : { anchor: anchorFor({ anchor: o.anchor, rot: p.rot }, p, this.axes, 1, placement) }), ...turnFields(p, o) })
    }
    this.items.get(id)!.place = p
    if ('kind' in o && o.kind === 'group') this.refresh()
  }
  space(group: string): { w: number; h: number } {
    const g = this.get(group) as ShapeDef, p = this.place(group)!
    return g.space ?? { w: p.w, h: p.h }
  }
  /** Members' places follow their groups. */
  private refresh(): void {
    for (const n of placeAll(withEdits(this.props, this.edits), this.axes)) if (n.groups.length) { const it = this.items.get(n.ref.obj.id); if (it) it.place = n.place }
  }
  /** Fit the groups around their members again, from the inside out. */
  refit(groups: Iterable<string>): void {
    const depth = (id: string): number => { const g = this.get(id)?.group; return g === undefined ? 0 : 1 + depth(g) }
    for (const id of [...new Set(groups)].sort((a, b) => depth(b) - depth(a))) {
      const g = this.get(id) as ShapeDef | undefined, at = this.place(id)
      if (!g || !at) continue
      const kids = this.all().filter((x) => this.get(x.ref.obj.id)?.group === id).map((x) => this.get(x.ref.obj.id)!)
      if (!kids.length) continue
      const space = this.space(id), u = unionOf(kids.map((k) => boundsOf({ ...(k.inGroup ?? { x: 0, y: 0, ...space }), rot: 'series' in k ? 0 : k.rot })))
      if (Math.abs(u.x) < 0.01 && Math.abs(u.y) < 0.01 && Math.abs(u.w - space.w) < 0.01 && Math.abs(u.h - space.h) < 0.01) continue
      const sx = space.w ? at.w / space.w : 1, sy = space.h ? at.h / space.h : 1
      const mid = pointAt(at, (u.x + u.w / 2) * sx, (u.y + u.h / 2) * sy), w = u.w * sx, h = u.h * sy
      for (const k of kids) this.set(k.id, { inGroup: tidyBox({ ...(k.inGroup ?? { x: 0, y: 0, ...space }), x: (k.inGroup?.x ?? 0) - u.x, y: (k.inGroup?.y ?? 0) - u.y }) })
      this.set(id, { space: { w: round(u.w), h: round(u.h) } })
      this.move(id, { ...at, x: mid.x - w / 2, y: mid.y - h / 2, w, h })
    }
  }
  /** Anchors of members are those of their outermost group. */
  finish(): Edits {
    for (const x of this.all()) {
      const o = this.get(x.ref.obj.id)
      if (!o || o.group === undefined) continue
      let top: DrawingObject | undefined = o
      while (top?.group !== undefined) top = this.get(top.group)
      if (top && JSON.stringify(top.anchor) !== JSON.stringify(o.anchor)) this.set(o.id, { anchor: top.anchor })
    }
    return this.edits
  }
}
const round = (v: number) => Math.round(v * 1000) / 1000
const tidyBox = (b: Box): Box => ({ x: round(b.x), y: round(b.y), w: round(b.w), h: round(b.h) })

/** Lay the connectors anew that are glued to one of `moved`, or are in it. */
function connectAll(l: Layout, moved: ReadonlySet<string>, still: ReadonlySet<string>): void {
  const groups: string[] = []
  for (const x of l.all()) {
    const s = l.get(x.ref.obj.id) as ShapeDef | undefined
    if (!s || !s.ends || s.kind !== 'line' || still.has(s.id)) continue
    const touched = moved.has(s.id) || [s.ends.start, s.ends.end].some((e) => e && moved.has(e.id))
    if (!touched) continue
    const p = l.place(s.id)!, was = lineEnds(p)
    const end = (e: { id: string; site: number } | undefined, free: RouteEnd): RouteEnd => { const o = e && l.get(e.id); return (o && siteAt(o, l.place(e.id)!, e.site)) || free }
    const r = route(end(s.ends.start, was.start), end(s.ends.end, was.end), s.geom)
    l.move(s.id, r.place)
    l.set(s.id, { geom: r.geom })
    if (s.group !== undefined) groups.push(s.group)
  }
  l.refit(ancestors(l, groups))
}
function ancestors(l: Layout, ids: Iterable<string>): Set<string> {
  const out = new Set<string>()
  for (let id of ids) for (;;) { out.add(id); const up = l.get(id)?.group; if (up === undefined) break; id = up }
  return out
}
function reroute(wb: Workbook, sheetId: string, moved: ReadonlySet<string>): void {
  const l = layoutOf(wb, sheetId)
  connectAll(l, moved, new Set())
  put(wb, sheetId, l.finish())
}
/** `ids` and everything in the groups among them. */
function withMembers(p: Drawn, ids: Iterable<string>): Set<string> {
  const out = new Set(ids)
  const visit = (n: ObjectNode, inside: boolean) => { const on = inside || out.has(n.ref.obj.id); if (on) out.add(n.ref.obj.id); n.kids.forEach((k) => visit(k, on)) }
  objectTree(p).forEach((n) => visit(n, false))
  return out
}

/** What `changes` make of the objects of a sheet (also shown while something is dragged). */
export function planChanges(props: Drawn, axes: Axes, changes: readonly ObjectChange[]): Edits {
  const l = new Layout(props, axes), moved = new Set<string>(), before = new Map(l.all().map((x) => [x.ref.obj.id, x.place]))
  for (const c of changes) {
    const o = l.get(c.id)
    if (!o) throw new Error('That object does not exist any more.')
    if (c.set) l.set(c.id, c.set)
    const p = before.get(c.id)!
    const to: Place = { ...p, ...c.place }
    to.w = Math.max(0, to.w); to.h = Math.max(0, to.h); to.rot = ((to.rot % 360) + 360) % 360
    if (c.place || c.placement) l.move(c.id, to, c.placement)
    if (c.place || (c.set && ('geom' in c.set || 'ends' in c.set))) moved.add(c.id)
  }
  const all = withMembers(props, moved)
  // A connector dragged away on its own lets go of its shapes; one that moved with them stays as it is.
  const still = new Set<string>()
  for (const c of changes) {
    const s = l.get(c.id) as ShapeDef
    if (!c.place || s.kind !== 'line' || !s.ends || (c.set && 'ends' in c.set)) continue
    const rest = (['start', 'end'] as const).filter((k) => s.ends![k] && all.has(s.ends![k]!.id))
    if (rest.length === Object.keys(s.ends).length) still.add(c.id)
    else l.set(c.id, { ends: rest.length ? Object.fromEntries(rest.map((k) => [k, s.ends![k]])) : undefined })
  }
  l.refit(ancestors(l, changes.flatMap((c) => { const g = l.get(c.id)?.group; return c.place && g !== undefined ? [g] : [] })))
  connectAll(l, all, still)
  return l.finish()
}
/** Change objects of any kind: their fields, their place, how they follow the cells. Connectors follow. */
export function updateObjects(wb: Workbook, sheetId: string, changes: readonly ObjectChange[], opts?: CmdOpts): void {
  if (!changes.length) return
  wb.transact(opts?.label ?? 'Format object', () => {
    const s = sheetOf(wb, sheetId)
    put(wb, sheetId, planChanges(s.props, sheetAxes(s), changes))
  }, origin(opts))
}

/** Move / resize objects (one undo step for all); they follow the cells as before. */
export function setObjectAnchors(wb: Workbook, sheetId: string, anchors: Map<string, Anchor>, opts?: CmdOpts): void {
  if (!anchors.size) return
  const axes = sheetAxes(sheetOf(wb, sheetId)), changes: ObjectChange[] = [], plain: Edits = new Map()
  for (const [id, anchor] of anchors) {
    const o = findObject(wb, sheetId, id)?.obj
    if (!o) continue
    if (o.group === undefined && !quarter((o as ShapeDef).rot)) plain.set(id, { ...o, anchor: anchor.ext ? anchor : withPlacement(anchor, placementOf(o.anchor), anchorRect(anchor, axes.cols, axes.rows, 1)) })
    else changes.push({ id, place: anchorRect(anchor, axes.cols, axes.rows, 1) })
  }
  wb.transact(opts?.label ?? 'Move object', () => {
    put(wb, sheetId, plain)
    if (plain.size) reroute(wb, sheetId, withMembers(sheetOf(wb, sheetId).props, plain.keys()))
    updateObjects(wb, sheetId, changes)
  }, origin(opts))
}

/** Objects of a file that only Excel can make: they stay. */
const UNDELETABLE = new Set(['Slicer', 'Timeline', 'Object', 'ActiveX control'])
export const canDelete = (r: DrawnRef): boolean => !(r.kind === 'shape' && r.obj.kind === 'other' && UNDELETABLE.has(r.obj.other?.what ?? 'Object'))
/** Can be copied: anything the app could write anew. */
export const canCopy = (r: DrawnRef): boolean => !(r.kind === 'shape' && r.obj.kind === 'other')

export function deleteObjects(wb: Workbook, sheetId: string, ids: string[], opts?: CmdOpts): void {
  const sheet = sheetOf(wb, sheetId)
  if (sheet.props.chartSheet) throw new Error('The chart is the sheet. Delete the sheet to remove it.')
  const set = withMembers(sheet.props, ids), objs = sheetObjects(wb, sheetId).filter((r) => set.has(r.obj.id))
  if (!objs.length) return
  const kept = objs.find((r) => !canDelete(r))
  if (kept) throw new Error(`${kept.obj.name ?? 'This object'} belongs to a part of the file this app does not edit. It can be hidden instead.`)
  wb.transact(opts?.label ?? 'Delete', () => {
    const l = layoutOf(wb, sheetId)
    const groups = ancestors(l, objs.flatMap((r) => (r.obj.group !== undefined && !set.has(r.obj.group) ? [r.obj.group] : [])))
    for (const id of set) l.edits.set(id, null)
    // Nothing to be glued to any more.
    for (const x of l.all()) {
      const s = l.get(x.ref.obj.id) as ShapeDef | undefined, e = s?.ends
      if (!e || !(set.has(e.start?.id ?? '') || set.has(e.end?.id ?? ''))) continue
      const left = { ...(e.start && !set.has(e.start.id) ? { start: e.start } : {}), ...(e.end && !set.has(e.end.id) ? { end: e.end } : {}) }
      l.set(s!.id, { ends: left.start || left.end ? left : undefined })
    }
    l.refit(groups)
    // A group of one is no group.
    for (const id of groups) {
      const kids = l.all().filter((x) => l.get(x.ref.obj.id)?.group === id), g = l.get(id)
      if (!g || kids.length > 1) continue
      for (const k of kids) leave(l, k.ref.obj.id, g)
      l.edits.set(id, null)
    }
    put(wb, sheetId, l.finish())
  }, origin(opts))
}
/** A member leaves group `g`, staying where it is. */
function leave(l: Layout, id: string, g: DrawingObject): void {
  const p = l.place(id)!
  l.set(id, { group: g.group, inGroup: undefined, anchor: g.anchor, z: g.z })
  l.move(id, { ...p }, g.group === undefined ? placementOf(g.anchor) : undefined)
}

/** The cells under the objects moved: `shift` gives the new anchor, null when the object went with them. */
export function shiftObjects(wb: Workbook, sheetId: string, shift: (o: DrawingObject) => ObjectAnchor | null): void {
  const p = sheetOf(wb, sheetId).props
  if (!p.charts.length && !p.images.length && !p.shapes?.length) return
  const edits: Edits = new Map(), gone = new Set<string>()
  for (const n of objectTree(p)) {
    const o = n.ref.obj, anchor = shift(o)
    if (anchor === o.anchor) continue
    if (!anchor && canDelete(n.ref)) { for (const r of flatten([n])) { gone.add(r.obj.id); edits.set(r.obj.id, null) } } else if (anchor) for (const r of flatten([n])) edits.set(r.obj.id, { ...r.obj, anchor })
  }
  if (gone.size) for (const s of p.shapes ?? []) {
    const e = s.ends, on = (x?: { id: string }) => !!x && gone.has(x.id)
    if (!e || gone.has(s.id) || !(on(e.start) || on(e.end))) continue
    const left = { ...(e.start && !on(e.start) ? { start: e.start } : {}), ...(e.end && !on(e.end) ? { end: e.end } : {}) }
    edits.set(s.id, given({ ...(edits.get(s.id) ?? s), ends: left.start || left.end ? left : undefined }) as ShapeDef)
  }
  put(wb, sheetId, edits)
}

// ---------------------------------------------------------------------------
// Groups
// ---------------------------------------------------------------------------

const siblings = (nodes: ObjectNode[], id: string): ObjectNode[] | null => {
  if (nodes.some((n) => n.ref.obj.id === id)) return nodes
  for (const n of nodes) { const s = siblings(n.kids, id); if (s) return s }
  return null
}
/** Why these objects cannot be made a group; null when they can. */
export function cannotGroup(wb: Workbook, sheetId: string, ids: readonly string[]): string | null {
  const objs = ids.map((id) => findObject(wb, sheetId, id))
  if (ids.length < 2 || objs.some((o) => !o)) return 'Select two or more objects to group.'
  if (new Set(objs.map((o) => o!.obj.group)).size > 1) return 'Only objects of the same group can be grouped.'
  if (objs.some((o) => o!.kind === 'shape' && (o!.obj as ShapeDef).kind === 'other')) return 'This object cannot be part of a group.'
  if (objs.some((o) => o!.kind === 'shape' && (o!.obj as ShapeDef).kind === 'control')) return 'Form controls cannot be part of a group here.'
  return null
}

export function groupObjects(wb: Workbook, sheetId: string, ids: readonly string[], groupId: string = newId('shape'), opts?: CmdOpts): string {
  const why = cannotGroup(wb, sheetId, ids)
  if (why) throw new Error(why)
  wb.transact(opts?.label ?? 'Group', () => {
    const l = layoutOf(wb, sheetId), list = siblings(objectTree(sheetOf(wb, sheetId).props), ids[0])!.map((n) => n.ref.obj), set = new Set(ids)
    const box = unionOf(ids.map((id) => boundsOf(l.place(id)!))), first = l.get(ids[0])!
    const kinds = new Set(ids.map((id) => placementOf(l.get(id)!.anchor))), at: Place = { ...box, rot: 0, flipH: false, flipV: false }
    const placement = kinds.size === 1 ? [...kinds][0] : 'moveAndSize'
    const parent = first.group === undefined ? undefined : l.get(first.group) as ShapeDef
    const inside = parent && boxInGroup(at, l.place(parent.id)!, l.space(parent.id))
    const group: ShapeDef = given({
      id: groupId, kind: 'group' as const, name: freeName(namesOf(wb, sheetId), 'Group'), space: { w: round(box.w), h: round(box.h) },
      anchor: parent ? parent.anchor : anchorFor({ anchor: NOWHERE }, box, l.axes, 1, placement),
      ...(inside ? { group: parent.id, inGroup: tidyBox(inside.inGroup), rot: inside.rot || undefined, flipH: inside.flipH || undefined, flipV: inside.flipV || undefined } : {})
    })
    // The group takes the place of its front member.
    let k = 0
    const members = list.filter((o) => set.has(o.id)), front = members[members.length - 1].id
    for (const o of list) {
      if (o.id === front) group.z = k++
      if (!set.has(o.id) && o.z !== k) l.set(o.id, { z: k })
      if (!set.has(o.id)) k++
    }
    members.forEach((o, i) => {
      const { inGroup, rot, flipH, flipV } = boxInGroup(l.place(o.id)!, at, group.space!)
      l.set(o.id, { group: groupId, inGroup: tidyBox(inGroup), z: i, anchor: group.anchor, ...turnFields({ ...at, rot, flipH, flipV }, o) })
    })
    const edits = l.edits
    put(wb, sheetId, edits)
    add(wb, sheetId, [{ kind: 'shape', obj: group }])
  }, origin(opts))
  return groupId
}

/** Dissolve groups; what was in them stays where it is. Returns the ids of the members. */
export function ungroupObjects(wb: Workbook, sheetId: string, ids: readonly string[], opts?: CmdOpts): string[] {
  const groups = ids.filter((id) => { const o = findObject(wb, sheetId, id); return o?.kind === 'shape' && o.obj.kind === 'group' })
  if (!groups.length) throw new Error('Select a group first.')
  const members: string[] = []
  wb.transact(opts?.label ?? 'Ungroup', () => {
    for (const id of groups) {
      const l = layoutOf(wb, sheetId), tree = objectTree(sheetOf(wb, sheetId).props), list = siblings(tree, id)!, node = list.find((n) => n.ref.obj.id === id)!, g = node.ref.obj
      for (const k of node.kids) leave(l, k.ref.obj.id, g)
      list.flatMap((n) => (n === node ? n.kids : [n])).forEach((n, z) => { if (l.get(n.ref.obj.id)!.z !== z) l.set(n.ref.obj.id, { z }) })
      members.push(...node.kids.map((n) => n.ref.obj.id))
      l.edits.set(id, null)
      put(wb, sheetId, l.finish())
    }
  }, origin(opts))
  return members
}

// ---------------------------------------------------------------------------
// Order, alignment, copies
// ---------------------------------------------------------------------------

export type ZOrderAction = 'front' | 'back' | 'forward' | 'backward'

/** Bring to front / send to back, among the objects of the sheet or of a group. */
export function reorderObjects(wb: Workbook, sheetId: string, ids: readonly string[], action: ZOrderAction, opts?: CmdOpts): void {
  const tree = objectTree(sheetOf(wb, sheetId).props), z = new Map<string, number>()
  const lists = new Set(ids.flatMap((id) => { const l = siblings(tree, id); return l ? [l] : [] }))
  let changed = false
  for (const list of lists) {
    const order = list.map((n) => n.ref.obj.id), set = new Set(ids), mine = order.filter((x) => set.has(x)), rest = order.filter((x) => !set.has(x))
    let next: string[]
    if (action === 'front') next = [...rest, ...mine]
    else if (action === 'back') next = [...mine, ...rest]
    else {
      next = [...order]
      const step = action === 'forward' ? -1 : 1
      for (let i = action === 'forward' ? next.length - 1 : 0; i >= 0 && i < next.length; i += step) {
        const j = i - step
        if (set.has(next[i]) && j >= 0 && j < next.length && !set.has(next[j])) [next[i], next[j]] = [next[j], next[i]]
      }
    }
    if (next.some((x, i) => x !== order[i])) changed = true
    next.forEach((x, i) => z.set(x, i))
  }
  if (!changed) return
  wb.transact(opts?.label ?? (action === 'front' ? 'Bring to front' : action === 'back' ? 'Send to back' : action === 'forward' ? 'Bring forward' : 'Send backward'), () => setOrder(wb, sheetId, z), origin(opts))
}
export const reorderObject = (wb: Workbook, sheetId: string, id: string, action: ZOrderAction, opts?: CmdOpts): void => reorderObjects(wb, sheetId, [id], action, opts)
function setOrder(wb: Workbook, sheetId: string, z: ReadonlyMap<string, number>): void {
  const edits: Edits = new Map()
  for (const { obj } of sheetObjects(wb, sheetId)) if (z.has(obj.id) && obj.z !== z.get(obj.id)) edits.set(obj.id, { ...obj, z: z.get(obj.id) })
  put(wb, sheetId, edits)
}
/** Selection pane: put an object right in front of (or behind) another one of the same group. */
export function moveInOrder(wb: Workbook, sheetId: string, id: string, target: string, where: 'front' | 'behind', opts?: CmdOpts): void {
  const list = siblings(objectTree(sheetOf(wb, sheetId).props), id)
  if (!list?.some((n) => n.ref.obj.id === target) || id === target) return
  const order = list.map((n) => n.ref.obj.id).filter((x) => x !== id)
  order.splice(order.indexOf(target) + (where === 'front' ? 1 : 0), 0, id)
  wb.transact(opts?.label ?? 'Change order', () => setOrder(wb, sheetId, new Map(order.map((x, i) => [x, i]))), origin(opts))
}

export type AlignAction = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom' | 'distributeH' | 'distributeV'
const ALIGN_LABEL: Record<AlignAction, string> = { left: 'Align left', center: 'Align center', right: 'Align right', top: 'Align top', middle: 'Align middle', bottom: 'Align bottom', distributeH: 'Distribute horizontally', distributeV: 'Distribute vertically' }
/** Line objects up with each other, or space them evenly. */
export function alignObjects(wb: Workbook, sheetId: string, ids: readonly string[], action: AlignAction, opts?: CmdOpts): void {
  const places = placeAll(sheetOf(wb, sheetId).props, sheetAxes(sheetOf(wb, sheetId))).filter((p) => ids.includes(p.ref.obj.id))
  const items = places.map((p) => ({ p, b: boundsOf(p.place) }))
  if (items.length < 2) return
  const u = unionOf(items.map((i) => i.b)), changes: ObjectChange[] = []
  const shift = (i: (typeof items)[number], dx: number, dy: number) => { if (Math.abs(dx) > 0.01 || Math.abs(dy) > 0.01) changes.push({ id: i.p.ref.obj.id, place: { x: i.p.place.x + dx, y: i.p.place.y + dy } }) }
  if (action === 'distributeH' || action === 'distributeV') {
    if (items.length < 3) return
    const at = action === 'distributeH' ? 'x' as const : 'y' as const, size = action === 'distributeH' ? 'w' as const : 'h' as const
    items.sort((a, b) => a.b[at] + a.b[size] / 2 - b.b[at] - b.b[size] / 2)
    const gap = (u[size] - items.reduce((n, i) => n + i.b[size], 0)) / (items.length - 1)
    let pos = u[at]
    for (const i of items) { const d = pos - i.b[at]; shift(i, at === 'x' ? d : 0, at === 'y' ? d : 0); pos += i.b[size] + gap }
  } else for (const i of items) {
    if (action === 'left') shift(i, u.x - i.b.x, 0)
    else if (action === 'right') shift(i, u.x + u.w - i.b.x - i.b.w, 0)
    else if (action === 'center') shift(i, u.x + u.w / 2 - i.b.x - i.b.w / 2, 0)
    else if (action === 'top') shift(i, 0, u.y - i.b.y)
    else if (action === 'bottom') shift(i, 0, u.y + u.h - i.b.y - i.b.h)
    else shift(i, 0, u.y + u.h / 2 - i.b.y - i.b.h / 2)
  }
  updateObjects(wb, sheetId, changes, { label: ALIGN_LABEL[action], ...opts })
}

/** Objects taken from a sheet, with their places, ready to be pasted on any sheet. */
export interface CopiedObjects { sheetId: string; sheet: string; items: { ref: DrawnRef; place: Place }[]; /** What the slicers among them filter. */ slicers?: SlicerCache[] }
export function copyObjects(wb: Workbook, sheetId: string, ids: readonly string[]): CopiedObjects {
  const s = sheetOf(wb, sheetId), set = withMembers(s.props, ids)
  const items = placeAll(s.props, sheetAxes(s)).filter((p) => set.has(p.ref.obj.id))
  const no = items.find((p) => !canCopy(p.ref))
  if (no) throw new Error(`${no.ref.obj.name ?? 'This object'} can only be copied in Excel.`)
  const used = new Set(items.flatMap((p) => (p.ref.kind === 'shape' && p.ref.obj.slicer ? [p.ref.obj.slicer.cache] : []))), slicers = (wb.props.slicers ?? []).filter((c) => used.has(c.id))
  return { sheetId, sheet: s.name, items: items.map((p) => ({ ref: p.ref, place: p.place })), ...(slicers.length ? { slicers } : {}) }
}
/** Paste copied objects `by` px away from where they were, or with their top-left corner `at`. New ids start with `seed`. Returns the ids of the outermost ones. */
export function pasteObjects(wb: Workbook, sheetId: string, copied: CopiedObjects, to: { by: { x: number; y: number } } | { at: { x: number; y: number } }, seed: string, opts?: CmdOpts): string[] {
  noRoom(wb, sheetId)
  if (!copied.items.length) return []
  const ids = new Map(copied.items.map((c, i) => [c.ref.obj.id, copied.items.length === 1 ? seed : `${seed}-${i}`]))
  const top = copied.items.filter((c) => c.ref.obj.group === undefined || !ids.has(c.ref.obj.group)), all = unionOf(top.map((c) => boundsOf(c.place)))
  const by = 'by' in to ? to.by : { x: to.at.x - all.x, y: to.at.y - all.y }
  // Not beyond the edges of the sheet.
  const dx = Math.max(by.x, -all.x), dy = Math.max(by.y, -all.y)
  wb.transact(opts?.label ?? 'Paste', () => {
    for (const { ref } of copied.items) if (ref.kind === 'shape' && ref.obj.slicer && !reviveSlicerCache(wb, copied.slicers?.find((c) => c.id === ref.obj.slicer!.cache))) throw new Error('What this slicer filtered is not there any more.')
    const axes = sheetAxes(sheetOf(wb, sheetId)), names = namesOf(wb, sheetId), views = viewNames(wb), away = sheetId !== copied.sheetId
    let z = nextZ(wb, sheetId)
    const made = copied.items.map(({ ref, place }): DrawnRef => {
      let o = structuredClone(ref.obj) as DrawingObject
      const isTop = top.some((t) => t.ref === ref)
      if (away) o = mapObjectRefs(o, (f) => qualifyRef(f, copied.sheet))
      const auto = o.name && /^(.*\D) \d+$/.exec(o.name)
      const name = auto ? freeName(names, auto[1]) : o.name ?? (ref.kind === 'shape' ? freeName(names, defaultLabel(ref)) : undefined)
      const next = { ...o, id: ids.get(o.id)!, ...(name ? { name } : {}) } as DrawingObject & ShapeDef
      if (next.slicer) { next.name = freeViewName(views, (o.name ?? 'Slicer').replace(/ \d+$/, '')); delete next.slicer.name }
      if (ref.kind === 'shape' && !away) next.copyOf = ref.obj.copyOf ?? ref.obj.id
      else delete (next as Partial<ShapeDef>).copyOf
      if (isTop) {
        delete next.group; delete next.inGroup
        next.z = z++
        const at = { ...place, x: place.x + dx, y: place.y + dy }
        if (ref.kind !== 'chart') Object.assign(next, turnFields(at, next))
        next.anchor = anchorFor({ anchor: ref.obj.anchor, rot: at.rot }, at, axes)
      } else next.group = ids.get(next.group!)
      if (next.ends) {
        const e = next.ends, on = (x?: { id: string; site: number }) => (x && ids.has(x.id) ? { ...x, id: ids.get(x.id)! } : undefined), start = on(e.start), end = on(e.end)
        next.ends = start || end ? { ...(start ? { start } : {}), ...(end ? { end } : {}) } : undefined
      }
      return { kind: ref.kind, obj: given(next) } as DrawnRef
    })
    add(wb, sheetId, made)
    const l = layoutOf(wb, sheetId)
    put(wb, sheetId, l.finish())
  }, origin(opts))
  return top.map((t) => ids.get(t.ref.obj.id)!)
}
/** Duplicate objects beside the originals. Returns the new ids. */
export function duplicateObjects(wb: Workbook, sheetId: string, ids: readonly string[], by: { x: number; y: number }, seed: string = newId('object'), opts?: CmdOpts): string[] {
  return pasteObjects(wb, sheetId, copyObjects(wb, sheetId, ids), { by }, seed, { label: 'Duplicate', ...opts })
}

/** Duplicate an object at `anchor`. Returns the new id. */
export function duplicateObject(wb: Workbook, sheetId: string, id: string, anchor: Anchor, opts?: CmdOpts): string | null {
  const found = findObject(wb, sheetId, id)
  if (!found) return null
  const axes = sheetAxes(sheetOf(wb, sheetId)), at = anchorRect(anchor, axes.cols, axes.rows, 1)
  return wb.transact(opts?.label ?? (found.kind === 'chart' ? 'Duplicate chart' : found.kind === 'image' ? 'Duplicate picture' : 'Duplicate'), () => {
    const [made] = duplicateObjects(wb, sheetId, [id], { x: 0, y: 0 }, newId(found.kind))
    setObjectAnchors(wb, sheetId, new Map([[made, rectToAnchor(at, axes.cols, axes.rows, 1)]]))
    return made
  }, origin(opts))
}

// ---------------------------------------------------------------------------
// Form controls
// ---------------------------------------------------------------------------

/** Change what a control does. A new cell for an option button is that of its whole group; a new value goes to the cell. */
export function setControl(wb: Workbook, sheetId: string, id: string, patch: Partial<ControlDef>, opts?: CmdOpts): void {
  const sheet = sheetOf(wb, sheetId), s = sheet.props.shapes?.find((x) => x.id === id)
  if (!s?.control) return
  const live = liveData(wb, sheet), before = controlState(s, live), group = live.options[id]?.group, { cell, ...own } = patch, linked = 'cell' in patch
  for (const ref of [cell, patch.range]) if (ref && !parseSheetRange(ref)) throw new Error(`“${ref}” is not a reference to cells`)
  wb.transact(opts?.label ?? 'Format control', () => {
    const edits: Edits = new Map([[id, { ...s, control: given({ ...s.control!, ...own, ...(linked ? { cell } : {}) }) }]])
    if (s.control!.type === 'optionButton') for (const o of sheet.props.shapes ?? []) if (o.id !== id && o.control && live.options[o.id]?.group === group) {
      const next = given({ ...o.control, ...(linked ? { cell } : {}), ...(patch.checked === true ? { checked: undefined } : {}) })
      if (JSON.stringify(next) !== JSON.stringify(o.control)) edits.set(o.id, { ...o, control: next })
    }
    put(wb, sheetId, edits)
    const now = liveData(wb, sheetOf(wb, sheetId)), at = linkedCell({ id, control: (edits.get(id) as ShapeDef).control }, now), value = patch.checked !== undefined ? patch.checked : patch.value ?? patch.selected
    const old = s.control!.type === 'checkBox' || s.control!.type === 'optionButton' ? before.checked : before.value ?? before.selected
    if (at && value !== undefined && (value !== old || (linked && cell !== linkedCell(s, live)))) writeLinked(wb, sheet, at, value === 'mixed' ? '#N/A' : s.control!.type === 'optionButton' ? (value ? now.options[id]?.index ?? 1 : 0) : value)
  }, origin(opts))
}
function writeLinked(wb: Workbook, sheet: ReturnType<typeof sheetOf>, cell: string, v: unknown): void {
  const at = parseSheetRange(cell), on = at && (at.sheet ? wb.getSheetByName(at.sheet) : sheet)
  if (at && on) setCellInput(wb, on.id, at.range.start.row, at.range.start.col, typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v))
}

/** Use a form control: write its linked cell, as Excel does, and keep what it shows. On a protected sheet the cell decides whether that is allowed, not the control. */
export function operateControl(wb: Workbook, sheetId: string, id: string, act: ControlAct, opts?: CmdOpts): void {
  const sheet = sheetOf(wb, sheetId), s = sheet.props.shapes?.find((x) => x.id === id)
  if (!s?.control) return
  const live = liveData(wb, sheet), used = useControl(s, live, act)
  if (!used) return
  wb.transact(opts?.label ?? 'Use control', () => {
    const edits: Edits = new Map([[id, { ...s, control: given({ ...s.control!, ...used.set }) }]])
    // One option of a group is chosen.
    const mine = live.options[id]?.group
    if (s.control!.type === 'optionButton') for (const o of sheet.props.shapes ?? []) if (o.id !== id && o.control?.checked && live.options[o.id]?.group === mine) edits.set(o.id, { ...o, control: { ...o.control, checked: false } })
    if (JSON.stringify(s.control) !== JSON.stringify((edits.get(id) as ShapeDef).control) || edits.size > 1) { if (wb.props.final) put(wb, sheetId, edits); else wb.unguarded(() => put(wb, sheetId, edits)) }
    const cell = linkedCell(s, live)
    if (used.cell !== undefined && cell) writeLinked(wb, sheet, cell, used.cell)
  }, origin(opts))
}

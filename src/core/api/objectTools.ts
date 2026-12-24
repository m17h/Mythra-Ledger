/** Claude's tools for drawing objects, checkboxes in cells and comments: thin wrappers over the commands the ribbon uses. */
import * as cmd from '../commands'
import * as objects from '../commands/objects'
import { commentsOf, isThread, newGuid } from '../comments'
import { cellKey, formatAddress, formatRange, parseSheetRange, quoteSheetName, rangeContains, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'

import type { Workbook } from '../model/workbook'
import type { Comment } from '../model/types'
import { controlState, linkedCell, newControl } from '../shapes/controls'
import { sitesOf, siteAt } from '../shapes/connect'
import { liveData } from '../shapes/live'
import { DEFAULT_SIZE, newShape, newWordArt, WORDART, type NewShape } from '../shapes/make'
import { placeAll, placementOf, sheetAxes, type Axes, type ObjectRef, type Place, type Placed } from '../shapes/place'
import { plainText, setLook, setParas, withText, type LookPatch } from '../shapes/text'
import type { Box, ControlDef, ControlType, ShapeDef, ShapeFill, ShapeLine, ShapeText } from '../shapes/types'
import { actionMacro, runsAction } from '../actions/button'
import { need, sheetFor, target, type ToolContext, type ToolResult } from './index'
import { isLinePreset, SHAPE_HELP, shapeData, type objectRegistry, type ShapeData } from './objectSchemas'
import { targetGiven } from './slicerSchemas'
import { addSlicer, changeSlicer, slicerBrief } from './slicerTools'

const opts = { origin: 'claude' as const }
type Args<K extends keyof typeof objectRegistry> = ReturnType<(typeof objectRegistry)[K]['schema']['parse']>
type Json = Record<string, unknown>
const isObject = (v: unknown): v is Json => !!v && typeof v === 'object' && !Array.isArray(v)
/** null stands for "take it away". */
const orNone = <T>(v: T | null): T | undefined => v ?? undefined
const given = (o: Json): Json => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined))

// ---------------------------------------------------------------------------
// Drawing objects
// ---------------------------------------------------------------------------

const kindOf = (r: ObjectRef): string => (r.kind !== 'shape' ? (r.kind === 'image' ? 'picture' : 'chart') : r.obj.kind === 'control' ? `control ${r.obj.control!.type}` : r.obj.kind === 'other' ? `${r.obj.other?.what ?? 'Object'} (shown only)` : r.obj.textBox ? 'textBox' : r.obj.kind)
const px = (v: number) => Math.round(v * 10) / 10

function brief(wb: Workbook, p: Placed, s: Sheet, axes: Axes, live: ReturnType<typeof liveData>, whole = false): Json {
  const { obj } = p.ref, shape = p.ref.kind === 'shape' ? p.ref.obj : undefined, { x, y, w, h, rot } = p.place
  const cell = (cx: number, cy: number) => formatAddress({ row: axes.rows.indexAt(Math.max(0, cy)), col: axes.cols.indexAt(Math.max(0, cx)) })
  const text = shape?.textLink ? live.texts[shape.textLink] : plainText(shape?.text)
  return given({
    id: obj.id, name: obj.name, kind: kindOf(p.ref), preset: shape?.geom?.preset, text: text ? (text.length > 500 ? text.slice(0, 500) + '… [truncated]' : text) : undefined, textLink: shape?.textLink,
    range: `${cell(x, y)}:${cell(Math.max(x, x + w - 1), Math.max(y, y + h - 1))}`, width: px(w), height: px(h), rotation: rot || undefined, group: obj.group, hidden: obj.hidden || undefined, alt: obj.alt, link: obj.link?.target,
    ends: shape?.ends, source: p.ref.kind === 'image' ? p.ref.obj.source : undefined,
    control: shape?.control && given({ cell: linkedCell(shape, live), range: shape.control.range, ...controlState(shape, live) }), slicer: shape?.slicer && slicerBrief(wb, shape, whole),
    ...(obj.macro ? { runs: wb.props.actions?.find((x) => runsAction(obj.macro, x.id))?.name ?? `macro ${obj.macro}` } : {})
  })
}
/** Data URLs say nothing to a reader. */
const withoutPictures = (v: unknown): unknown => (typeof v === 'string' ? (v.startsWith('data:') ? `(picture, ${v.length} characters)` : v) : Array.isArray(v) ? v.map(withoutPictures) : isObject(v) ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, withoutPictures(x)])) : v)

const FIELDS = {
  all: ['name', 'alt', 'altTitle', 'hidden', 'locked', 'print', 'placement', 'runs'], turned: ['link', 'rotation', 'flipH', 'flipV'],
  shape: ['adjust', 'fill', 'line', 'shadow', 'glow', 'softEdge', 'reflection', 'text', 'textLink'], line: ['adjust', 'line', 'shadow', 'glow', 'softEdge', 'reflection'], image: ['line', 'shadow', 'glow', 'softEdge', 'reflection'], control: ['control', 'text'], slicer: ['slicer']
}
const CAPTIONED = new Set<ControlType>(['checkBox', 'optionButton', 'groupBox', 'label', 'button'])
const CONTROL_FIELDS: Record<ControlType, readonly string[]> = {
  checkBox: ['cell', 'checked'], optionButton: ['cell', 'checked'], groupBox: [], label: [], button: [], listBox: ['cell', 'range', 'selected', 'selection', 'multi'], comboBox: ['cell', 'range', 'selected', 'lines'],
  scrollBar: ['cell', 'value', 'min', 'max', 'step', 'page'], spinner: ['cell', 'value', 'min', 'max', 'step']
}
function mayHave(r: ObjectRef): Set<string> {
  const k = r.kind === 'shape' ? r.obj.kind : r.kind
  return new Set([...FIELDS.all, ...(['shape', 'line', 'group', 'image'].includes(k) ? FIELDS.turned : []), ...(FIELDS[k as keyof typeof FIELDS] ?? [])])
}

/** A reference as objects store it; cells of the sheet the object is on need no name unless `named`. */
function refIn(ctx: ToolContext, ref: string, s: Sheet, one: boolean, named = false): string {
  const t = ref.trim().replace(/^=/, ''), { s: on, r } = target(ctx, t, parseSheetRange(t)?.sheet ? undefined : s.name)
  if (one && (r.start.row !== r.end.row || r.start.col !== r.end.col)) throw new Error(`${ref} should be one cell.`)
  const cell = (a: RangeAddress['start']) => formatAddress(a, true, true), at = one ? cell(r.start) : `${cell(r.start)}:${cell(r.end)}`
  return named || on.id !== s.id ? `${quoteSheetName(on.name)}!${at}` : at
}

function textFrom(was: ShapeText | undefined, d: NonNullable<ShapeData['text']>): ShapeText {
  if (typeof d === 'string') return withText(was, d)
  if (d.text !== undefined && d.paras) throw new Error('Give text.text or text.paras, not both.')
  const { text, paras, align, vertical, insets, wrap, form, ...rest } = d
  let t: ShapeText = text !== undefined ? withText(was, text) : paras ? { ...was, paras: paras.map(({ runs, ...p }) => ({ ...p, runs: runs.flatMap((r) => r.text.split('\n').flatMap((x, i) => [...(i ? [{ ...r, text: '\n' }] : []), ...(x ? [{ ...r, text: x }] : [])])) })) } : was ?? { paras: [{ runs: [] }] }
  const look = Object.fromEntries(Object.entries(rest).map(([k, v]) => [k, v === null || v === false ? undefined : v])) as LookPatch
  // What the text says as a whole goes under the runs that were given one by one.
  if (Object.keys(look).length) t = paras ? { ...t, look: given({ ...t.look, ...look }) } : setLook(t, look)
  if (align) t = setParas(t, { align: align === 'left' ? undefined : align })
  const out: Json = { ...t, ...(vertical ? { anchor: vertical === 'top' ? undefined : vertical } : {}), ...(insets !== undefined ? { insets: orNone(insets) } : {}), ...(wrap !== undefined ? { wrap: wrap ? undefined : false } : {}), ...(form !== undefined ? { warp: form ? { preset: form } : undefined } : {}) }
  return given(out) as unknown as ShapeText
}
/** Line of an object after a patch; null takes it away. */
function lineFrom(was: ShapeLine | undefined, d: ShapeData['line']): ShapeLine | undefined {
  if (!d || d.none) return undefined
  return given({ ...was, ...Object.fromEntries(Object.entries(d).map(([k, v]) => [k, orNone(v as unknown)])), none: undefined }) as ShapeLine
}

/** `data` as fields of the object and changes of its place. The control's own part is for `setControl`. */
function changes(ctx: ToolContext, s: Sheet, r: ObjectRef, d: ShapeData): { set: Json; turn: Partial<Place> } {
  const may = mayHave(r), bad = Object.keys(d).find((k) => !may.has(k))
  if (bad) throw new Error(`data.${bad} does not apply to this object (${kindOf(r)}).`)
  const o = r.obj as ShapeDef, set: Json = {}, turn: Partial<Place> = {}
  for (const k of ['alt', 'altTitle'] as const) if (d[k] !== undefined) set[k] = orNone(d[k])
  if (d.name !== undefined) set.name = d.name
  if (d.hidden !== undefined) set.hidden = d.hidden || undefined
  if (d.locked !== undefined) set.locked = d.locked ? undefined : false
  if (d.print !== undefined) set.noPrint = d.print ? undefined : true
  if (d.link !== undefined) {
    if (d.link && !/^(https?:|mailto:|#)/i.test(d.link.target)) throw new Error('Only http(s), mailto or internal links (#Sheet!A1) are supported.')
    set.link = orNone(d.link)
  }
  if (d.runs !== undefined) {
    const action = d.runs === null ? undefined : ctx.wb.props.actions?.find((x) => x.name.toLowerCase() === d.runs!.toLowerCase())
    if (d.runs !== null && !action) throw new Error(`This workbook has no saved action called ${d.runs}.`)
    set.macro = action && actionMacro(action.id)
  }
  if (d.fill !== undefined) set.fill = d.fill && !d.fill.none ? ({ ...(d.fill.color || d.fill.gradient ? {} : o.fill), ...d.fill } as ShapeFill) : undefined
  if (d.line !== undefined) set.line = lineFrom(o.line, d.line)
  for (const k of ['shadow', 'glow', 'softEdge', 'reflection'] as const) if (d[k] !== undefined) set[k] = orNone(d[k])
  if (d.adjust) {
    if (!o.geom?.preset) throw new Error('A freeform has no adjustments.')
    set.geom = { ...o.geom, adj: { ...o.geom.adj, ...d.adjust } }
  }
  if (d.textLink !== undefined) set.textLink = d.textLink ? refIn(ctx, d.textLink, s, true, true) : undefined
  if (d.text !== undefined) {
    if (r.kind === 'shape' && r.obj.kind === 'control' && !CAPTIONED.has(r.obj.control!.type)) throw new Error('This control has no caption.')
    const words = typeof d.text === 'string' ? d.text : d.text.text ?? d.text.paras
    if (words !== undefined && o.textLink && d.textLink !== null) throw new Error(`This text is that of the cell ${o.textLink}: write the cell, or remove the link with data.textLink null.`)
    set.text = textFrom(o.text, d.text)
  }
  if (d.rotation !== undefined) turn.rot = d.rotation
  if (d.flipH !== undefined) turn.flipH = d.flipH
  if (d.flipV !== undefined) turn.flipV = d.flipV
  if (set.fill && !(set.fill as ShapeFill).color && !(set.fill as ShapeFill).gradient && !(set.fill as ShapeFill).picture) throw new Error('data.fill needs a color or a gradient.')
  return { set, turn }
}

function controlPatch(ctx: ToolContext, s: Sheet, c: ControlDef, d: NonNullable<ShapeData['control']>): Partial<ControlDef> {
  const bad = Object.keys(d).find((k) => !CONTROL_FIELDS[c.type].includes(k))
  if (bad) throw new Error(`data.control.${bad} does not apply to a ${c.type}.`)
  const { cell, range, multi, ...rest } = d
  const out: Partial<ControlDef> = { ...rest, ...(cell !== undefined ? { cell: cell ? refIn(ctx, cell, s, true) : undefined } : {}), ...(range !== undefined ? { range: range ? refIn(ctx, range, s, false) : undefined } : {}), ...(multi !== undefined ? { multi: orNone(multi) } : {}) }
  if (c.type === 'optionButton' && out.checked === 'mixed') throw new Error('An option button is chosen or not.')
  const now = { ...c, ...out }, min = now.min ?? 0, max = now.max ?? 100
  if (max < min) throw new Error('data.control.max must not be smaller than min.')
  if (out.value !== undefined) out.value = Math.max(min, Math.min(max, out.value))
  return out
}

/** Pixels of the sheet that `at`, width and height describe; what is not given stays. */
function boxFrom(ctx: ToolContext, a: Args<'shape'>, s: Sheet, axes: Axes, was: Box): Box {
  const b = { x: was.x, y: was.y, w: was.w, h: was.h }
  if (a.at !== undefined) {
    const { r } = target(ctx, a.at, s.name)
    b.x = axes.cols.offset(r.start.col) + (a.dx ?? 0); b.y = axes.rows.offset(r.start.row) + (a.dy ?? 0)
    if (parseSheetRange(a.at) && a.at.includes(':')) { b.w = axes.cols.offset(r.end.col) + axes.cols.size(r.end.col) - b.x; b.h = axes.rows.offset(r.end.row) + axes.rows.size(r.end.row) - b.y }
  }
  return { ...b, w: a.width ?? b.w, h: a.height ?? b.h }
}

type Glue = NonNullable<ShapeDef['ends']>
/** The ends of a line: glued where the caller says, or at the connection sites nearest to each other. */
function glueFrom(a: Args<'shape'>, s: Sheet, axes: Axes, was: ShapeDef | undefined, place: Place): Glue | undefined {
  const all = placeAll(s.props, axes), out: Glue = { ...was?.ends }
  for (const [k, e] of [['start', a.from], ['end', a.to]] as const) if (e === null) delete out[k]; else if (e) out[k] = { id: s.props.shapes?.some((x) => x.id === e.id) ? e.id : s.props.shapes?.find((x) => x.name?.toLowerCase() === e.id.toLowerCase())?.id ?? e.id, site: e.site ?? -1 }
  if (out.start && out.start.id === out.end?.id) throw new Error('A line connects two different objects.')
  const sites = (e: Glue['start'], free: { x: number; y: number }) => {
    if (!e) return [{ site: -1, ...free }]
    const p = all.find((x) => x.ref.obj.id === e.id)
    if (!p) throw new Error(`Object not found: ${e.id}. Use action list.`)
    const n = sitesOf(p.ref.obj, p.place.w, p.place.h).length
    if (!n) throw new Error(`Lines cannot be connected to ${p.ref.obj.name ?? 'this object'}.`)
    if (e.site >= n) throw new Error(`${p.ref.obj.name ?? 'This object'} has the connection sites 0 to ${n - 1}.`)
    return Array.from({ length: n }, (_, i) => i).filter((i) => e.site < 0 || i === e.site).map((i) => { const at = siteAt(p.ref.obj, p.place, i)!; return { site: i, x: at.x, y: at.y } })
  }
  const starts = sites(out.start, { x: place.x, y: place.y }), ends = sites(out.end, { x: place.x + place.w, y: place.y + place.h })
  let best = Infinity
  const pick = { start: 0, end: 0 }
  for (const p of starts) for (const q of ends) { const d = Math.hypot(p.x - q.x, p.y - q.y); if (d < best - 0.01) { best = d; pick.start = p.site; pick.end = q.site } }
  const ends2 = { ...(out.start ? { start: { id: out.start.id, site: pick.start } } : {}), ...(out.end ? { end: { id: out.end.id, site: pick.end } } : {}) }
  return ends2.start || ends2.end ? ends2 : undefined
}

function addObject(ctx: ToolContext, a: Args<'shape'>, s: Sheet, d: ShapeData): ToolResult {
  if ([a.preset, a.wordArt, a.control, d.slicer].filter((x) => x !== undefined).length !== 1) throw new Error('Give one of preset, wordArt, control or data.slicer.')
  if (a.id || a.ids) throw new Error('id is for objects that exist.')
  const { wb } = ctx, axes = sheetAxes(s)
  if (d.slicer) return newSlicer(ctx, a, s, d, axes)
  let made: NewShape, w = DEFAULT_SIZE * 1.5, h = DEFAULT_SIZE * 0.75
  if (a.control) { const { w: cw, h: ch, ...c } = newControl(a.control); made = c; w = cw; h = ch } else if (a.wordArt !== undefined) {
    const words = d.text === undefined ? undefined : typeof d.text === 'string' ? d.text : d.text.text
    made = newWordArt(WORDART[a.wordArt][1], words)
    const rows = plainText(made.text).split('\n')
    w = Math.max(60, Math.max(...rows.map((r) => r.length)) * 40 + 20); h = rows.length * 88 + 10
  } else {
    made = newShape(a.preset!)!
    if (isLinePreset(a.preset!)) h = 0
  }
  if ((a.from !== undefined || a.to !== undefined) && made.kind !== 'line') throw new Error('from and to are for lines.')
  const free = ctx.selection.active, start = s.id === ctx.activeSheetId ? free : { row: 1, col: 1 }
  const box = boxFrom(ctx, a, s, axes, { x: axes.cols.offset(start.col), y: axes.rows.offset(start.row), w, h })
  const probe = { ...made, id: '', anchor: { from: start, to: start } } as ShapeDef
  const { set, turn } = changes(ctx, s, { kind: 'shape', obj: probe }, d)
  const place: Place = { ...box, rot: turn.rot ?? 0, flipH: turn.flipH ?? false, flipV: turn.flipV ?? false }
  const ends = made.kind === 'line' && (a.from || a.to) ? glueFrom(a, s, axes, undefined, place) : undefined
  const shape = { ...made, ...set, ...given({ rot: (((place.rot % 360) + 360) % 360) || undefined, flipH: place.flipH || undefined, flipV: place.flipV || undefined, ends }) } as NewShape
  if (set.fill === undefined && 'fill' in set) delete shape.fill
  if (set.line === undefined && 'line' in set) delete shape.line
  const id = objects.addShape(wb, s.id, shape, box, opts)
  if (d.placement) objects.updateObjects(wb, s.id, [{ id, placement: d.placement }], opts)
  if (d.control) objects.setControl(wb, s.id, id, controlPatch(ctx, s, made.control!, d.control), opts)
  return { message: 'add: shape', id, name: objects.findObject(wb, s.id, id)!.obj.name, sheet: s.name }
}

function newSlicer(ctx: ToolContext, a: Args<'shape'>, s: Sheet, d: ShapeData, axes: Axes): ToolResult {
  if (a.from !== undefined || a.to !== undefined) throw new Error('from and to are for lines; a timeline takes data.slicer.from and to.')
  const { wb } = ctx, box = a.at === undefined ? undefined : boxFrom(ctx, a, s, axes, { x: 0, y: 0, w: 0, h: 0 }), { slicer, name, ...rest } = d
  const id = addSlicer(wb, s, slicer!, box ? { at: box } : { by: { x: a.dx ?? 0, y: a.dy ?? 0 } }), ref = objects.findObject(wb, s.id, id)!
  const { set, turn } = changes(ctx, s, ref, rest), size = { ...(box?.w ? { w: box.w } : a.width === undefined ? {} : { w: a.width }), ...(box?.h ? { h: box.h } : a.height === undefined ? {} : { h: a.height }), ...turn }
  if (Object.keys(set).length || Object.keys(size).length || d.placement) objects.updateObjects(wb, s.id, [{ id, set, place: size, ...(d.placement ? { placement: d.placement } : {}) }], opts)
  changeSlicer(wb, s, id, slicer!, name)
  return { message: 'add: slicer', id, name: objects.findObject(wb, s.id, id)!.obj.name, sheet: s.name, slicer: slicerBrief(wb, objects.findObject(wb, s.id, id)!.obj as ShapeDef) }
}

export function shapeTool(ctx: ToolContext, a: Args<'shape'>): ToolResult {
  if (a.action === 'help') return SHAPE_HELP
  const wb = ctx.wb, s = sheetFor(ctx, a.sheet), d = shapeData.parse(a.data ?? {})
  if (a.action === 'list') {
    const axes = sheetAxes(s), live = liveData(wb, s), all = placeAll(s.props, axes)
    if (a.id === undefined) return { sheet: s.name, items: all.map((p) => brief(wb, p, s, axes, live)) }
    const key = objects.objectNamed(wb, s.id, a.id)?.obj.id, p = all.find((x) => x.ref.obj.id === key)
    if (!p) throw new Error('Object not found. Use action list without id.')
    const { anchor, ...def } = p.ref.obj
    return { sheet: s.name, ...brief(wb, p, s, axes, live, true), placement: placementOf(anchor), details: withoutPictures(def) }
  }
  if (a.action === 'add') { if (s.props.chartSheet) throw new Error('A chart sheet cannot hold objects.'); return addObject(ctx, a, s, d) }

  const refs = (a.ids ?? [need(a.id, 'id or ids')]).map((id) => { const r = objects.objectNamed(wb, s.id, id); if (!r) throw new Error(`Object not found on ${s.name}: ${id}. Use action list.`); return r }), ids = refs.map((r) => r.obj.id)
  switch (a.action) {
    case 'delete': objects.deleteObjects(wb, s.id, ids, opts); return { message: `Deleted ${ids.length === 1 ? 'the object' : `${ids.length} objects`}`, sheet: s.name }
    case 'duplicate': return { message: 'duplicate: shape', ids: objects.duplicateObjects(wb, s.id, ids, { x: 19, y: 19 }, undefined, opts), sheet: s.name }
    case 'group': return { message: 'group: shape', id: objects.groupObjects(wb, s.id, ids, undefined, opts), sheet: s.name }
    case 'ungroup': return { message: 'ungroup: shape', ids: objects.ungroupObjects(wb, s.id, ids, opts), sheet: s.name }
    case 'order': objects.reorderObjects(wb, s.id, ids, need(a.order, 'order'), opts); return { message: 'order: shape', sheet: s.name }
    case 'align':
      if (ids.length < (a.align?.startsWith('distribute') ? 3 : 2)) throw new Error('Give more ids: two to align, three to distribute.')
      objects.alignObjects(wb, s.id, ids, need(a.align, 'align'), opts)
      return { message: 'align: shape', sheet: s.name }
  }
  // update
  const single = ids.length === 1 ? refs[0] : undefined, axes = sheetAxes(s), places = new Map(placeAll(s.props, axes).map((p) => [p.ref.obj.id, p.place]))
  if (!single && (a.at !== undefined || a.from !== undefined || a.to !== undefined || d.name !== undefined || d.control)) throw new Error('at, from, to, data.name and data.control are for one object.')
  if (a.wordArt !== undefined || a.control !== undefined) throw new Error('wordArt and control are for action add; change a control with data.control.')
  if (d.slicer && targetGiven(d.slicer)) throw new Error('What a slicer filters is set when it is added: add another one, or connect PivotTables with data.slicer.connect.')
  // The names of slicers are unique in the workbook: their own command sees to it.
  const slicerName = single?.kind === 'shape' && single.obj.slicer ? d.name : undefined
  const list = refs.map((r): objects.ObjectChange => {
    const o = r.obj as ShapeDef, was = places.get(o.id)!
    if (a.preset !== undefined && (r.kind !== 'shape' || !['shape', 'line'].includes(r.obj.kind) || isLinePreset(a.preset) !== (r.obj.kind === 'line') || a.preset === 'textBox')) throw new Error('A shape can become another shape, and a line another line.')
    const fresh = a.preset === undefined ? undefined : newShape(a.preset)!
    const base = fresh ? { ...r, obj: { ...r.obj, geom: fresh.geom } } as ObjectRef : r
    const { set, turn } = changes(ctx, s, base, slicerName === undefined ? d : { ...d, name: undefined })
    if (fresh) { set.geom ??= fresh.geom; if (o.kind === 'line') set.line = { ...(set.line ?? o.line) as ShapeLine, ...given({ start: fresh.line?.start, end: fresh.line?.end }) } }
    const box = a.at !== undefined || a.width !== undefined || a.height !== undefined ? boxFrom(ctx, a, s, axes, was) : undefined
    if (a.from !== undefined || a.to !== undefined) {
      if (r.kind !== 'shape' || r.obj.kind !== 'line') throw new Error('from and to are for lines.')
      set.ends = glueFrom(a, s, axes, r.obj, { ...was, ...box })
    }
    if (d.control && !(r.kind === 'shape' && r.obj.control)) throw new Error('data.control is for form controls.')
    return { id: o.id, ...(Object.keys(set).length ? { set } : {}), ...(box || Object.keys(turn).length ? { place: { ...box, ...turn } } : {}), ...(d.placement ? { placement: d.placement } : {}) }
  })
  if (list.some((c) => c.set || c.place || c.placement)) objects.updateObjects(wb, s.id, list, opts)
  if (d.slicer || slicerName !== undefined) for (const id of ids) changeSlicer(wb, s, id, d.slicer ?? {}, slicerName)
  if (d.control) objects.setControl(wb, s.id, ids[0], controlPatch(ctx, s, (single!.obj as ShapeDef).control!, d.control), opts)
  const now = d.slicer && single ? objects.findObject(wb, s.id, ids[0])?.obj as ShapeDef | undefined : undefined
  return { message: 'update: shape', ...(single ? { id: ids[0] } : { ids }), sheet: s.name, ...(now?.slicer ? { slicer: slicerBrief(wb, now) } : {}) }
}

// ---------------------------------------------------------------------------
// Checkboxes in cells
// ---------------------------------------------------------------------------

export function checkboxTool(ctx: ToolContext, a: Args<'checkbox'>): ToolResult {
  const { wb } = ctx
  if (a.action === 'list') {
    const { s, r } = a.range === undefined ? { s: sheetFor(ctx, a.sheet), r: undefined } : target(ctx, a.range, a.sheet), items: Json[] = []
    let n = 0
    const used = r ?? s.usedRange()
    if (used) for (const [at, cell] of s.cellsInRange(used)) {
      if (!cmd.showsCheckbox(wb.styles.get(s.styleIdAt(at.row, at.col)), cell.value)) continue
      if (n++ >= a.offset && items.length < a.limit) items.push({ cell: formatAddress(at), checked: cell.value, ...(cell.formula !== undefined ? { formula: `=${cell.formula}` } : {}) })
    }
    return { sheet: s.name, items, total: n, nextOffset: a.offset + items.length < n ? a.offset + items.length : null }
  }
  const { s, r } = target(ctx, need(a.range, 'range'), a.sheet), done = { sheet: s.name, range: formatRange(r) }
  if (a.action === 'insert') cmd.insertCheckboxes(wb, s.id, [r], opts)
  if (a.action === 'remove') { cmd.formatRange(wb, s.id, r, { checkbox: undefined }, opts); return { message: 'remove: checkbox', ...done } }
  if (a.action === 'set') need(a.checked, 'checked')
  const changed = a.checked === undefined ? 0 : cmd.setCheckboxes(wb, s.id, [r], a.checked, opts)
  return { message: `${a.action}: checkbox`, ...done, ...(a.checked === undefined ? {} : { changed }) }
}

// ---------------------------------------------------------------------------
// Comments and notes
// ---------------------------------------------------------------------------

const shownComment = (c: Comment): Json => (isThread(c)
  ? given({ kind: 'comment', id: c.id, author: c.author, date: c.date, text: c.text, resolved: c.done || undefined, replies: c.replies?.map((p) => given({ id: p.id, author: p.author, date: p.date, text: p.text })) })
  : given({ kind: 'note', author: c.author, text: c.text, shown: c.visible || undefined }))

export function commentTool(ctx: ToolContext, a: Args<'comment'>): ToolResult {
  const { wb } = ctx
  if (a.action === 'list') {
    const { s, r } = a.range === undefined ? { s: sheetFor(ctx, a.sheet), r: undefined } : target(ctx, a.range, a.sheet)
    const all = commentsOf(s, a.kind).filter((c) => !r || rangeContains(r, c)), items = all.slice(a.offset, a.offset + a.limit).map((c) => ({ cell: formatAddress(c), ...shownComment(c.comment) }))
    return { sheet: s.name, items, total: all.length, nextOffset: a.offset + items.length < all.length ? a.offset + items.length : null }
  }
  if (a.action === 'show_note' || a.action === 'hide_note') {
    const { s, r } = a.range === undefined ? { s: sheetFor(ctx, a.sheet), r: undefined } : target(ctx, a.range, a.sheet)
    const n = cmd.showNotes(wb, s.id, r && commentsOf(s, 'note').filter((c) => rangeContains(r, c)), a.action === 'show_note', opts)
    return { message: `${a.action}: ${n} changed`, sheet: s.name }
  }
  const { s, r } = target(ctx, need(a.range, 'range'), a.sheet), at = r.start, done = { message: `${a.action}: comment`, sheet: s.name, cell: formatAddress(at) }
  const post = () => ({ id: newGuid(), author: ctx.by?.author ?? 'Claude', text: need(a.text, 'text'), date: new Date().toISOString() })
  switch (a.action) {
    case 'add': { const p = post(); cmd.addComment(wb, s.id, at, p, opts); return { ...done, id: p.id } }
    case 'reply': { const p = post(); cmd.replyToComment(wb, s.id, at, p, opts); return { ...done, id: p.id } }
    case 'edit': cmd.editComment(wb, s.id, at, a.id ?? s.comments.get(cellKey(at.row, at.col))?.id ?? '', need(a.text, 'text'), opts); return done
    case 'delete': cmd.deleteComment(wb, s.id, at, a.id, opts); return done
    case 'resolve': case 'reopen': cmd.resolveComment(wb, s.id, at, a.action === 'resolve', opts); return done
    case 'convert_note': {
      const n = cmd.convertNotes(wb, s.id, commentsOf(s, 'note').filter((c) => rangeContains(r, c)), new Date().toISOString(), opts)
      if (!n) throw new Error('There is no note in that range.')
      return { ...done, message: `convert_note: ${n} converted` }
    }
    case 'format_note': {
      const { fill, font, underline, ...rest } = need(a.style, 'style')
      cmd.setNoteLook(wb, s.id, at, { ...(fill === undefined ? {} : { fill }), ...(font !== undefined || underline !== undefined || Object.keys(rest).length ? { font: { ...rest, ...(font === undefined ? {} : { name: font }), ...(underline === undefined ? {} : { underline: underline ? 'single' : undefined }) } } : {}) }, opts)
      return done
    }
    case 'note': cmd.setNote(wb, s.id, at, a.text ?? '', a.author ?? ctx.by?.author ?? 'Claude', opts); return { ...done, message: a.text === undefined ? 'Removed note' : 'Updated note' }
  }
}

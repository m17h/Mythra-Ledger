/**
 * Reads a sheet's drawing (xl/drawings/drawingN.xml) into the model: shapes, lines, pictures, groups
 * and the frames charts stand in, plus the XML each of them came from (preserve/save.ts merges edits
 * into it). Nothing in a drawing is skipped: what the model cannot hold becomes a shape of kind
 * 'other' that is shown as far as possible and written back as it was.
 */
import type JSZip from 'jszip'
import type { Sheet } from '../../model/sheet'
import type { WorkbookTheme } from '../../model/theme'
import { newId } from '../../model/workbook'
import type { ImageDef } from '../../model/types'
import { placeAll, sheetAxes, withPlacement, type Axes } from '../../shapes/place'
import { anchorRect, rectToAnchor } from '../../charts/anchor'
import type { ArrowHead, ArrowSize, ArrowType, Box, ObjectAnchor, ObjectProps, ShapeDef, ShapeEffects, ShapeFill, ShapeLine, ShapeShadow, ShapeText, TextLook, TextPara, TextRun, TextWarp, Turned } from '../../shapes/types'
import type { DashStyle } from '../../charts/types'
import { colorOf, DASHES, EMU_PT } from '../drawingml'
import { elements, unescapeXml } from '../ooxml'
import { child, children, findAll, local, parseXml, type XNode } from '../xmlTree'
import { elementsOf, isEl, parseEl, serialize, sliceKids, walk, type El } from '../preserve/xml'
import { controlSources, readControl, vmlPlacement, type ControlSource, type RawControl } from './controls'
import { readGeom } from './geom'

const PX = 9525
const DEG = 60000
const px = (v: string | undefined) => (Number(v) || 0) / PX
const points = (v: string | undefined) => Math.round(((Number(v) || 0) / EMU_PT) * 100) / 100
const share = (v: string | undefined) => (v?.endsWith('%') ? Number(v.slice(0, -1)) / 100 : (Number(v) || 0) / 100000)
const yes = (v: string | undefined) => v === '1' || v === 'true'

export interface DrawingRel { type: string; target: string; external: boolean }
export interface DrawingSource {
  xml: string
  rels: Map<string, DrawingRel>
  /** Bitmaps by relationship id, as data URLs. */
  pictures: Map<string, string>
  /** Drawings SmartArt was last shown with, by the relationship id of its data. */
  diagrams: Map<string, string>
  theme: ThemeFormats
  /** Legacy drawings of the sheet, and the properties of its form controls, by relationship id. */
  vml: Map<string, string>
  controls: Map<string, string>
}
/** Formats of a theme that shapes refer to by number. */
export interface ThemeFormats { fills: XNode[]; lines: XNode[]; effects: XNode[] }

export function themeFormats(themeXml: string): ThemeFormats {
  try {
    const scheme = findAll(parseXml(themeXml), 'fmtScheme')[0]
    return { fills: child(scheme, 'fillStyleLst')?.children ?? [], lines: children(child(scheme, 'lnStyleLst'), 'ln'), effects: children(child(scheme, 'effectStyleLst'), 'effectStyle') }
  } catch { return { fills: [], lines: [], effects: [] } }
}

const relsPath = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels')
function resolve(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = base.split('/').slice(0, -1)
  for (const p of target.split('/')) if (p === '..') parts.pop(); else if (p && p !== '.') parts.push(p)
  return parts.join('/')
}
async function relsOf(zip: JSZip, part: string): Promise<Map<string, DrawingRel>> {
  const out = new Map<string, DrawingRel>()
  for (const { attrs: a } of elements((await zip.file(relsPath(part))?.async('string')) ?? '', 'Relationship')) if (a.Id) out.set(a.Id, { type: a.Type ?? '', target: unescapeXml(a.Target ?? ''), external: a.TargetMode === 'External' })
  return out
}
const kindOf = (r: DrawingRel) => r.type.slice(r.type.lastIndexOf('/') + 1)
const MIME: Record<string, string> = { png: 'png', jpg: 'jpeg', jpeg: 'jpeg', gif: 'gif', bmp: 'bmp' }

/** The drawing of a worksheet with everything reading it needs. */
export async function openDrawing(zip: JSZip, sheetPath: string, theme: ThemeFormats): Promise<DrawingSource | null> {
  const sheetRels = [...(await relsOf(zip, sheetPath))], drawing = sheetRels.map(([, r]) => r).find((r) => kindOf(r) === 'drawing'), vml = new Map<string, string>(), controls = new Map<string, string>()
  for (const [id, r] of sheetRels) {
    const kind = kindOf(r)
    if (r.external || (kind !== 'vmlDrawing' && kind !== 'ctrlProp')) continue
    const text = await zip.file(resolve(sheetPath, r.target))?.async('string')
    if (text && kind === 'ctrlProp') controls.set(id, text)
    else if (text && text.includes('_x0000_t201')) vml.set(id, text)
  }
  const part = drawing && resolve(sheetPath, drawing.target), xml = part && await zip.file(part)?.async('string')
  if (!part || !xml) return vml.size ? { xml: '', rels: new Map(), pictures: new Map(), diagrams: new Map(), theme, vml, controls } : null
  const rels = await relsOf(zip, part), pictures = new Map<string, string>(), diagrams = new Map<string, string>(), loaded = new Map<string, string>()
  for (const [id, r] of rels) {
    if (r.external) continue
    const file = resolve(part, r.target), kind = kindOf(r)
    if (kind === 'image') {
      const mime = MIME[/\.(\w+)$/.exec(file)?.[1].toLowerCase() ?? '']
      if (!mime) continue
      if (!loaded.has(file)) { const data = await zip.file(file)?.async('base64'); if (data) loaded.set(file, `data:image/${mime};base64,${data}`) }
      if (loaded.has(file)) pictures.set(id, loaded.get(file)!)
    } else if (kind === 'diagramData') {
      const shown = /<(?:[\w.-]+:)?dataModelExt\b[^>]*\brelId="([^"]+)"/.exec((await zip.file(file)?.async('string')) ?? '')?.[1], at = shown && rels.get(shown)
      const text = at && (await zip.file(resolve(part, at.target))?.async('string'))
      if (text) diagrams.set(id, text)
    }
  }
  return { xml, rels, pictures, diagrams, theme, vml, controls }
}

// ---------------------------------------------------------------------------
// what was read
// ---------------------------------------------------------------------------

/** An object of the file: its element (a group's without its members), and the model made of it. */
export interface ReadObject { id: string; type: 'shape' | 'image' | 'chart'; xml: string; was: string; /** Relationship of a chart's part. */ rel?: string; control?: RawControl }
/** The anchor of an object that is in no group, with <object/> where the object stands. */
export interface ReadFrame { id: string; xml: string; anchor: string; locked: boolean; print: boolean }
export interface ReadDrawing {
  images: ImageDef[]
  shapes: ShapeDef[]
  /** Properties of charts by id. */
  charts: Map<string, ObjectProps & { anchor: ObjectAnchor }>
  objects: ReadObject[]
  frames: ReadFrame[]
}
/** What `was` compares: an object without its place among the others and without its bitmap. */
export function objectKey(o: ShapeDef | ImageDef): string {
  const { id: _id, anchor: _anchor, z: _z, group: _group, locked: _locked, noPrint: _print, ...rest } = o
  delete (rest as { src?: string }).src
  delete (rest as { other?: unknown }).other
  delete (rest as { copyOf?: string }).copyOf
  return JSON.stringify(rest)
}

const node = (el: El): XNode => ({ name: el.name, attrs: Object.fromEntries(Object.entries(el.attrs).map(([k, v]) => [k, unescapeXml(v)])), children: elementsOf(el).map(node), text: unescapeXml(el.kids.filter((k): k is string => !isEl(k)).join('')) })
const relId = (n: XNode | undefined, name: string): string | undefined => Object.entries(n?.attrs ?? {}).find(([k]) => k.includes(':') && local(k) === name)?.[1]
const clean = <T extends object>(o: T): T => { for (const k of Object.keys(o) as (keyof T)[]) if (o[k] === undefined) delete o[k]; return o }

export interface ReadContext { source: Pick<DrawingSource, 'rels' | 'pictures' | 'diagrams' | 'theme'>; theme: WorkbookTheme }

export function readDrawing(source: DrawingSource, sheet: Sheet, theme: WorkbookTheme, charts: { rel: string; id: string }[], sheetXml = ''): ReadDrawing {
  const out: ReadDrawing = { images: [], shapes: [], charts: new Map(), objects: [], frames: [] }
  const ctx: ReadContext = { source, theme }
  let axes: Axes | undefined
  const ax = () => (axes ??= sheetAxes(sheet))
  /** Shape numbers of the file, for the ends of connectors. */
  const ids = new Map<string, string>()
  const free = [...charts]
  const controls = source.vml.size ? controlSources(sheetXml, source.vml, source.controls) : new Map<number, ControlSource>()
  let z = 0
  const raws = new Map<string, ControlSource>()

  /** Takes the object in `outer` into the model; undefined when there is none. */
  const take = (outer: El, place: Pick<ObjectProps, 'group' | 'inGroup'> & { anchor: ObjectAnchor }, z: number, parentFill?: ShapeFill): string | undefined => {
    const found = pick(outer)
    if (!found) return undefined
    const { el, n } = found, tag = local(el.name)
    const nv = n.children.find((c) => /^nv\w*Pr$/.test(local(c.name))), props = readProps(child(nv, 'cNvPr'), n, ctx)
    const fileId = child(nv, 'cNvPr')?.attrs.id
    const spPr = child(n, 'spPr') ?? child(n, 'grpSpPr'), xfrm = child(spPr, 'xfrm') ?? child(n, 'xfrm')
    const turned = readTurn(xfrm), base = { ...place, z, ...props }
    if (place.group !== undefined) { const off = child(xfrm, 'off')?.attrs, ext = child(xfrm, 'ext')?.attrs; base.inGroup = { x: px(off?.x) - (place.inGroup?.x ?? 0), y: px(off?.y) - (place.inGroup?.y ?? 0), w: px(ext?.cx), h: px(ext?.cy) } }
    const add = (def: ShapeDef, xml = serialize(marked(outer, ctx))): string => {
      clean(def)
      out.shapes.push(def)
      out.objects.push({ id: def.id, type: 'shape', xml, was: objectKey(def) })
      if (fileId) ids.set(fileId, def.id)
      return def.id
    }
    if (tag === 'sp' && !findAll(nv!, 'compatExt').length) {
      const style = child(n, 'style'), look = readFormat(spPr, style, ctx, parentFill), nvSp = child(nv, 'cNvSpPr')
      return add({ id: newId('shape'), kind: 'shape', ...base, ...turned, geom: readGeom(spPr) ?? { preset: 'rect' }, ...look, text: readText(child(n, 'txBody'), style, ctx), textBox: yes(nvSp?.attrs.txBox) || undefined, textLink: n.attrs.textlink || undefined })
    }
    if (tag === 'sp') {
      const num = Number(/_x0000_s(\d+)/.exec(findAll(nv!, 'compatExt')[0].attrs.spid ?? '')?.[1]), src = controls.get(num), c = src && readControl(src), tx = child(n, 'txBody')
      if (c) {
        controls.delete(num)
        // The hidden shape has the text; that it is hidden and has no macro says nothing.
        const { fill, line } = readFormat(spPr, undefined, ctx)
        const id = add({ id: newId('shape'), kind: 'control', ...base, name: c.name ?? base.name, hidden: c.hidden, macro: c.macro, noPrint: c.noPrint, locked: c.locked, fill, line, text: tx ? readText(tx, undefined, ctx) : c.text, control: c.control })
        raws.set(id, src)
        return id
      }
    }
    if (tag === 'cxnSp') {
      const end = (t: string) => { const c = child(child(nv, 'cNvCxnSpPr'), t); return c ? { id: c.attrs.id, site: Number(c.attrs.idx) || 0 } : undefined }
      const start = end('stCxn'), stop = end('endCxn')
      return add({ id: newId('shape'), kind: 'line', ...base, ...turned, geom: readGeom(spPr) ?? { preset: 'line' }, ...readFormat(spPr, child(n, 'style'), ctx, parentFill), fill: undefined, ends: start || stop ? clean({ start, end: stop }) : undefined })
    }
    if (tag === 'grpSp') {
      const ext = child(xfrm, 'chExt')?.attrs ?? child(xfrm, 'ext')?.attrs, off = child(xfrm, 'chOff')?.attrs ?? child(xfrm, 'off')?.attrs
      const id = newId('shape'), space = { w: px(ext?.cx), h: px(ext?.cy) }, members = elementsOf(el).filter((k) => !/^(nvGrpSpPr|grpSpPr|extLst)$/.test(local(k.name)))
      const shell: El = { ...el, kids: el.kids.filter((k) => !members.includes(k as El)) }
      add({ id, kind: 'group', ...base, ...turned, space }, serialize(marked(outer === el ? shell : el, ctx)))
      const fill = readFill(spPr, ctx)
      members.forEach((m, i) => take(m, { group: id, anchor: place.anchor, inGroup: { x: px(off?.x), y: px(off?.y), w: 0, h: 0 } }, i, fill ?? parentFill))
      return id
    }
    if (tag === 'pic') {
      const blip = child(child(n, 'blipFill'), 'blip'), src = source.pictures.get(relId(blip, 'embed') ?? '')
      if (src) {
        const crop = child(child(n, 'blipFill'), 'srcRect')?.attrs, geom = readGeom(spPr), alpha = child(blip, 'alphaModFix')?.attrs.amt
        const camera = findAll(n, 'cameraTool')[0]?.attrs.cellRange, look = readFormat(spPr, child(n, 'style'), ctx)
        const cut = crop && (['l', 't', 'r', 'b'].map((k) => share(crop[k])) as [number, number, number, number])
        const im: ImageDef = clean({ id: newId('image'), src, ...base, ...turned, crop: cut?.some(Boolean) ? cut : undefined, geom: geom && geom.preset !== 'rect' ? geom : undefined, line: look.line, shadow: look.shadow, glow: look.glow, softEdge: look.softEdge, reflection: look.reflection, transparency: alpha !== undefined ? 1 - share(alpha) || undefined : undefined, source: camera })
        out.images.push(im)
        out.objects.push({ id: im.id, type: 'image', xml: serialize(marked(outer, ctx, true)), was: objectKey(im) })
        if (fileId) ids.set(fileId, im.id)
        return im.id
      }
    }
    if (tag === 'graphicFrame') {
      const rel = findAll(n, 'chart').map((c) => relId(c, 'id')).find(Boolean), at = free.findIndex((c) => c.rel === rel)
      if (rel && at >= 0) {
        const { id } = free.splice(at, 1)[0]
        out.charts.set(id, clean(base))
        out.objects.push({ id, type: 'chart', xml: serialize(marked(outer, ctx)), was: JSON.stringify(objectProps(base)), rel })
        if (fileId) ids.set(fileId, id)
        return id
      }
    }
    return add({ id: newId('shape'), kind: 'other', ...base, ...turned, other: readOther(outer, n, ctx) })
  }

  for (const k of source.xml ? sliceKids(source.xml).kids : []) {
    let root: El
    try { root = parseEl(k.xml) } catch { continue }
    const holder = findAnchor(root)
    if (!holder) continue
    const object = elementsOf(holder).find((e) => !NOT_OBJECTS.has(local(e.name)))
    if (!object) continue
    const n = node({ ...holder, kids: elementsOf(holder).filter((e) => NOT_OBJECTS.has(local(e.name))) }), data = child(n, 'clientData')?.attrs ?? {}
    const id = take(object, { anchor: readAnchor(n, ax) }, z)
    if (id === undefined) continue
    z++
    const def = out.charts.get(id) ?? out.shapes.find((s) => s.id === id) ?? out.images.find((s) => s.id === id)!
    const locked = data.fLocksWithSheet !== '0' && data.fLocksWithSheet !== 'false', print = data.fPrintsWithSheet !== '0' && data.fPrintsWithSheet !== 'false'
    if (!locked) def.locked = false
    if (!print) def.noPrint = true
    // The size SmartArt was drawn for is that of its anchor.
    const other = (def as ShapeDef).other
    if (other?.space && !other.space.w) { const b = anchorRect(def.anchor!, ax().cols, ax().rows, 1); other.space = { w: b.w, h: b.h } }
    holder.kids = holder.kids.map((e) => (e === object ? { name: 'object', attrs: {}, kids: [] } : e))
    out.frames.push({ id, xml: serialize(root), anchor: JSON.stringify(def.anchor), locked, print })
  }
  // Controls the drawing does not have: files of Excel 2007.
  for (const src of controls.values()) {
    const c = readControl(src)
    if (!c?.anchor) continue
    const box = anchorRect(c.anchor, ax().cols, ax().rows, 1)
    const def: ShapeDef = clean({ id: newId('shape'), kind: 'control', anchor: withPlacement(c.anchor, vmlPlacement(src.vml!), box), z: z++, name: c.name, hidden: c.hidden, macro: c.macro, noPrint: c.noPrint, locked: c.locked, text: c.text, control: c.control })
    out.shapes.push(def)
    out.objects.push({ id: def.id, type: 'shape', xml: '', was: objectKey(def) })
    raws.set(def.id, src)
  }
  for (const p of raws.size ? placeAll({ charts: [], images: [], shapes: out.shapes }, ax()) : []) {
    const src = raws.get(p.ref.obj.id), s = p.ref.obj as ShapeDef
    if (src) out.objects.find((o) => o.id === s.id)!.control = { n: src.n, entry: src.entry, prop: src.prop, vml: src.vml, state: JSON.stringify({ s, name: s.name ?? '', corners: s.anchor, box: { x: p.place.x, y: p.place.y, w: p.place.w, h: p.place.h } }) }
  }
  for (const s of out.shapes) {
    if (!s.ends) continue
    const end = (e: { id: string; site: number } | undefined) => { const id = e && ids.get(e.id); return id ? { id, site: e.site } : undefined }
    const ends = clean({ start: end(s.ends.start), end: end(s.ends.end) })
    if (ends.start || ends.end) s.ends = ends
    else delete s.ends
    out.objects.find((o) => o.id === s.id)!.was = objectKey(s)
  }
  return out
}

const NOT_OBJECTS = new Set(['from', 'to', 'pos', 'ext', 'clientData', 'extLst'])
function findAnchor(root: El): El | undefined {
  if (/Anchor$/.test(local(root.name))) return root
  if (local(root.name) !== 'AlternateContent') return undefined
  for (const branch of elementsOf(root)) { const hit = elementsOf(branch).find((e) => /Anchor$/.test(local(e.name))); if (hit) return hit }
  return undefined
}
/** Properties of a chart or picture the drawing holds (what `was` keeps for charts). */
export const objectProps = (o: ObjectProps): ObjectProps => clean({ name: o.name, alt: o.alt, altTitle: o.altTitle, hidden: o.hidden, link: o.link, macro: o.macro, inGroup: o.inGroup })

/** The object an element holds: itself, or the first of its alternates (what the newest program shows). */
function pick(outer: El): { el: El; n: XNode } | undefined {
  if (local(outer.name) !== 'AlternateContent') return { el: outer, n: node(outer) }
  const inner = elementsOf(outer).map((b) => elementsOf(b)[0]).filter(Boolean)
  const el = inner[0]
  return el && { el, n: node(el) }
}

/** The element with relationships that come from the model replaced by what they stand for. */
function marked(el: El, ctx: ReadContext, picture = false): El {
  let blip = false
  walk(el, (e) => {
    const name = local(e.name)
    for (const k of Object.keys(e.attrs)) {
      if (!k.includes(':')) continue
      if ((name === 'hlinkClick' || name === 'hlinkHover') && local(k) === 'id') { const r = ctx.source.rels.get(e.attrs[k]); if (r) e.attrs[k] = `link:${e.attrs[k] && r.target ? r.target.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;') : ''}` }
      if (picture && !blip && name === 'blip' && local(k) === 'embed') { blip = true; e.attrs[k] = 'pic:' }
    }
  })
  return el
}

function readProps(cNvPr: XNode | undefined, n: XNode, ctx: ReadContext): ObjectProps {
  const a = cNvPr?.attrs ?? {}, click = child(cNvPr, 'hlinkClick'), rel = ctx.source.rels.get(relId(click, 'id') ?? '')
  return clean({ name: a.name || undefined, alt: a.descr || undefined, altTitle: a.title || undefined, hidden: yes(a.hidden) || undefined, macro: n.attrs.macro || undefined, link: rel?.target ? clean({ target: rel.target, tooltip: click!.attrs.tooltip || undefined }) : undefined })
}
const readTurn = (xfrm: XNode | undefined): Turned => {
  const rot = ((((Number(xfrm?.attrs.rot) || 0) / DEG) % 360) + 360) % 360
  return { ...(rot ? { rot } : {}), ...(yes(xfrm?.attrs.flipH) ? { flipH: true } : {}), ...(yes(xfrm?.attrs.flipV) ? { flipV: true } : {}) }
}

function readAnchor(n: XNode, axes: () => Axes): ObjectAnchor {
  const corner = (c: XNode | undefined) => { const at = (t: string) => Number(child(c, t)?.text) || 0; return clean({ row: at('row'), col: at('col'), dx: at('colOff') / PX || undefined, dy: at('rowOff') / PX || undefined }) }
  const kind = local(n.name), ext = child(n, 'ext')?.attrs, size = { w: px(ext?.cx), h: px(ext?.cy) }
  const to = (box: Box) => rectToAnchor(box, axes().cols, axes().rows, 1).to
  if (kind === 'absoluteAnchor') {
    const pos = child(n, 'pos')?.attrs, at = { x: px(pos?.x), y: px(pos?.y) }
    return { ...rectToAnchor({ ...at, ...size }, axes().cols, axes().rows, 1), ext: size, at }
  }
  const from = corner(child(n, 'from'))
  if (kind === 'oneCellAnchor') { const at = anchorRect({ from, to: from, ext: size } as ObjectAnchor, axes().cols, axes().rows, 1); return { from, to: to(at), ext: size } }
  const a: ObjectAnchor = { from, to: corner(child(n, 'to')) }
  if (n.attrs.editAs === 'oneCell' || n.attrs.editAs === 'absolute') {
    const b = anchorRect(a, axes().cols, axes().rows, 1)
    a.ext = { w: b.w, h: b.h }
    if (n.attrs.editAs === 'absolute') a.at = { x: b.x, y: b.y }
  }
  return a
}

// ---------------------------------------------------------------------------
// formats
// ---------------------------------------------------------------------------

const paint = (holder: XNode | undefined, ph?: string) => {
  const c = colorOf(holder, ph)
  if (c) c.color = c.color.replace(/ (lumOff|satOff|satMod|lumMod):(0|100000)\b/g, (m, k: string, v: string) => ((k.endsWith('Off') ? v === '0' : v === '100000') ? '' : m))
  return c ?? undefined
}

/** Fill of a properties element (or the fill itself in a one-element holder); undefined = says nothing. */
export function readFill(holder: XNode | undefined, ctx: ReadContext, ph?: string, group?: ShapeFill): ShapeFill | undefined {
  for (const k of holder?.children ?? []) {
    const name = local(k.name)
    if (name === 'noFill') return { none: true }
    if (name === 'grpFill') return group ?? { none: true }
    if (name === 'solidFill') return paint(k, ph) ?? { none: true }
    if (name === 'gradFill') {
      const stops = children(child(k, 'gsLst'), 'gs').flatMap((g) => { const c = paint(g, ph); return c ? [{ at: share(g.attrs.pos), ...c }] : [] })
      const lin = child(k, 'lin'), path = child(k, 'path')
      if (!stops.length) return undefined
      if (path) { const r = child(path, 'fillToRect')?.attrs ?? {}, l = share(r.l), t = share(r.t); return { color: stops[0].color, gradient: { stops, path: (['circle', 'rect', 'shape'] as const).find((p) => p === path.attrs.path) ?? 'circle', center: [(l + 1 - share(r.r)) / 2, (t + 1 - share(r.b)) / 2] } } }
      return { color: stops[0].color, gradient: { stops, ...(lin ? { angle: (Number(lin.attrs.ang) || 0) / DEG } : {}) } }
    }
    if (name === 'pattFill') return { color: paint(child(k, 'fgClr'), ph)?.color ?? '#000000', pattern: { name: k.attrs.prst ?? 'ltUpDiag', back: paint(child(k, 'bgClr'), ph)?.color ?? '#FFFFFF' } }
    if (name === 'blipFill') {
      const blip = child(k, 'blip'), src = ctx.source.pictures.get(relId(blip, 'embed') ?? ''), alpha = child(blip, 'alphaModFix')?.attrs.amt
      return src ? clean({ picture: clean({ src, tile: child(k, 'tile') ? true : undefined }), transparency: alpha !== undefined ? 1 - share(alpha) || undefined : undefined }) : { none: true }
    }
  }
  return undefined
}

const HEADS = new Set(['triangle', 'stealth', 'diamond', 'oval', 'arrow'])
const head = (n: XNode | undefined): ArrowHead | undefined => {
  if (!n || !HEADS.has(n.attrs.type ?? '')) return undefined
  const size = (v: string | undefined) => (v === 'sm' || v === 'lg' ? (v as ArrowSize) : undefined)
  return clean({ type: n.attrs.type as ArrowType, width: size(n.attrs.w), length: size(n.attrs.len) })
}
function lineOf(ln: XNode | undefined, ctx: ReadContext, ph?: string): (ShapeLine & { said: boolean }) | undefined {
  if (!ln) return undefined
  const fill = readFill(ln, ctx, ph), dash = child(ln, 'prstDash')?.attrs.val
  const style = dash === 'sysDashDot' ? 'dashDot' : dash === 'sysDashDotDot' ? 'lgDashDotDot' : dash
  return clean({
    said: !!fill, none: fill?.none, color: fill?.none ? undefined : fill?.color, transparency: fill?.transparency, width: ln.attrs.w !== undefined ? points(ln.attrs.w) : undefined,
    dash: style && style !== 'solid' && DASHES.has(style) ? (style as DashStyle) : undefined, cap: (['rnd', 'sq'] as const).find((c) => c === ln.attrs.cap), start: head(child(ln, 'headEnd')), end: head(child(ln, 'tailEnd'))
  })
}
function shadowOf(list: XNode | undefined, ph?: string): ShapeShadow | undefined {
  const outer = child(list, 'outerShdw'), n = outer ?? child(list, 'innerShdw'), c = paint(n, ph)
  if (!n || !c) return undefined
  return clean({ color: c.color, transparency: c.transparency, blur: points(n.attrs.blurRad) || undefined, distance: points(n.attrs.dist) || undefined, angle: (Number(n.attrs.dir) || 0) / DEG || undefined, inner: outer ? undefined : true })
}

function effectsOf(list: XNode | undefined, ph?: string): ShapeEffects {
  const glow = child(list, 'glow'), c = paint(glow, ph), size = points(glow?.attrs.rad), mirror = child(list, 'reflection'), soft = points(child(list, 'softEdge')?.attrs.rad)
  const start = mirror?.attrs.stA === undefined ? 1 : share(mirror.attrs.stA), end = mirror?.attrs.endPos === undefined ? 1 : share(mirror.attrs.endPos)
  return clean({
    shadow: shadowOf(list, ph), glow: c && size ? clean({ color: c.color, transparency: c.transparency, size }) : undefined, softEdge: soft || undefined,
    reflection: mirror ? clean({ transparency: start < 1 ? Math.round((1 - start) * 1e5) / 1e5 : undefined, size: end < 1 ? end : undefined, distance: points(mirror.attrs.dist) || undefined, blur: points(mirror.attrs.blurRad) || undefined }) : undefined
  })
}

/** Fill, line and effects: what the shape says itself, else the theme's format its style names. */
function readFormat(spPr: XNode | undefined, style: XNode | undefined, ctx: ReadContext, group?: ShapeFill): Pick<ShapeDef, 'fill' | 'line' | keyof ShapeEffects> {
  const ref = (tag: string, list: XNode[]) => { const r = child(style, tag), i = Number(r?.attrs.idx) || 0; return { ph: colorOf(r)?.color, format: i > 0 && i <= list.length ? list[i - 1] : undefined } }
  const f = ref('fillRef', ctx.source.theme.fills), l = ref('lnRef', ctx.source.theme.lines), e = ref('effectRef', ctx.source.theme.effects)
  const fill = readFill(spPr, ctx, undefined, group) ?? (f.format && readFill({ name: '', attrs: {}, children: [f.format], text: '' }, ctx, f.ph))
  const own = lineOf(child(spPr, 'ln'), ctx), base = lineOf(l.format, ctx, l.ph)
  let line: ShapeLine | undefined
  if (own || base) {
    const { said: _s, ...o } = own ?? { said: false }, { said: _t, ...b } = base ?? { said: false }
    line = own?.said ? { ...b, none: undefined, color: undefined, transparency: undefined, ...o } : { ...b, ...o }
    // Without a colour from anywhere there is no line.
    if (line.none || !line.color) line = undefined
    else { clean(line); line.width ??= 0.75; if (child(child(spPr, 'ln'), 'prstDash')?.attrs.val === 'solid') delete line.dash }
  }
  const effects = child(spPr, 'effectLst')
  return clean({ fill: fill?.none ? undefined : fill, line, ...(effects ? effectsOf(effects) : effectsOf(child(e.format, 'effectLst'), e.ph)) })
}

// ---------------------------------------------------------------------------
// text
// ---------------------------------------------------------------------------

function readLook(r: XNode | undefined, ctx: ReadContext): TextLook {
  if (!r) return {}
  const a = r.attrs, fill = readFill(r, ctx), face = child(r, 'latin')?.attrs.typeface, ln = lineOf(child(r, 'ln'), ctx), shift = Number(a.baseline) || 0, effects = effectsOf(child(r, 'effectLst'))
  const font = face === '+mj-lt' ? ctx.theme.major : face === '+mn-lt' ? undefined : face
  return clean({
    font: font || undefined, size: a.sz !== undefined ? Number(a.sz) / 100 : undefined, color: fill?.none ? undefined : fill?.color, noFill: fill?.none ? true : undefined, bold: a.b === undefined ? undefined : yes(a.b), italic: a.i === undefined ? undefined : yes(a.i),
    underline: a.u && a.u !== 'none' ? (a.u === 'dbl' || a.u === 'wavyDbl' ? 'double' : 'single') : undefined, strike: a.strike && a.strike !== 'noStrike' ? true : undefined, raise: shift > 0 ? 'super' : shift < 0 ? 'sub' : undefined,
    outline: ln && !ln.none && ln.color ? { color: ln.color, width: ln.width ?? 0.75 } : undefined, shadow: effects.shadow, glow: effects.glow
  })
}
const ALGN: Record<string, TextPara['align']> = { ctr: 'center', r: 'right', just: 'justify', dist: 'justify', thaiDist: 'justify', justLow: 'justify' }
const LETTERS = (n: number) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s }
const roman = (n: number) => { let s = ''; for (const [v, t] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) while (n >= v) { s += t; n -= v } return s }
function numberText(type: string, n: number): string {
  const t = type.startsWith('alphaLc') ? LETTERS(n).toLowerCase() : type.startsWith('alphaUc') ? LETTERS(n) : type.startsWith('romanLc') ? roman(n).toLowerCase() : type.startsWith('romanUc') ? roman(n) : String(n)
  return type.endsWith('ParenBoth') ? `(${t})` : type.endsWith('ParenR') ? `${t})` : type.endsWith('Period') ? `${t}.` : t
}

function warpOf(n: XNode | undefined): TextWarp | undefined {
  const preset = n?.attrs.prst, gd = child(child(n, 'avLst'), 'gd'), adj = /^val (-?\d+)$/.exec(gd?.attrs.fmla ?? '')?.[1]
  return preset && preset !== 'textNoShape' ? clean({ preset, adj: adj !== undefined && /^adj1?$/.test(gd!.attrs.name ?? '') ? share(adj) : undefined }) : undefined
}

/** a:txBody of a shape. The runs and paragraphs are those of the file, one for one (write.ts counts on it). */
export function readText(tx: XNode | undefined, style: XNode | undefined, ctx: ReadContext): ShapeText | undefined {
  if (!tx) return undefined
  const b = child(tx, 'bodyPr'), a = b?.attrs ?? {}, base = child(child(tx, 'lstStyle'), 'lvl1pPr') ?? child(child(tx, 'lstStyle'), 'defPPr')
  const ref = child(style, 'fontRef'), look: TextLook = clean({ color: colorOf(ref)?.color, font: ref?.attrs.idx === 'major' ? ctx.theme.major : undefined, ...readLook(child(base, 'defRPr'), ctx) })
  if (look.color === 'tx1') delete look.color
  const counts: number[] = []
  const paras = children(tx, 'p').map((p): TextPara => {
    const pp = child(p, 'pPr'), at = pp?.attrs ?? {}
    const spc = (t: string) => { const v = child(child(pp, t), 'spcPts')?.attrs.val; return v ? Number(v) / 100 || undefined : undefined }
    const line = child(child(pp, 'lnSpc'), 'spcPct')?.attrs.val, level = Number(at.lvl) || 0, auto = child(pp, 'buAutoNum')
    if (auto) { counts.length = level + 1; counts[level] = (counts[level] ?? (Number(auto.attrs.startAt) || 1) - 1) + 1 } else if (!level) counts.length = 0
    const runs = p.children.flatMap((r): TextRun[] => {
      const k = local(r.name)
      if (k === 'br') return [{ ...readLook(child(r, 'rPr'), ctx), text: '\n' }]
      return k === 'r' || k === 'fld' ? [{ ...readLook(child(r, 'rPr'), ctx), text: child(r, 't')?.text ?? '' }] : []
    })
    const end = readLook(child(p, 'endParaRPr'), ctx)
    return clean({
      runs, align: ALGN[at.algn ?? base?.attrs.algn ?? ''], bullet: child(pp, 'buChar')?.attrs.char ?? (auto ? numberText(auto.attrs.type ?? '', counts[level]) : undefined),
      indent: at.marL !== undefined ? px(at.marL) || undefined : undefined, first: at.indent !== undefined ? px(at.indent) || undefined : undefined, line: line && share(line) !== 1 ? share(line) : undefined, before: spc('spcBef'), after: spc('spcAft'),
      end: !runs.length && Object.keys(end).length ? end : undefined
    })
  })
  const inset = (k: string, auto: number) => (a[k] === undefined ? auto : Math.round(px(a[k]) * 100) / 100), insets: [number, number, number, number] = [inset('lIns', 9.6), inset('tIns', 4.8), inset('rIns', 9.6), inset('bIns', 4.8)]
  const shrink = child(b, 'normAutofit'), scale = shrink?.attrs.fontScale !== undefined ? share(shrink.attrs.fontScale) : 1
  const turn = a.vert === 'vert' || a.vert === 'eaVert' ? 'right' : a.vert === 'vert270' ? 'left' : a.vert && a.vert !== 'horz' ? 'stacked' : undefined
  return clean({
    paras, look: Object.keys(look).length ? look : undefined, anchor: a.anchor === 'ctr' ? 'middle' : a.anchor === 'b' ? 'bottom' : undefined, center: yes(a.anchorCtr) || undefined,
    insets: insets.join() === '9.6,4.8,9.6,4.8' ? undefined : insets, wrap: a.wrap === 'none' ? false : undefined, fit: child(b, 'spAutoFit') ? 'shape' : shrink ? 'text' : undefined, scale: scale !== 1 ? scale : undefined, turn, clip: a.vertOverflow === 'clip' || undefined, warp: warpOf(child(b, 'prstTxWarp'))
  } as ShapeText)
}

// ---------------------------------------------------------------------------
// objects that are only shown
// ---------------------------------------------------------------------------

function readOther(outer: El, n: XNode, ctx: ReadContext): NonNullable<ShapeDef['other']> {
  let uri = '', name = ''
  const names = new Set<string>()
  walk(outer, (e) => { const t = local(e.name); names.add(t); if (t === 'graphicData' && !uri) uri = e.attrs.uri ?? ''; if ((t === 'slicer' || t === 'timeslicer') && e.attrs.name) name = unescapeXml(e.attrs.name) })
  if (uri.includes('diagram')) {
    const data = relId(findAll(n, 'relIds')[0], 'dm'), xml = data && ctx.source.diagrams.get(data), ext = child(child(n, 'xfrm'), 'ext')?.attrs
    const parts = xml ? readDiagram(xml, ctx) : []
    return clean({ what: 'SmartArt', parts: parts.length ? parts : undefined, space: parts.length ? { w: px(ext?.cx), h: px(ext?.cy) } : undefined })
  }
  if (uri.includes('timeslicer')) return { what: name ? `Timeline: ${name}` : 'Timeline' }
  if (uri.includes('slicer')) return { what: name ? `Slicer: ${name}` : 'Slicer' }
  if (uri.includes('chart')) return { what: 'Chart' }
  if (names.has('compatExt')) return { what: 'Control' }
  const shown = elementsOf(outer).map((b) => elementsOf(b)[0]).find((e) => e && local(e.name) === 'pic'), pic = shown && node(shown)
  const src = pic && ctx.source.pictures.get(relId(child(child(pic, 'blipFill'), 'blip'), 'embed') ?? ''), what = names.has('contentPart') ? 'Ink' : names.has('pic') ? 'Picture' : names.has('model3d') ? '3D model' : 'Object'
  if (src) return { what, parts: [{ id: '', kind: 'shape', anchor: NOWHERE, geom: { preset: 'rect' }, inGroup: { x: 0, y: 0, w: 100, h: 100 }, fill: { picture: { src } } }], space: { w: 100, h: 100 } }
  return { what }
}
const NOWHERE: ObjectAnchor = { from: { row: 0, col: 0 }, to: { row: 0, col: 0 } }

/** The shapes Office last drew a SmartArt graphic with. */
function readDiagram(xml: string, ctx: ReadContext): ShapeDef[] {
  let root: XNode
  try { root = parseXml(xml) } catch { return [] }
  const box = (x: XNode | undefined): Box => { const o = child(x, 'off')?.attrs, e = child(x, 'ext')?.attrs; return { x: px(o?.x), y: px(o?.y), w: px(e?.cx), h: px(e?.cy) } }
  return findAll(root, 'sp').flatMap((s) => {
    const spPr = child(s, 'spPr'), style = child(s, 'style'), xfrm = child(spPr, 'xfrm'), text = readText(child(s, 'txBody'), style, ctx), tx = child(s, 'txXfrm')
    const shape: ShapeDef = clean({ id: '', kind: 'shape', anchor: NOWHERE, inGroup: box(xfrm), ...readTurn(xfrm), geom: readGeom(spPr) ?? { preset: 'rect' }, ...readFormat(spPr, style, ctx), text: tx ? undefined : text })
    return tx && text ? [shape, clean({ id: '', kind: 'shape' as const, anchor: NOWHERE, inGroup: box(tx), rot: readTurn(tx).rot, geom: { preset: 'rect' }, text })] : [shape]
  })
}

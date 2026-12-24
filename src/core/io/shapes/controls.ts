/**
 * Form controls in files. One control is told in four places: its shape in the legacy (VML) drawing,
 * a <control> of the worksheet with its properties part (xl/ctrlProps), and a hidden shape of the
 * drawing. Files of Excel 2007 have the first alone. Every place is made from the model here, and
 * what the file had there is kept by merging (preserve/xml.ts merge3).
 */
import { chartColor } from '../../charts/colors'
import type { ThemeColors } from '../../model/theme'
import type { Box, ControlDef, ControlType, ObjectAnchor, ShapeDef, ShapeText } from '../../shapes/types'
import { escapeXml, unescapeXml } from '../ooxml'
import { attr, elementsOf, isEl, kid, local, merge3, parseEl, serialize, textOf, walk, type El } from '../preserve/xml'

const TYPES: Record<ControlType, [prop: string, vml: string]> = {
  checkBox: ['CheckBox', 'Checkbox'], optionButton: ['Radio', 'Radio'], groupBox: ['GBox', 'GBox'], listBox: ['List', 'List'], comboBox: ['Drop', 'Drop'],
  scrollBar: ['Scroll', 'Scroll'], spinner: ['Spin', 'Spin'], label: ['Label', 'Label'], button: ['Button', 'Button']
}
const typeOf = (name: string | undefined): ControlType | undefined => (Object.keys(TYPES) as ControlType[]).find((t) => TYPES[t].some((n) => n.toLowerCase() === name?.toLowerCase()))
const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'

/** What a file says about a control beside the drawing. `state` is what the model did not get a comparison for elsewhere. */
export interface RawControl { n: number; entry?: string; prop?: string; vml?: string; state: string }
export interface ControlSource { n: number; entry?: string; rel?: string; prop?: string; vml?: string }

// ---------------------------------------------------------------------------
// reading
// ---------------------------------------------------------------------------

/** VML shapes that are form controls, by number. */
function vmlControls(xml: string): Map<number, string> {
  const out = new Map<number, string>()
  for (const m of xml.matchAll(/<v:shape\b(?:[^>"']|"[^"]*"|'[^']*')*>[\s\S]*?<\/v:shape>/g)) {
    const type = /ObjectType\s*=\s*["'](\w+)["']/.exec(m[0])?.[1], n = /\bo:spid=["']_x0000_s(\d+)["']/.exec(m[0])?.[1] ?? /\bid=["']_x0000_s(\d+)["']/.exec(m[0])?.[1]
    // One that shows a picture of the file, or cannot be read, stays as it is.
    if (!n || !typeOf(type) || /\b(?:o:relid|r:id)=/.test(m[0])) continue
    const shape = m[0].replace(/<br\b([^>]*?)\/?>(?:\s*<\/br>)?/gi, '<br$1/>')
    try { parseEl(shape); out.set(Number(n), shape) } catch { /* text that is no XML */ }
  }
  return out
}
/** The form controls of a sheet, by the number their shape has. */
export function controlSources(sheetXml: string, vml: ReadonlyMap<string, string>, props: ReadonlyMap<string, string>): Map<number, ControlSource> {
  const out = new Map<number, ControlSource>()
  // The other legacy drawing of a sheet has the pictures of its header.
  const legacy = vml.get(/<(?:[\w.-]+:)?legacyDrawing\s[^>]*?:id="([^"]+)"/.exec(sheetXml)?.[1] ?? '')
  for (const [n, shape] of legacy ? vmlControls(legacy) : []) out.set(n, { n, vml: shape })
  for (const m of sheetXml.matchAll(/<((?:[\w.-]+:)?)control\b[^>]*?(?:\/>|>[\s\S]*?<\/\1control>)/g)) {
    const open = /^<[^>]*>/.exec(m[0])![0], n = Number(/\bshapeId="(\d+)"/.exec(open)?.[1]), rel = /\s[\w.-]+:id="([^"]+)"/.exec(open)?.[1], c = out.get(n), prop = rel && props.get(rel)
    if (!c) continue
    if (!prop || !typeOf(/\bobjectType="(\w+)"/.exec(prop)?.[1])) { out.delete(n); continue }
    Object.assign(c, { entry: m[0], rel, prop })
  }
  return out
}

const flag = (v: string | undefined) => v === '1' || v === 'true' || v === 't' || v === '' || v === 'True'
const FROM_VML: Record<string, string> = { FmlaLink: 'fmlaLink', FmlaRange: 'fmlaRange', Sel: 'sel', Val: 'val', Min: 'min', Max: 'max', Inc: 'inc', Page: 'page', Horiz: 'horiz', DropLines: 'dropLines', SelType: 'selType', MultiSel: 'multiSel', FirstButton: 'firstButton', NoThreeD: 'noThreeD', NoThreeD2: 'noThreeD' }

export interface ReadControl { control: ControlDef; name?: string; macro?: string; hidden?: true; anchor?: ObjectAnchor; text?: ShapeText; noPrint?: true; locked?: false }
export function readControl(src: ControlSource): ReadControl | null {
  const shape = src.vml ? parseEl(src.vml) : undefined, data = kid(shape, 'ClientData'), entry = src.entry ? parseEl(src.entry) : undefined, pr = kid(entry, 'controlPr')
  const a: Record<string, string | undefined> = {}
  if (src.prop) { const p = parseEl(src.prop.replace(/^\s*<\?xml[^>]*\?>\s*/, '')); for (const k of Object.keys(p.attrs)) a[k] = attr(p, k) }
  else {
    a.objectType = data && attr(data, 'ObjectType')
    for (const e of elementsOf(data)) { const k = FROM_VML[local(e.name)]; if (k) a[k] = unescapeXml(textOf(e)).trim() }
    const on = kid(data, 'Checked')
    if (on) a.checked = textOf(on).trim() === '2' ? 'Mixed' : textOf(on).trim() === '0' ? undefined : 'Checked'
  }
  const type = typeOf(a.objectType)
  if (!type) return null
  const num = (k: string) => (a[k] !== undefined && a[k] !== '' && Number.isFinite(Number(a[k])) ? Number(a[k]) : undefined), ranged = type === 'scrollBar' || type === 'spinner', list = type === 'listBox' || type === 'comboBox'
  const multi = a.selType && /^multi$/i.test(a.selType) ? 'multi' : a.selType && /^extend/i.test(a.selType) ? 'extended' : undefined
  const control: ControlDef = {
    type, cell: a.fmlaLink || undefined, range: list ? a.fmlaRange || undefined : undefined,
    checked: type === 'checkBox' || type === 'optionButton' ? (a.checked === 'Checked' ? true : a.checked === 'Mixed' ? 'mixed' : undefined) : undefined,
    selected: list ? num('sel') || undefined : undefined, multi: type === 'listBox' ? multi : undefined, selection: multi && a.multiSel ? a.multiSel.split(/[,\s]+/).map(Number).filter((n) => n > 0) : undefined,
    lines: type === 'comboBox' ? num('dropLines') ?? 8 : undefined, ...(ranged ? { value: num('val') ?? 0, min: num('min') ?? 0, max: num('max') ?? 100, step: num('inc') ?? 1, page: type === 'scrollBar' ? num('page') ?? 10 : undefined } : {}),
    horizontal: a.horiz !== undefined && flag(a.horiz) ? true : undefined, first: a.firstButton !== undefined && flag(a.firstButton) ? true : undefined, flat: a.noThreeD !== undefined && flag(a.noThreeD) ? true : undefined
  }
  for (const k of Object.keys(control) as (keyof ControlDef)[]) if (control[k] === undefined) delete control[k]
  const id = shape && attr(shape, 'id'), name = (entry && attr(entry, 'name')) ?? (id && !/^_x0000_s\d+$/.test(id) ? id.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16))) : undefined)
  const macro = (pr && attr(pr, 'macro')) || unescapeXml(textOf(kid(data, 'FmlaMacro') ?? { name: '', attrs: {}, kids: [] })).trim() || undefined
  const print = (kid(data, 'PrintObject') && !flag(textOf(kid(data, 'PrintObject')!).trim())) || (pr?.attrs.print !== undefined && !flag(pr.attrs.print))
  const unlocked = kid(data, 'Locked') && !flag(textOf(kid(data, 'Locked')!).trim())
  return {
    control, name, macro, ...(/visibility:\s*hidden/.test((shape && attr(shape, 'style')) ?? '') ? { hidden: true as const } : {}), anchor: data && vmlAnchor(data), text: vmlText(shape),
    ...(print ? { noPrint: true as const } : {}), ...(unlocked ? { locked: false as const } : {})
  }
}
function vmlAnchor(data: El): ObjectAnchor | undefined {
  const v = textOf(kid(data, 'Anchor') ?? { name: '', attrs: {}, kids: [] }).split(',').map((s) => Number(s.trim()))
  if (v.length !== 8 || !v.every(Number.isFinite)) return undefined
  const at = (col: number, dx: number, row: number, dy: number) => ({ row, col, ...(dx ? { dx } : {}), ...(dy ? { dy } : {}) })
  return { from: at(v[0], v[1], v[2], v[3]), to: at(v[4], v[5], v[6], v[7]) }
}
/** Placement of a control as VML tells it: the elements say what it does not do. */
export const vmlPlacement = (vml: string): 'moveAndSize' | 'move' | 'free' => (/<x:MoveWithCells\s*\/>/.test(vml) ? 'free' : /<x:SizeWithCells\s*\/>/.test(vml) ? 'move' : 'moveAndSize')
function vmlText(shape: El | undefined): ShapeText | undefined {
  const box = kid(shape, 'textbox'), paras: ShapeText['paras'] = []
  for (const div of elementsOf(box)) {
    const runs: ShapeText['paras'][number]['runs'] = [], align = /text-align:\s*(left|center|right|justify)/.exec(attr(div, 'style') ?? '')?.[1] as 'left' | undefined
    const look = (e: El, l: Record<string, unknown>) => {
      const t = local(e.name).toLowerCase(), next = { ...l }
      if (t === 'br') { runs.push({ text: '\n' }); return }
      if (t === 'font') { const size = Number(attr(e, 'size')), color = attr(e, 'color'); if (attr(e, 'face')) next.font = attr(e, 'face'); if (size) next.size = size / 20; if (/^#[0-9a-f]{6}$/i.test(color ?? '')) next.color = color!.toUpperCase() }
      if (t === 'b') next.bold = true
      if (t === 'i') next.italic = true
      for (const k of e.kids) if (isEl(k)) look(k, next); else { const text = unescapeXml(k).replace(/\s+/g, ' '); if (text.trim() || runs.length) runs.push({ ...next, text }) }
    }
    look(div, {})
    paras.push({ runs, ...(align && align !== 'left' ? { align } : {}) })
  }
  return paras.some((p) => p.runs.length) ? { paras } : undefined
}

// ---------------------------------------------------------------------------
// writing
// ---------------------------------------------------------------------------

/** A control as one of its places tells it. */
export interface ControlNow { s: ShapeDef; n: number; name: string; corners: ObjectAnchor; box: Box; z: number; theme: ThemeColors }
const at = (name: string, v: string | number | undefined | false) => (v === undefined || v === false || v === '' ? '' : ` ${name}="${typeof v === 'number' ? v : escapeXml(v)}"`)
const placement = (a: ObjectAnchor) => ({ move: !a.at, size: !a.ext })

/** The part of its properties (xl/ctrlProps). */
export function propXml({ s }: Pick<ControlNow, 's'>): string {
  const c = s.control!, ranged = c.type === 'scrollBar' || c.type === 'spinner', list = c.type === 'listBox' || c.type === 'comboBox'
  return `<formControlPr xmlns="${NS_X14}" objectType="${TYPES[c.type][0]}"${at('checked', c.checked === true ? 'Checked' : c.checked === 'mixed' ? 'Mixed' : undefined)}${c.type === 'comboBox' ? ` dropLines="${c.lines ?? 8}" dropStyle="combo"` : ''}${ranged || list ? ' dx="22"' : ''}${c.first ? ' firstButton="1"' : ''}${at('fmlaLink', c.cell)}${at('fmlaRange', c.range)}${c.horizontal ? ' horiz="1"' : ''}` +
    (ranged ? `${c.step !== undefined && c.step !== 1 ? ` inc="${c.step}"` : ''}${` max="${c.max ?? 100}"`}${c.min ? ` min="${c.min}"` : ''}${at('page', c.page ?? 10)}` : '') +
    `${['checkBox', 'optionButton', 'label', 'button'].includes(c.type) ? ' lockText="1"' : ''}${c.flat ? ' noThreeD="1"' : ''}${list ? ` sel="${c.selected ?? 0}"` : ''}${c.multi ? ` selType="${c.multi === 'multi' ? 'multi' : 'extend'}"` : ''}${at('multiSel', c.multi && c.selection?.join(', '))}${ranged ? ` val="${c.value ?? 0}"` : list ? ' val="0"' : ''}/>`
}
/** The <control> of the worksheet. */
export function entryXml({ s, n, name, corners }: ControlNow, rid: string): string {
  const { move, size } = placement(s.anchor), end = (t: 'from' | 'to') => `<${t}>${(['col', 'row'] as const).map((k) => `<xdr:${k}>${corners[t][k]}</xdr:${k}><xdr:${k}Off>${Math.round((corners[t][k === 'col' ? 'dx' : 'dy'] ?? 0) * 9525)}</xdr:${k}Off>`).join('')}</${t}>`
  const filled = !!s.fill && !s.fill.none, line = !!s.line && !s.line.none, auto = s.control!.type
  return `<control shapeId="${n}" r:id="${rid}" name="${escapeXml(name)}"><controlPr${s.locked === false ? ' locked="0"' : ''} defaultSize="0"${s.noPrint ? ' print="0"' : ''}${filled || !['listBox', 'groupBox', 'scrollBar', 'spinner'].includes(auto) ? ' autoFill="0"' : ''}${line || auto === 'checkBox' || auto === 'optionButton' ? ' autoLine="0"' : ''} autoPict="0"${at('macro', s.macro)}${at('altText', s.alt)}><anchor${move ? ' moveWithCells="1"' : ''}${move && size ? ' sizeWithCells="1"' : ''}>${end('from')}${end('to')}</anchor></controlPr></control>`
}
const vmlId = (name: string) => [...name].map((c) => (/[A-Za-z0-9_.-]/.test(c) ? c : [...Array(c.length).keys()].map((i) => `_x${c.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0')}_`).join(''))).join('')
function textVml(t: ShapeText | undefined, theme: ThemeColors): string {
  const paras = t?.paras.length ? t.paras : [{ runs: [] }]
  return paras.map((p) => `<div style="text-align:${p.align ?? 'left'}">${p.runs.map((r) => {
    if (r.text === '\n') return '<br/>'
    const v = { ...t?.look, ...r }, b = v.bold ? ['<b>', '</b>'] : ['', ''], i = v.italic ? ['<i>', '</i>'] : ['', '']
    return `<font face="${escapeXml(v.font ?? 'Segoe UI')}" size="${Math.round((v.size ?? 8) * 20)}" color="${v.color ? chartColor(v.color, theme) : 'auto'}">${b[0]}${i[0]}${escapeXml(r.text)}${i[1]}${b[1]}</font>`
  }).join('')}</div>`).join('')
}
/** Its shape in the legacy drawing. */
export function vmlXml({ s, n, name, corners, box, z, theme }: ControlNow): string {
  const c = s.control!, { move, size } = placement(s.anchor), pt = (v: number) => `${Math.round(v * 75) / 100}pt`, worded = ['checkBox', 'optionButton', 'groupBox', 'label', 'button'].includes(c.type), ranged = c.type === 'scrollBar' || c.type === 'spinner', list = c.type === 'listBox' || c.type === 'comboBox'
  const fill = s.fill?.color && !s.fill.none ? chartColor(s.fill.color, theme) : undefined, line = s.line?.color && !s.line.none ? chartColor(s.line.color, theme) : undefined, bare = c.type === 'checkBox' || c.type === 'optionButton'
  const look = c.type === 'button' ? ' o:button="t" fillcolor="buttonFace [67]"' : ranged ? '' : `${fill ? ` fillcolor="${fill}"` : c.type === 'listBox' || c.type === 'groupBox' ? ' fillcolor="window [65]"' : ' filled="f" fillcolor="windowText [64]"'}${line ? ` strokecolor="${line}"${s.line!.width ? ` strokeweight="${s.line!.width}pt"` : ''}` : bare ? ' stroked="f" strokecolor="window [65]" strokeweight="3e-5mm"' : ' strokecolor="windowText [64]"'}`
  const el = (tag: string, v: string | number | undefined | boolean) => (v === undefined || v === false || v === '' ? '' : v === true ? `<x:${tag}/>` : `<x:${tag}>${typeof v === 'number' ? v : escapeXml(v)}</x:${tag}>`)
  const p = [corners.from.col, corners.from.dx ?? 0, corners.from.row, corners.from.dy ?? 0, corners.to.col, corners.to.dx ?? 0, corners.to.row, corners.to.dy ?? 0].map(Math.round)
  const fixed = (c.type !== 'button' && c.type !== 'groupBox' && c.type !== 'listBox' && !ranged) || !!fill
  const data = el('MoveWithCells', !move) + el('SizeWithCells', !move || !size) + el('Anchor', p.join(', ')) + el('Locked', s.locked === false && 'False') + el('PrintObject', s.noPrint && 'False') + (fixed || c.type === 'button' ? el('AutoFill', 'False') : '') + (bare || line ? el('AutoLine', 'False') : '') + el('FmlaMacro', s.macro) +
    (c.type === 'button' ? el('TextHAlign', 'Center') : '') + (bare || c.type === 'button' ? el('TextVAlign', 'Center') : '') + el('Checked', c.checked === true ? 1 : c.checked === 'mixed' ? 2 : undefined) + el('FmlaLink', c.cell) +
    (ranged || list ? el('Val', ranged ? c.value ?? 0 : 0) + el('Min', ranged ? c.min ?? 0 : 0) + el('Max', ranged ? c.max ?? 100 : 0) + el('Inc', ranged ? c.step ?? 1 : 1) + el('Page', ranged ? c.page ?? 10 : 10) + el('Horiz', c.horizontal) + el('Dx', 22) : '') +
    (list ? el('FmlaRange', c.range) + el('Sel', c.selected ?? 0) + el('NoThreeD2', c.flat) + el('SelType', c.multi === 'multi' ? 'Multi' : c.multi ? 'Extend' : 'Single') + el('MultiSel', c.multi && c.selection?.join(', ')) + el('LCT', 'Normal') : el('NoThreeD', c.flat)) + (c.type === 'comboBox' ? el('DropStyle', 'Combo') + el('DropLines', c.lines ?? 8) : '') + el('FirstButton', c.first)
  return `<v:shape id="${vmlId(name)}" o:spid="_x0000_s${n}" type="#_x0000_t201"${at('alt', s.alt)} style="position:absolute;margin-left:${pt(box.x)};margin-top:${pt(box.y)};width:${pt(box.w)};height:${pt(box.h)};z-index:${z}${s.hidden ? ';visibility:hidden' : ''}"${look} o:insetmode="auto">` +
    (c.type === 'button' ? '<v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>' : ranged ? '' : '<v:fill color2="window [65]"/>') + (bare ? '<v:path shadowok="t" strokeok="t" fillok="t"/>' : '') + `<o:lock v:ext="edit" rotation="t"${worded ? '' : ' text="t"'}/>` +
    (worded ? `<v:textbox style="mso-direction-alt:auto" o:singleclick="f">${textVml(s.text, theme)}</v:textbox>` : '') + `<x:ClientData ObjectType="${TYPES[c.type][1]}">${data}</x:ClientData></v:shape>`
}
export const CONTROL_SHAPETYPE = '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>'

const WHOLE = new Set(['textbox'])
/** A place of a control: the file's with what changed since import, or as it is now. */
function placed(raw: string | undefined, was: string | undefined, now: string): El {
  const n = parseEl(now)
  if (!raw || !was) return n
  return merge3(parseEl(raw.replace(/^\s*<\?xml[^>]*\?>\s*/, '')), parseEl(was), n, { atomic: WHOLE })
}
/** All that is written of a control beside its hidden shape in the drawing. */
export function controlParts(raw: RawControl | undefined, now: ControlNow, rid: string): { entry: string; prop: string; vml: string } {
  let was: ControlNow | undefined
  if (raw) {
    const { s, name, corners, box } = JSON.parse(raw.state) as Pick<ControlNow, 's' | 'name' | 'corners' | 'box'>
    // Standing where it stood, it is not placed anew: the file's numbers are finer than ours.
    const same = JSON.stringify(s.anchor) === JSON.stringify(now.s.anchor) && JSON.stringify(s.inGroup) === JSON.stringify(now.s.inGroup)
    was = { s, name, corners: same ? now.corners : corners, box: same ? now.box : { ...box, x: box.x - 1 }, n: raw.n, z: now.z, theme: now.theme }
  }
  const entry = placed(raw?.entry, was && entryXml(was, 'rId'), entryXml(now, 'rId')), prop = placed(raw?.prop, was && propXml(was), propXml(now)), vml = placed(raw?.vml, was && vmlXml(was), vmlXml(now))
  for (const k of Object.keys(entry.attrs)) if (k.includes(':') && local(k) === 'id') entry.attrs[k] = rid
  entry.attrs.shapeId = String(now.n)
  if (/^_x0000_s\d+$/.test(vml.attrs.id ?? '')) vml.attrs.id = `_x0000_s${now.n}`
  else vml.attrs['o:spid'] = `_x0000_s${now.n}`
  // The drawing is one text for all programs: a name used twice would be one shape there.
  walk(vml, (e) => { if (local(e.name) === 'ClientData') for (const k of elementsOf(e)) if (local(k.name) === 'Anchor') k.kids = [textOf(k).trim().replace(/\s+/g, ' ')] })
  return { entry: serialize(entry), prop: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(prop)}`, vml: serialize(vml) }
}
export const controlEntry = (entry: string): string => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14">${entry}</mc:Choice></mc:AlternateContent>`
export const CONTROL_NS = { x14: NS_X14, xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006' }

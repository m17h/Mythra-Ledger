/**
 * Form controls: what they look like and what using them does. As in Excel the linked cell is the
 * truth: a control shows what the cell holds, and using it writes the cell. Pure TS.
 */
import type { CellValue, SheetProps } from '../model/types'
import { chartColor } from '../charts/colors'
import type { LiveData } from './live'
import { kindOfView, slicerHtml } from '../slicers/render'
import { placeAll, type Axes, type Place } from './place'
import { contextOn, esc, parasHtml, shapeHtml, shownText, type ShapeContext } from './render'
import type { ControlDef, ControlType, ShapeDef, ShapeText } from './types'

/** What Excel calls controls of each kind. */
export const CONTROL_NAMES: Record<ControlType, string> = { checkBox: 'Check Box', optionButton: 'Option Button', groupBox: 'Group Box', listBox: 'List Box', comboBox: 'Drop Down', scrollBar: 'Scroll Bar', spinner: 'Spinner', label: 'Label', button: 'Button' }

/** Option buttons work in groups: those inside one group box, and the rest of the sheet. */
export interface OptionPlace { group: string; index: number; size: number; /** The linked cell of the group: that of the first button that has one. */ cell?: string }
export function optionPlaces(p: Pick<SheetProps, 'charts' | 'images' | 'shapes'>, axes: Axes): Record<string, OptionPlace> {
  const placed = placeAll({ charts: [], images: [], shapes: p.shapes }, axes).flatMap((x) => (x.ref.kind === 'shape' && x.ref.obj.control ? [{ s: x.ref.obj, p: x.place }] : []))
  const boxes = placed.filter((x) => x.s.control!.type === 'groupBox'), groups = new Map<string, string[]>()
  for (const { s, p: at } of placed) {
    if (s.control!.type !== 'optionButton') continue
    const x = at.x + at.w / 2, y = at.y + at.h / 2
    const box = boxes.filter((b) => x >= b.p.x && x <= b.p.x + b.p.w && y >= b.p.y && y <= b.p.y + b.p.h).sort((a, b) => a.p.w * a.p.h - b.p.w * b.p.h)[0]?.s.id ?? ''
    groups.set(box, [...(groups.get(box) ?? []), s.id])
  }
  return Object.fromEntries([...groups].flatMap(([group, ids]) => { const cell = ids.map((id) => placed.find((x) => x.s.id === id)!.s.control!.cell).find(Boolean); return ids.map((id, i) => [id, { group, index: i + 1, size: ids.length, ...(cell ? { cell } : {}) }]) }))
}
/** The cell a control is linked to; option buttons share that of their group. */
export const linkedCell = (s: Pick<ShapeDef, 'id' | 'control'>, live: Pick<LiveData, 'options'>): string | undefined => (s.control!.type === 'optionButton' ? live.options[s.id]?.cell : undefined) ?? s.control!.cell

export interface ControlState { checked?: boolean | 'mixed'; selected?: number; value?: number }
/** What a control shows now. */
export function controlState(s: Pick<ShapeDef, 'id' | 'control'>, live: LiveData): ControlState {
  const c = s.control!, cell = linkedCell(s, live), linked = cell !== undefined && cell in live.values, v = linked ? live.values[cell] : undefined, n = typeof v === 'number' ? v : typeof v === 'boolean' ? Number(v) : v === null || v === undefined || v === '' ? 0 : Number(v)
  if (c.type === 'checkBox') return { checked: !linked ? c.checked ?? false : typeof v === 'object' && v !== null ? 'mixed' : typeof v === 'string' ? /^true$/i.test(v) : !!v }
  if (c.type === 'optionButton') return { checked: linked ? Math.trunc(n) === live.options[s.id]?.index : c.checked === true }
  if (c.type === 'listBox' || c.type === 'comboBox') return { selected: linked ? Math.max(0, Math.trunc(n) || 0) : c.selected ?? 0 }
  if (c.type === 'scrollBar' || c.type === 'spinner') { const { min, max } = limits(c); return { value: Math.max(min, Math.min(max, linked && Number.isFinite(n) ? Math.trunc(n) : c.value ?? min)) } }
  return {}
}
export const limits = (c: ControlDef): { min: number; max: number; step: number; page: number } => ({ min: c.min ?? 0, max: c.max ?? (c.type === 'spinner' ? 30000 : 100), step: c.step ?? 1, page: c.page ?? 10 })

/** The change using a control makes: the value for its cell, and what the control keeps itself. */
export type ControlAct = { part: 'press' } | { part: 'pick'; index: number } | { part: 'set'; value: number }
export function useControl(s: ShapeDef, live: LiveData, act: ControlAct): { cell?: CellValue; set: Partial<ControlDef> } | null {
  const c = s.control!, now = controlState(s, live)
  if (c.type === 'checkBox' && act.part === 'press') { const on = now.checked !== true; return { cell: on, set: { checked: on } } }
  if (c.type === 'optionButton' && act.part === 'press') return { cell: live.options[s.id]?.index ?? 1, set: { checked: true } }
  if ((c.type === 'listBox' || c.type === 'comboBox') && act.part === 'pick') {
    if (c.multi && c.type === 'listBox') {
      // Several can be chosen; as in Excel the linked cell then says nothing.
      const chosen = new Set(c.selection ?? (c.selected ? [c.selected] : []))
      if (chosen.has(act.index)) chosen.delete(act.index)
      else chosen.add(act.index)
      return { set: { selection: [...chosen].sort((a, b) => a - b) } }
    }
    return { cell: act.index, set: { selected: act.index } }
  }
  if ((c.type === 'scrollBar' || c.type === 'spinner') && act.part === 'set') { const { min, max } = limits(c), v = Math.max(min, Math.min(max, Math.round(act.value))); return { cell: v, set: { value: v } } }
  return null
}

// ---------------------------------------------------------------------------
// looks
// ---------------------------------------------------------------------------

/** Edge length of the arrows of scroll bars and combo boxes. */
export const CONTROL_ARROW = 17
export const CONTROL_ROW = 15
const FACE = '#F0F0F0', EDGE = '#ABABAB', INK = '#1F1F1F', ON = '#0F6CBD'
const box = (css: string, inner = '', part?: string) => `<div${part ? ` data-part="${part}"` : ''} style="position:absolute;box-sizing:border-box;${css}">${inner}</div>`
function arrow(dir: 'up' | 'down' | 'left' | 'right', w: number, h: number): string {
  const s = Math.max(2, Math.min(4, w / 4, h / 4)), cx = w / 2, cy = h / 2
  const p = { up: [[-s, s / 2], [s, s / 2], [0, -s / 2]], down: [[-s, -s / 2], [s, -s / 2], [0, s / 2]], left: [[s / 2, -s], [s / 2, s], [-s / 2, 0]], right: [[-s / 2, -s], [-s / 2, s], [s / 2, 0]] }[dir]
  return `<svg width="${w}" height="${h}" style="position:absolute;left:-1px;top:-1px"><path d="M${p.map(([x, y]) => `${cx + x} ${cy + y}`).join('L')}Z" fill="${INK}"/></svg>`
}
const button = (dir: Parameters<typeof arrow>[0], x: number, y: number, w: number, h: number, part: string) => box(`left:${x}px;top:${y}px;width:${w}px;height:${h}px;background:${FACE};border:1px solid ${EDGE}`, arrow(dir, w, h), part)

/** Where the handle of a scroll bar is: start and length along the track, px. */
export function thumbOf(c: ControlDef, value: number, length: number): { track: number; at: number; size: number } {
  const { min, max, page } = limits(c), end = Math.min(CONTROL_ARROW, length / 2), track = Math.max(0, length - 2 * end), span = Math.max(1, max - min)
  const size = Math.min(track, Math.max(9, (track * page) / (span + page)))
  return { track, at: end + ((track - size) * (value - min)) / span, size }
}

const DEFAULT_TEXT: ShapeText = { paras: [], look: { size: 8, font: 'Segoe UI', color: '#000000' } }
const caption = (s: ShapeDef, ctx: ShapeContext): string => { const t = shownText(s, ctx); return t ? parasHtml({ ...t, look: { ...DEFAULT_TEXT.look, ...t.look } }, ctx) : '' }

export function controlHtml(s: ShapeDef, w: number, h: number, ctx: ShapeContext, live: LiveData): string {
  const c = s.control!, st = controlState(s, live), text = caption(s, c.type === 'button' ? { ...ctx, onSheet: false } : contextOn(s, ctx))
  const fill = s.fill?.color && !s.fill.none ? `background:${chartColor(s.fill.color, ctx.theme)};` : '', line = s.line?.color && !s.line.none ? `border:${Math.max(1, (s.line.width ?? 0.75) * 4 / 3)}px solid ${chartColor(s.line.color, ctx.theme)};` : ''
  const font = "font:10.67px/1.2 'Segoe UI',sans-serif;color:#000;", over = s.fill?.color && !s.fill.none ? '' : 'color:var(--shape-ink,#000);'
  if (c.type === 'checkBox' || c.type === 'optionButton') {
    const round = c.type === 'optionButton', on = st.checked === true
    const mark = round ? (on ? `<circle cx="6.5" cy="6.5" r="3.2" fill="#fff"/>` : '') : on ? '<path d="M3 6.8L5.4 9.2L10 4.2" fill="none" stroke="#fff" stroke-width="1.5"/>' : st.checked === 'mixed' ? '<rect x="3.5" y="3.5" width="6" height="6" fill="#0F6CBD"/>' : ''
    const face = round ? `<circle cx="6.5" cy="6.5" r="6" fill="${on ? ON : '#fff'}" stroke="${on ? ON : '#5C5C5C'}"/>` : `<rect x=".5" y=".5" width="12" height="12" rx="1.5" fill="${on ? ON : '#fff'}" stroke="${on ? ON : '#5C5C5C'}"/>`
    return box(`inset:0;${fill}${line}${font}${over}display:flex;align-items:center;overflow:hidden;gap:4px;padding:0 3px`, `<svg width="13" height="13" style="flex:none">${face}${mark}</svg><div style="min-width:0;white-space:pre-wrap">${text}</div>`, 'press')
  }
  if (c.type === 'button') return box(`inset:0;${font}display:flex;flex-direction:column;justify-content:center;text-align:center;overflow:hidden;padding:3px;background:${FACE};border:1px solid ${EDGE};border-radius:3px;white-space:pre-wrap`, text, 'press')
  if (c.type === 'label') return box(`inset:0;${fill}${line}${font}${over}overflow:hidden;padding:2px 3px;white-space:pre-wrap`, text)
  if (c.type === 'groupBox') return box(`inset:7px 0 0 0;border:1px solid ${EDGE}`) + box(`left:8px;top:0;max-width:${Math.max(0, w - 16)}px;overflow:hidden;${font}${over}background:var(--shape-paper,#fff);padding:0 3px;white-space:pre`, text)
  if (c.type === 'comboBox') {
    const item = st.selected ? live.lists[c.range ?? '']?.[st.selected - 1] ?? '' : '', bw = Math.min(CONTROL_ARROW, w / 2)
    return box(`inset:0;${font}background:#fff;border:1px solid ${EDGE};display:flex;align-items:center;padding:0 ${bw + 2}px 0 4px;overflow:hidden;white-space:pre`, esc(item), 'drop') + button('down', w - bw, 0, bw, h, 'drop')
  }
  if (c.type === 'listBox') {
    const items = live.lists[c.range ?? ''] ?? [], chosen = new Set(c.multi ? c.selection ?? [] : [st.selected])
    const rows = items.map((t, i) => `<div data-part="item:${i + 1}" style="height:${CONTROL_ROW}px;line-height:${CONTROL_ROW}px;padding:0 4px;overflow:hidden;${chosen.has(i + 1) ? 'background:#CCE4F7;' : ''}">${esc(t) || '&nbsp;'}</div>`).join('')
    return box(`inset:0;${font}background:#fff;border:1px solid ${EDGE};overflow:hidden auto;white-space:pre`, rows, 'list')
  }
  const { min, max } = limits(c)
  if (c.type === 'spinner') return c.horizontal ? button('left', 0, 0, w / 2, h, 'down') + button('right', w / 2, 0, w / 2, h, 'up') : button('up', 0, 0, w, h / 2, 'up') + button('down', 0, h / 2, w, h / 2, 'down')
  const across = !!c.horizontal, length = across ? w : h, t = thumbOf(c, st.value ?? min, length), end = Math.min(CONTROL_ARROW, length / 2)
  const thumb = max > min && t.track > 12 ? box(across ? `left:${t.at}px;top:1px;bottom:1px;width:${t.size}px;background:#C2C2C2` : `top:${t.at}px;left:1px;right:1px;height:${t.size}px;background:#C2C2C2`, '', 'thumb') : ''
  return box(`inset:0;background:#FAFAFA;border:1px solid ${EDGE}`, '', 'track') + thumb + (across ? button('left', 0, 0, end, h, 'down') + button('right', w - end, 0, end, h, 'up') : button('up', 0, 0, w, end, 'down') + button('down', 0, h - end, w, end, 'up'))
}

/** Any object of SheetProps.shapes. */
export const objectHtml = (s: ShapeDef, p: Pick<Place, 'w' | 'h' | 'flipH' | 'flipV'>, ctx: ShapeContext, live: LiveData): string => (s.kind === 'control' && s.control ? controlHtml(s, p.w, p.h, ctx, live) : s.slicer ? slicerHtml(kindOfView(s.slicer), s.slicer, live.slicers?.[s.slicer.cache], p.w, p.h, ctx) : shapeHtml(s, p.w, p.h, ctx, p))

/** A new control, as Excel makes it: caption and what else it starts with. */
export function newControl(type: ControlType): Pick<ShapeDef, 'kind' | 'control' | 'text'> & { w: number; h: number } {
  const text = (t: string): ShapeText => ({ paras: [{ runs: [{ text: t, font: 'Segoe UI', size: 8, color: '#000000' }] }], anchor: 'middle', insets: [2.9, 1.9, 0, 1.9] })
  const base = { kind: 'control' as const }
  switch (type) {
    case 'checkBox': return { ...base, control: { type, flat: true }, text: text('Check Box'), w: 96, h: 24 }
    case 'optionButton': return { ...base, control: { type, flat: true }, text: text('Option Button'), w: 104, h: 24 }
    case 'groupBox': return { ...base, control: { type, flat: true }, text: { ...text('Group Box'), anchor: undefined }, w: 180, h: 96 }
    case 'label': return { ...base, control: { type }, text: { ...text('Label'), anchor: undefined }, w: 72, h: 24 }
    case 'button': return { ...base, control: { type }, text: { paras: [{ align: 'center', runs: [{ text: 'Button', size: 11, color: '#000000' }] }], anchor: 'middle', insets: [2.9, 2.9, 2.9, 2.9] }, w: 96, h: 32 }
    case 'listBox': return { ...base, control: { type, flat: true }, w: 120, h: 96 }
    case 'comboBox': return { ...base, control: { type, flat: true, lines: 8 }, w: 120, h: 24 }
    case 'scrollBar': return { ...base, control: { type, min: 0, max: 100, step: 1, page: 10, value: 0 }, w: 20, h: 144 }
    case 'spinner': return { ...base, control: { type, min: 0, max: 30000, step: 1, value: 0 }, w: 20, h: 36 }
  }
}

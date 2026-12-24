/**
 * What slicers and timelines look like. The window draws the same pieces as print, only that it
 * scrolls them and draws no more than what shows. Pure TS: HTML as text, px at zoom 1. `data-part`
 * says what a click means: item:<n>, multi, clear, level, unit:<n>, from, to.
 */
import type { ThemeColors } from '../model/theme'
import { dateToSerial, serialToParts } from '../model/dates'
import { cssFont, esc } from '../shapes/render'
import { lookColor, slicerLooks, type SlicerLooks } from './looks'
import type { SlicerData, SlicerItem } from './state'
import { SLICER_ROW, type SlicerLook, type SlicerStyle, type SlicerView, type TimelineLevel } from './types'

export interface SlicerPaint { theme: ThemeColors; font?: string; styles?: readonly SlicerStyle[]; /** Behind it is the sheet, which can be dark. */ onSheet?: boolean }
export interface Rect { x: number; y: number; w: number; h: number }

const r2 = (n: number) => Math.round(n * 100) / 100
const at = (r: Rect) => `position:absolute;box-sizing:border-box;left:${r2(r.x)}px;top:${r2(r.y)}px;width:${r2(r.w)}px;height:${r2(r.h)}px;`
const CLIP = 'overflow:hidden;white-space:nowrap;text-overflow:ellipsis;'

function css(l: SlicerLook | undefined, p: SlicerPaint, border = true): string {
  if (!l) return ''
  const fill = lookColor(l.fill, p.theme, p.onSheet), line = border ? lookColor(l.border, p.theme, p.onSheet) : undefined, color = lookColor(l.color, p.theme, p.onSheet)
  return `${fill ? `background:${fill};` : ''}${line ? `border:1px solid ${line};` : ''}${color ? `color:${color};` : ''}${l.bold ? 'font-weight:700;' : ''}${l.italic ? 'font-style:italic;' : ''}${l.font?.name ? `font-family:${cssFont(l.font.name)},sans-serif;` : ''}${l.font?.size ? `font-size:${r2((l.font.size * 96) / 72)}px;` : ''}`
}
const looksOf = (kind: 'slicer' | 'timeline', v: SlicerView, p: SlicerPaint): SlicerLooks => slicerLooks(kind, v.style, p.styles)
/** Timelines always say their level. */
export const kindOfView = (v: SlicerView): 'slicer' | 'timeline' => (v.level ? 'timeline' : 'slicer')
export const captionOf = (v: SlicerView, d: Pick<SlicerData, 'title'>): string => v.caption ?? d.title

export const SLICER_PAD = 6
const HEAD = 26, GAP = 2
export const headHeight = (v: SlicerView): number => (v.header === false ? 0 : HEAD)

/** The box around everything: CSS for the element that fills the object. */
export const faceCss = (kind: 'slicer' | 'timeline', v: SlicerView, p: SlicerPaint): string =>
  `position:absolute;inset:0;box-sizing:border-box;overflow:hidden;font:14.67px/1.2 ${cssFont(p.font ?? 'Calibri')},Carlito,'Segoe UI',sans-serif;${css(looksOf(kind, v, p).whole, p)}`

const svg = (inner: string) => `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" style="display:block">${inner}</svg>`
const MULTI = svg('<path d="M1.5 3.5l1.3 1.3 2-2.3M1.5 8.5l1.3 1.3 2-2.3M1.5 13.5l1.3 1.3 2-2.3M7.5 4h7M7.5 9h7M7.5 14h7" stroke-width="1.2"/>')
const CLEAR = svg('<path d="M1.5 2h11L8.6 7v6l-2.7-1.6V7z" stroke-width="1.2" stroke-linejoin="round"/><path d="M10.5 10.5l4 4m0-4l-4 4" stroke="#C42B1C" stroke-width="1.5"/>')

export function headHtml(kind: 'slicer' | 'timeline', v: SlicerView, d: SlicerData, w: number, p: SlicerPaint, multi?: boolean): string {
  if (v.header === false) return ''
  const l = looksOf(kind, v, p).header, button = (part: string, icon: string, title: string, on: boolean, off = false) =>
    `<div data-part="${part}" role="button" aria-label="${title}" title="${title}"${part === 'multi' ? ` aria-pressed="${on}"` : ''}${off ? ' aria-disabled="true"' : ''} style="flex:none;width:20px;height:20px;display:grid;place-items:center;border-radius:2px;${on ? 'background:rgba(127,127,127,.35);' : ''}${off ? 'opacity:.35;' : ''}">${icon}</div>`
  return `<div data-part="head" style="${at({ x: 0, y: 0, w: w - 2, h: HEAD })}display:flex;align-items:center;gap:2px;padding:0 4px 0 ${SLICER_PAD + 1}px;${css(l, p, false)}${l?.border ? `border-bottom:1px solid ${lookColor(l.border, p.theme, p.onSheet)};` : ''}">` +
    `<div style="flex:1;min-width:0;${CLIP}">${esc(captionOf(v, d))}</div>${kind === 'slicer' ? button('multi', MULTI, 'Multi-Select (Alt+S)', !!multi) : ''}${button('clear', CLEAR, 'Clear Filter (Alt+C)', false, !d.filtered)}</div>`
}

// ---------------------------------------------------------------------------
// slicers
// ---------------------------------------------------------------------------

export interface SlicerGrid { box: Rect; cols: number; cellW: number; rowH: number; /** Height of all rows. */ total: number }
/** `bar`: width of the scroll bar, when there is one. */
export function slicerGrid(v: SlicerView, count: number, w: number, h: number, bar = 0): SlicerGrid {
  const top = headHeight(v) + (v.header === false ? SLICER_PAD : 4), box = { x: SLICER_PAD, y: top, w: Math.max(8, w - 2 * SLICER_PAD - 2), h: Math.max(8, h - top - SLICER_PAD - 2) }
  const cols = Math.max(1, v.columns ?? 1), rowH = v.rowHeight ?? SLICER_ROW, total = Math.max(0, Math.ceil(count / cols) * (rowH + GAP) - GAP)
  const room = box.w - (total > box.h ? bar : 0)
  return { box, cols, rowH, total, cellW: Math.max(4, (room - (cols - 1) * GAP) / cols) }
}
/** Rows [from, to) of the grid that show between two heights. */
export const gridRows = (g: SlicerGrid, top: number, height: number): [number, number] => [Math.max(0, Math.floor(top / (g.rowH + GAP))), Math.ceil((top + height) / (g.rowH + GAP))]
/** Item under a point inside the scrolled area. */
export const itemAt = (g: SlicerGrid, x: number, y: number, count: number): number => {
  const col = Math.max(0, Math.min(g.cols - 1, Math.floor(x / (g.cellW + GAP)))), row = Math.max(0, Math.floor(y / (g.rowH + GAP)))
  return Math.max(0, Math.min(count - 1, row * g.cols + col))
}
export const rowTop = (g: SlicerGrid, index: number): number => Math.floor(index / g.cols) * (g.rowH + GAP)

export function itemsHtml(v: SlicerView, items: readonly SlicerItem[], g: SlicerGrid, rows: [number, number], p: SlicerPaint, more?: { id?: string; active?: number }): string {
  const l = looksOf('slicer', v, p), look = { onData: css(l.onData, p), offData: css(l.offData, p), onNone: css(l.onNone, p), offNone: css(l.offNone, p) }
  let out = ''
  for (let i = rows[0] * g.cols; i < Math.min(items.length, rows[1] * g.cols); i++) {
    const x = items[i], row = Math.floor(i / g.cols)
    const box = at({ x: (i % g.cols) * (g.cellW + GAP), y: row * (g.rowH + GAP), w: g.cellW, h: g.rowH })
    out += `<div data-part="item:${i}"${more?.id ? ` id="${more.id}-${i}"` : ''} role="option" aria-selected="${x.on}" aria-posinset="${i + 1}" aria-setsize="${items.length}" aria-label="${esc(x.text)}${x.data ? '' : ', no data'}" title="${esc(x.text)}"${more?.active === i ? ' class="active"' : ''} style="${box}display:flex;align-items:center;padding:0 5px;${look[x.data ? (x.on ? 'onData' : 'offData') : x.on ? 'onNone' : 'offNone']}"><div style="min-width:0;${CLIP}">${esc(x.text) || '&nbsp;'}</div></div>`
  }
  return out
}

// ---------------------------------------------------------------------------
// timelines
// ---------------------------------------------------------------------------

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
export const LEVEL_NAMES: Record<TimelineLevel, string> = { years: 'YEARS', quarters: 'QUARTERS', months: 'MONTHS', days: 'DAYS' }
const UNIT: Record<TimelineLevel, number> = { years: 54, quarters: 54, months: 40, days: 26 }
const PER: Record<TimelineLevel, number> = { years: 1, quarters: 4, months: 12, days: 0 }

/** The stretches a level cuts the data's years into, counted from 0. */
export class Units {
  readonly count: number
  private readonly year0: number
  constructor(readonly level: TimelineLevel, private readonly line: { min: number; max: number }) {
    this.year0 = serialToParts(line.min).year
    this.count = level === 'days' ? line.max - line.min + 1 : (serialToParts(line.max).year - this.year0 + 1) * PER[level]
  }
  of(day: number): number {
    if (this.level === 'days') return Math.max(0, Math.min(this.count - 1, Math.floor(day) - this.line.min))
    const p = serialToParts(day), per = PER[this.level]
    return Math.max(0, Math.min(this.count - 1, (p.year - this.year0) * per + Math.floor(((p.month - 1) * per) / 12)))
  }
  start(i: number): number {
    if (this.level === 'days') return this.line.min + i
    const per = PER[this.level]
    return dateToSerial(this.year0 + Math.floor(i / per), ((i % per) * 12) / per + 1, 1)
  }
  end(i: number): number { return this.start(i + 1) - 1 }
}

const quarter = (m: number) => `Q${Math.floor((m - 1) / 3) + 1}`
/** "Feb - Dec 2023", "All Periods". */
export function periodText(level: TimelineLevel, d: SlicerData): string {
  const l = d.line
  if (!l || l.from === undefined || l.to === undefined) return d.other ? 'Filtered' : 'All Periods'
  const a = serialToParts(l.from), b = serialToParts(l.to)
  const name = (p: { month: number; day: number }) => (level === 'years' ? '' : level === 'quarters' ? quarter(p.month) : level === 'months' ? MONTHS[p.month - 1] : `${MONTHS[p.month - 1]} ${p.day}`)
  const full = (p: typeof a) => `${name(p)} ${p.year}`.trim()
  if (full(a) === full(b)) return full(a)
  return a.year === b.year ? `${name(a)} - ${name(b)} ${b.year}` : `${full(a)} - ${full(b)}`
}

export interface TimelineGrid { units: Units; unit: number; /** The part that scrolls. */ box: Rect; total: number; /** Heights inside it. */ upper: number; lower: number; block: number; blockH: number; /** Where the line with the selection and the level is. */ line: number }
export function timelineGrid(v: SlicerView, d: SlicerData, w: number, h: number): TimelineGrid | null {
  if (!d.line) return null
  const level = v.level ?? 'months', units = new Units(level, d.line), labels = v.selectionLabel !== false || v.levelLabel !== false
  const line = headHeight(v) + 2, y = line + (labels ? 20 : 2), box = { x: SLICER_PAD, y, w: Math.max(8, w - 2 * SLICER_PAD - 2), h: Math.max(20, h - y - 5) }
  const upper = level === 'years' ? 0 : 17
  return { units, unit: UNIT[level], box, total: units.count * UNIT[level], upper, lower: 17, block: upper + 19, blockH: Math.max(8, Math.min(22, box.h - upper - 19 - (v.scrollbar === false ? 2 : 16))), line }
}
/** Where it starts to show: the place kept, or the selection, or the end of the data. */
export function timelineStart(v: SlicerView, d: SlicerData, g: TimelineGrid): number {
  const at = v.scroll ?? d.line?.from
  return Math.max(0, Math.min(g.total - g.box.w, at === undefined ? 0 : g.units.of(at) * g.unit))
}

/** Line with the selection and the level. */
export function periodHtml(v: SlicerView, d: SlicerData, g: TimelineGrid, w: number, p: SlicerPaint, onScreen = true): string {
  const l = looksOf('timeline', v, p), level = v.level ?? 'months'
  const box = at({ x: SLICER_PAD, y: g.line, w: w - 2 * SLICER_PAD - 2, h: 18 })
  return `<div style="${box}display:flex;align-items:center;font-size:12px"><div data-part="period" style="flex:1;min-width:0;${CLIP}${css(l.selection, p, false)}">${v.selectionLabel === false ? '' : esc(periodText(level, d))}</div>` +
    (v.levelLabel === false ? '' : `<div data-part="level" role="button" aria-haspopup="menu" aria-label="Time level: ${LEVEL_NAMES[level].toLowerCase()}" style="flex:none;font-size:11px;padding:1px 3px;${css(l.level, p, false)}">${LEVEL_NAMES[level]}${onScreen ? ' ▾' : ''}</div>`) + '</div>'
}

/** Everything that scrolls, between two places px. */
export function unitsHtml(v: SlicerView, d: SlicerData, g: TimelineGrid, from: number, to: number, p: SlicerPaint, more?: { id?: string; active?: number }): string {
  const l = looksOf('timeline', v, p), { units, unit } = g, level = units.level, a = Math.max(0, Math.floor(from / unit)), b = Math.min(units.count, Math.ceil(to / unit))
  const line = d.line!, on: [number, number] | null = line.from !== undefined && line.to !== undefined && line.to >= line.min && line.from <= line.max ? [units.of(line.from), units.of(line.to)] : null
  const c1 = css(l.period1, p, false), c2 = css(l.period2, p, false), blockOn = css(l.blockOn, p, false), blockOff = css(l.blockOff, p, false), space = lookColor(l.blockSpace?.fill, p.theme, p.onSheet)
  let out = ''
  // The names above belong to several units: from the first one that reaches into view.
  const head = (i: number): string => { const x = serialToParts(units.start(i)); return level === 'days' ? `${MONTHS[x.month - 1].toUpperCase()} ${x.year}` : String(x.year) }
  if (level !== 'years') for (let i = a; i < b;) {
    let first = i, end = i + 1
    const text = head(i)
    while (first > 0 && head(first - 1) === text) first--
    while (end < units.count && head(end) === text) end++
    out += `<div aria-hidden="true" style="${at({ x: first * unit, y: 0, w: (end - first) * unit, h: g.upper })}font-size:11px;"><span style="position:sticky;left:0;padding:0 3px;white-space:nowrap;${c1}">${text}</span></div>`
    i = end
  }
  for (let i = a; i < b; i++) {
    const x = serialToParts(units.start(i)), chosen = !!on && i >= on[0] && i <= on[1]
    const text = level === 'years' ? String(x.year) : level === 'quarters' ? quarter(x.month) : level === 'months' ? MONTHS[x.month - 1].toUpperCase() : String(x.day)
    const name = level === 'years' ? text : level === 'quarters' ? `${text} ${x.year}` : level === 'months' ? `${MONTHS[x.month - 1]} ${x.year}` : `${MONTHS[x.month - 1]} ${x.day} ${x.year}`
    out += `<div aria-hidden="true" style="${at({ x: i * unit, y: g.upper, w: unit, h: g.lower })}font-size:10.5px;text-align:center;${c2}">${text}</div>` +
      `<div data-part="unit:${i}"${more?.id ? ` id="${more.id}-${i}"` : ''} role="option" aria-selected="${!on || chosen}" aria-label="${name}" title="${name}"${more?.active === i ? ' class="active"' : ''} style="${at({ x: i * unit, y: g.block, w: unit, h: g.blockH })}${chosen || !on ? blockOn : blockOff}${i > a || i > 0 ? `border-left:1px solid ${chosen && on && i > on[0] && space ? space : 'var(--shape-paper,#fff)'};` : ''}"></div>`
  }
  if (on) for (const [part, x] of [['from', on[0] * unit], ['to', (on[1] + 1) * unit]] as const) {
    if (x < from - 12 || x > to + 12) continue
    const col = lookColor(l.blockOn?.fill, p.theme, p.onSheet) ?? '#808080'
    out += `<div data-part="${part}" aria-hidden="true" style="${at({ x: x - (part === 'from' ? 1 : 7), y: g.block - 2, w: 8, h: g.blockH + 4 })}background:#fff;border:1.5px solid ${col};border-radius:2px;cursor:ew-resize"></div>`
  }
  return out
}

/** Why there is nothing to choose. */
export const offHtml = (d: SlicerData, v: SlicerView, w: number, p: SlicerPaint, kind: 'slicer' | 'timeline'): string =>
  `<div style="position:absolute;left:${SLICER_PAD}px;top:${headHeight(v) + 6}px;width:${r2(w - 2 * SLICER_PAD - 2)}px;font-size:12px;${css(looksOf(kind, v, p).offNone ?? looksOf(kind, v, p).period1, p, false)}">${esc(d.off ?? '')}</div>`

/** A whole slicer or timeline as it is printed. */
export function slicerHtml(kind: 'slicer' | 'timeline', v: SlicerView, d: SlicerData | undefined, w: number, h: number, p: SlicerPaint): string {
  const data = d ?? { title: '', filtered: false, items: [] }
  let body = headHtml(kind, v, data, w, p)
  const clip = (r: Rect, dx: number, inner: string) => `<div style="${at(r)}overflow:hidden"><div style="position:absolute;left:${r2(-dx)}px;top:0">${inner}</div></div>`
  if (kind === 'timeline') {
    const g = timelineGrid(v, data, w, h)
    if (g) { const x = timelineStart(v, data, g); body += periodHtml(v, data, g, w, p, false) + clip(g.box, x, unitsHtml(v, data, g, x, x + g.box.w, p)) } else body += offHtml(data, v, w, p, kind)
  } else if (!data.items.length && data.off) body += offHtml(data, v, w, p, kind)
  else { const g = slicerGrid(v, data.items.length, w, h); body += clip(g.box, 0, itemsHtml(v, data.items, g, gridRows(g, 0, g.box.h), p)) }
  return `<div class="slicer" style="${faceCss(kind, v, p)}">${body}</div>`
}

/**
 * Axes of charts with an x and a y direction: where they stand, their labels, ticks, gridlines,
 * titles, and the room all that needs around the plot area. A value axis has a scale; a category
 * axis has slots (one per category, or per day / month / year on a date axis).
 */
import { dateToSerial, serialToParts } from '../model/dates'
import type { ChartData } from './data'
import { ellipsize, fmtNum, LABEL_SIZE, maxOf, r1, textWidth, wrap, type Box, type Painter, type Paint, type TextStyle } from './shapes'
import { project, type AxisScale } from './scale'
import type { AxisFormat, AxisId, DateUnit, DisplayUnits, TickMark } from './types'

export const AXIS_LABEL: Record<AxisId, string> = { cat: 'Horizontal axis', val: 'Vertical axis', cat2: 'Secondary horizontal axis', val2: 'Secondary vertical axis' }
export const UNITS: Record<DisplayUnits, { by: number; label: string }> = {
  hundreds: { by: 1e2, label: 'Hundreds' }, thousands: { by: 1e3, label: 'Thousands' }, tenThousands: { by: 1e4, label: '×10000' }, hundredThousands: { by: 1e5, label: '×100000' }, millions: { by: 1e6, label: 'Millions' },
  tenMillions: { by: 1e7, label: '×10000000' }, hundredMillions: { by: 1e8, label: '×100000000' }, billions: { by: 1e9, label: 'Billions' }, trillions: { by: 1e12, label: 'Trillions' }
}
export const unitOf = (f: AxisFormat): { by: number; label: string } | null =>
  !f.displayUnits ? null : typeof f.displayUnits === 'number' ? { by: f.displayUnits, label: `×${f.displayUnits}` } : UNITS[f.displayUnits]

export interface Axis {
  id: AxisId
  f: AxisFormat
  /** The axis line runs from left to right. */
  runsX: boolean
  scale?: AxisScale
  /** Categories: number of slots and what is written at which. */
  slots: number
  between: boolean
  marks: { u: number; text: string }[]
  /** Outer levels of the categories: where each group starts. */
  outer: { from: number; to: number; text: string }[][]
  st: TextStyle
  rot: number
  wrapped: string[][] | null
  /** A date axis: its ticks stand where the labels are, not at every slot. */
  days?: boolean
  shown: boolean
  labelled: boolean
  /** Pixels of its first and last value (swapped when reversed). */
  a: number
  b: number
  /** Room of the labels, away from the axis. */
  room: number
  title?: string
  numberFormat?: string
}

const TICK: Record<TickMark, [number, number]> = { none: [0, 0], outside: [0, 5], inside: [5, 0], cross: [5, 5] }
const GAP = 6

export function px(x: Axis, u: number): number {
  if (x.scale) return project(u, x.scale, x.a, x.b)
  if (x.between) return x.a + ((u + 0.5) / x.slots) * (x.b - x.a)
  return x.slots > 1 ? x.a + (u / (x.slots - 1)) * (x.b - x.a) : (x.a + x.b) / 2
}

/** Place on `other` where axis `x` stands, as a value there. */
function crossing(x: Axis, other: Axis): { at: number; edge?: 'a' | 'b' } {
  const c = x.f.crosses ?? (x.id === 'val2' || x.id === 'cat2' ? 'max' : undefined)
  if (c === 'min') return { at: 0, edge: 'a' }
  if (c === 'max') return { at: 0, edge: 'b' }
  if (other.scale) {
    const v = c ?? (other.scale.log ? other.scale.min : 0)
    return v <= other.scale.min ? { at: v, edge: 'a' } : v >= other.scale.max ? { at: v, edge: 'b' } : { at: v }
  }
  // A category number: the axis stands before that category.
  if (c === undefined || c <= 1) return { at: 0, edge: 'a' }
  return c > other.slots ? { at: 0, edge: 'b' } : { at: c - 1 - (other.between ? 0.5 : 0) }
}
export function crossPx(x: Axis, other: Axis): number {
  const c = crossing(x, other)
  return c.edge === 'a' ? other.a : c.edge === 'b' ? other.b : px(other, c.at)
}
/** 'a': labels stand on the side of the other axis' first value, 'b' on that of its last. */
function labelSide(x: Axis, other: Axis): { side: 'a' | 'b'; near: boolean } {
  if (x.f.labels === 'low') return { side: 'a', near: false }
  if (x.f.labels === 'high') return { side: 'b', near: false }
  return { side: crossing(x, other).edge === 'b' ? 'b' : 'a', near: true }
}

type Side = 'l' | 'r' | 't' | 'b'
const sideOf = (x: Axis, end: 'a' | 'b', reversed: boolean): Side => (x.runsX ? ((end === 'a') !== reversed ? 'b' : 't') : (end === 'a') !== reversed ? 'l' : 'r')

export interface AxisPair { x: Axis; other: Axis }

/** The labels of a value axis. */
export function valueMarks(x: Axis, format: string | undefined): void {
  const u = unitOf(x.f)
  x.numberFormat = x.f.numberFormat ?? format
  x.marks = x.scale!.ticks.map((t) => ({ u: t, text: fmtNum(u ? t / u.by : t, x.numberFormat) }))
}

/** Outer groups of multi-level categories. */
export function categoryGroups(data: ChartData): Axis['outer'] {
  return (data.levels ?? []).map((level) => {
    const out: Axis['outer'][number] = []
    level.forEach((text, i) => { if (text || !out.length) out.push({ from: i, to: i, text }); else out[out.length - 1].to = i })
    return out
  })
}

/** Decide how category labels are written: flat, broken into lines, slanted, or only some of them. */
function fitCategoryLabels(x: Axis, len: number, across: number): number {
  const size = x.st.size, n = x.marks.length
  if (!n) return 0
  const slot = (len / Math.max(1, x.slots)) * (n > 1 ? x.marks[1].u - x.marks[0].u : 1)
  const every = x.f.labelInterval
  if (every && every > 1) x.marks = x.marks.filter((_, i) => i % every === 0)
  const room = slot * (every ?? 1)
  if (!x.runsX) {
    const cap = across * 0.35
    const step = every ? 1 : Math.max(1, Math.ceil((size * 1.15) / Math.max(1e-6, slot)))
    if (step > 1) x.marks = x.marks.filter((_, i) => i % step === 0)
    x.marks.forEach((m) => { m.text = ellipsize(m.text, size, cap) })
    return Math.min(cap, Math.max(0, maxOf(x.marks.map((m) => textWidth(m.text, size)))))
  }
  const widest = Math.max(0, maxOf(x.marks.map((m) => textWidth(m.text, size))))
  x.rot = x.f.rotation ?? 0
  if (x.f.rotation === undefined && widest > room && n > 1) {
    // Break at spaces when every word fits, else slant.
    const words = room > 24 && x.marks.length <= 60 && x.marks.every((m) => m.text.split(' ').every((w) => textWidth(w, size) <= room))
    const lines = words ? x.marks.map((m) => wrap(m.text, size, room, 99)) : []
    if (words && lines.every((l) => l.length <= 3)) x.wrapped = lines
    else x.rot = -45
  }
  if (x.wrapped) return size * 1.2 * Math.max(...x.wrapped.map((l) => l.length))
  const rad = (Math.abs(x.rot) * Math.PI) / 180, cap = across * 0.35
  if (x.rot) {
    x.marks.forEach((m) => { m.text = ellipsize(m.text, size, cap / Math.max(0.3, Math.sin(rad))) })
    if (!every) { const step = Math.max(1, Math.ceil((size * 1.35) / Math.max(1e-6, slot))); if (step > 1) x.marks = x.marks.filter((_, i) => i % step === 0) }
    return Math.min(cap, Math.max(0, maxOf(x.marks.map((m) => textWidth(m.text, size)))) * Math.sin(rad) + size * Math.cos(rad))
  }
  if (!every) { const step = Math.max(1, Math.ceil((x.f.rotation === undefined ? widest : widest + 6) / Math.max(1e-6, slot) - 1e-6)); if (step > 1) x.marks = x.marks.filter((_, i) => i % step === 0) }
  return size * 1.2
}

const OUTER_ROW = 1.6
/** Room the labels of a value axis need away from it. */
function valueRoom(x: Axis): number {
  const w = Math.max(0, maxOf(x.marks.map((m) => textWidth(m.text, x.st.size))))
  x.rot = x.f.rotation ?? 0
  const rad = (Math.abs(x.rot) * Math.PI) / 180
  return x.runsX ? w * Math.sin(rad) + x.st.size * 1.2 * Math.cos(rad) : w * Math.cos(rad) + x.st.size * Math.sin(rad)
}

export interface PlotLayout { plot: Box; margin: Record<Side, number> }

/**
 * Place the plot area in `box`, with room for the labels and titles of the axes. A layout set by the
 * user wins. `table`: height and label width of a data table under the plot.
 */
export function layoutAxes(p: Painter, box: Box, pairs: AxisPair[], table?: { h: number; w: number }): PlotLayout {
  const def = p.def, fixed = def.plotLayout
  const outerBox: Box = fixed ? { x: fixed.x * p.width, y: fixed.y * p.height, w: fixed.w * p.width, h: fixed.h * p.height } : box
  const margin: Record<Side, number> = { l: 0, r: 0, t: 0, b: 0 }
  const need: Record<Side, number> = { l: 0, r: 0, t: 0, b: 0 }
  const reserve = (x: Axis, other: Axis, room: number, len: number) => {
    const { side, near } = labelSide(x, other), tick = Math.max(...(['majorTick', 'minorTick'] as const).map((k) => TICK[x.f[k] ?? 'none'][1]))
    x.room = room ? room + GAP + (tick ? tick - 1 : 0) : 0
    const c = crossing(x, other)
    // The part of the plot between the axis and the edge its labels stand at.
    const inside = !near || c.edge ? 0 : Math.abs(other.scale ? project(c.at, other.scale, 0, len) : px({ ...other, a: 0, b: len }, c.at))
    const s = sideOf(x, side, !!other.f.reverse)
    need[s] += Math.max(0, x.room - inside)
    if (x.title) { need[s] += titleRoom(p, x) }
    if (x.shown && x.labelled && unitOf(x.f) && x.f.unitsLabel !== false) need[s] += LABEL_SIZE * 1.3
  }
  for (const pass of [false, true]) {
    for (const { x, other } of pairs) {
      if (x.runsX !== pass) continue
      const len = pass ? outerBox.w - need.l - need.r : outerBox.h - LABEL_SIZE * 2, across = pass ? outerBox.h : outerBox.w
      let room = 0
      if (x.labelled && !(table && x.id === 'cat')) {
        room = x.scale ? valueRoom(x) : fitCategoryLabels(x, len, across)
        // The first slanted label, or half of an outer one, hangs over the start of the axis.
        if (x.runsX && x.marks.length && !fixed) {
          const first = x.marks[0], last = x.marks[x.marks.length - 1], half = x.scale || !x.between ? 0 : len / x.slots / 2, rad = (Math.abs(x.rot) * Math.PI) / 180
          const wide = (m: { text: string }) => (x.wrapped ? 0 : textWidth(m.text, x.st.size)), share = x.rot ? Math.cos(rad) : 0.5
          const l = wide(first) * share - half, r = wide(last) * share - half
          if (x.rot <= 0) margin.l = Math.max(margin.l, l)
          if (x.rot >= 0) margin.r = Math.max(margin.r, r)
        }
        room += x.outer.length * x.st.size * OUTER_ROW
      }
      reserve(x, other, room, across - LABEL_SIZE * 3)
    }
  }
  if (table) { need.b += table.h; need.l = Math.max(need.l, table.w) }
  margin.l = Math.max(need.l, Math.min(margin.l, outerBox.w * 0.25))
  margin.r = Math.max(need.r, Math.min(margin.r, outerBox.w * 0.25))
  margin.t = need.t
  margin.b = need.b
  // Half of the last label hangs over the end of the axis.
  if (!fixed) {
    margin.t = Math.max(margin.t, 4)
    margin.r = Math.max(margin.r, pairs.some(({ x }) => x.runsX && x.scale && x.labelled) ? 12 : 4)
  }
  if (fixed && !fixed.outer) return { plot: outerBox, margin }
  const plot = { x: outerBox.x + margin.l, y: outerBox.y + margin.t, w: outerBox.w - margin.l - margin.r, h: outerBox.h - margin.t - margin.b }
  return { plot, margin }
}
const titleRoom = (p: Painter, x: Axis) => p.text(x.f.titleText, LABEL_SIZE * 1.1, 'muted').size * 1.7

export function place(x: Axis, plot: Box): void {
  const [a, b] = x.runsX ? [plot.x, plot.x + plot.w] : [plot.y + plot.h, plot.y]
  ;[x.a, x.b] = x.f.reverse ? [b, a] : [a, b]
}

/** Slot edges between categories, thinned out when there are very many. */
function slotEdges(x: Axis): number[] {
  if (x.days && !x.f.tickInterval) return x.marks.map((m) => px(x, x.between ? m.u - 0.5 : m.u))
  const every = Math.max(1, x.f.tickInterval ?? 1, Math.ceil((x.slots * 3) / Math.max(1, Math.abs(x.b - x.a))))
  const out: number[] = []
  const last = x.between ? x.slots : x.slots - 1
  for (let i = 0; i <= last; i += every) out.push(px(x, x.between ? i - 0.5 : i))
  return out
}

export function drawGrid(p: Painter, x: Axis, plot: Box, major: boolean, minor: boolean): void {
  const run = (at: number[]) => at.map((v) => (x.runsX ? `M${r1(v) + 0.5} ${r1(plot.y)}V${r1(plot.y + plot.h)}` : `M${r1(plot.x)} ${r1(v) + 0.5}H${r1(plot.x + plot.w)}`)).join('')
  if (minor) p.as(`minorGrid:${x.id}`, () => {
    const at = x.scale ? (x.scale.minor ?? []).map((t) => px(x, t)) : slotEdges(x)
    if (at.length <= 2000) p.add({ t: 'path', d: run(at), ...p.line(x.f.minorGridLine, 'grid', 0.5) })
  })
  if (major) p.as(`grid:${x.id}`, () => p.add({ t: 'path', d: run(x.scale ? x.scale.ticks.map((t) => px(x, t)) : slotEdges(x)), ...p.line(x.f.majorGridLine, 'grid') }))
}

/** Axis line, tick marks, labels, units and title. `auto`: colour of the line when it has no format. */
export function drawAxis(p: Painter, x: Axis, other: Axis, plot: Box, auto: Paint | undefined, withLabels = true): void {
  const { side, near } = labelSide(x, other)
  const s = sideOf(x, side, !!other.f.reverse), out = s === 'l' || s === 't' ? -1 : 1
  const at = crossPx(x, other)
  const edge = s === 'l' ? plot.x : s === 'r' ? plot.x + plot.w : s === 't' ? plot.y : plot.y + plot.h
  const base = near ? at : edge
  const size = x.st.size
  let far = base
  p.as(`axis:${x.id}`, () => {
    if (x.shown) {
      const line = p.line(x.f.line, auto)
      const tick = (list: number[], [inside, outside]: [number, number], k = 1) => list.map((v) => (x.runsX ? `M${r1(v) + 0.5} ${r1(at - out * inside * k)}V${r1(at + out * outside * k)}` : `M${r1(at - out * inside * k)} ${r1(v) + 0.5}H${r1(at + out * outside * k)}`)).join('')
      const lo = Math.min(x.a, x.b), hi = Math.max(x.a, x.b)
      let d = line.stroke ? (x.runsX ? `M${r1(lo)} ${r1(at) + 0.5}H${r1(hi)}` : `M${r1(at) + 0.5} ${r1(lo)}V${r1(hi)}`) : ''
      // Tick marks belong to the line: an axis without one has none.
      if (line.stroke && x.f.majorTick && x.f.majorTick !== 'none') d += tick(x.scale ? x.scale.ticks.map((t) => px(x, t)) : slotEdges(x), TICK[x.f.majorTick])
      if (line.stroke && x.f.minorTick && x.f.minorTick !== 'none') d += tick(x.scale ? (x.scale.minor ?? []).map((t) => px(x, t)) : slotEdges(x), TICK[x.f.minorTick], 0.6)
      if (d) p.add({ t: 'path', d, ...line })
    }
    if (x.labelled && withLabels) {
      const tick = Math.max(...(['majorTick', 'minorTick'] as const).map((k) => TICK[x.f[k] ?? 'none'][1]))
      const start = base + out * (GAP - 1 + (tick ? tick - 1 : 0))
      const dropRow = x.scale ? thin(x) : 1
      x.marks.forEach((m, i) => {
        if (!m.text || i % dropRow) return
        const v = px(x, m.u)
        if (x.wrapped) return x.wrapped[i].forEach((t, k) => p.write(t, v, out > 0 ? start + k * size * 1.2 : start - (x.wrapped![i].length - 1 - k) * size * 1.2, x.st, 'middle', out > 0 ? 'top' : 'bottom'))
        if (!x.runsX) return p.write(m.text, start, v, x.st, out < 0 ? 'end' : 'start', 'middle', x.rot)
        if (!x.rot) return p.write(m.text, v, start, x.st, 'middle', out > 0 ? 'top' : 'bottom')
        p.write(m.text, v, start + (out * size) / 3, x.st, x.rot < 0 === out > 0 ? 'end' : 'start', 'middle', x.rot)
      })
      far = base + out * x.room
      drawOuter(p, x, start, far, out)
      p.element(`axis:${x.id}`, AXIS_LABEL[x.id], x.runsX ? { x: plot.x, y: Math.min(base, far), w: plot.w, h: Math.max(6, x.room) } : { x: Math.min(base, far), y: plot.y, w: Math.max(6, x.room), h: plot.h })
    } else if (x.shown) p.element(`axis:${x.id}`, AXIS_LABEL[x.id], x.runsX ? { x: plot.x, y: at - 4, w: plot.w, h: 8 } : { x: at - 4, y: plot.y, w: 8, h: plot.h })
  })
  // Labels inside the plot leave the title at its edge.
  far = out > 0 ? Math.max(far, edge) : Math.min(far, edge)
  const u = unitOf(x.f)
  if (u && x.shown && x.labelled && x.f.unitsLabel !== false) p.as(`units:${x.id}`, () => {
    const st = p.text(undefined, LABEL_SIZE - 1)
    if (x.runsX) p.write(u.label, plot.x + plot.w, far + out * 2, st, 'end', out > 0 ? 'top' : 'bottom')
    else p.write(u.label, far + (out * LABEL_SIZE) / 2, plot.y, st, 'end', 'middle', -90)
    far += out * LABEL_SIZE * 1.3
  })
  drawAxisTitle(p, x, plot, far, out)
}

/** Value labels that would run into each other are left out evenly. */
function thin(x: Axis): number {
  const n = x.marks.length
  if (n < 2) return 1
  const each = Math.abs(x.b - x.a) / (n - 1), need = x.runsX && !x.rot ? maxOf(x.marks.map((m) => textWidth(m.text, x.st.size))) + 4 : x.st.size
  return Math.max(1, Math.ceil(need / Math.max(1e-6, each) - 0.05))
}

function drawOuter(p: Painter, x: Axis, start: number, far: number, out: number): void {
  if (!x.outer.length) return
  const row = x.st.size * OUTER_ROW, w = Math.abs(x.b - x.a) / Math.max(1, x.slots)
  let d = ''
  x.outer.forEach((level, k) => {
    const y = far - out * row * (k + 1)
    let last = -Infinity
    for (const g of level) {
      const a = px(x, g.from - (x.between ? 0.5 : 0)), b = px(x, g.to + (x.between ? 0.5 : 0))
      // Separators and names that would sit on top of each other are left out.
      if (Math.abs(a - last) < 3) continue
      last = a
      d += x.runsX ? `M${r1(a) + 0.5} ${r1(start)}V${r1(y + out * row)}` : `M${r1(start)} ${r1(a) + 0.5}H${r1(y + out * row)}`
      const text = ellipsize(g.text, x.st.size, x.runsX ? Math.max(w, Math.abs(b - a)) : Math.abs(b - a))
      if (x.runsX) p.write(text, (a + b) / 2, y + (out * row) / 2, x.st, 'middle', 'middle')
      else p.write(text, y + (out * row) / 2, (a + b) / 2, x.st, 'middle', 'middle', -90)
    }
    const end = px(x, x.slots - (x.between ? 0.5 : 1))
    d += x.runsX ? `M${r1(end) + 0.5} ${r1(start)}V${r1(y + out * row)}` : `M${r1(start)} ${r1(end) + 0.5}H${r1(y + out * row)}`
  })
  p.add({ t: 'path', d, stroke: 'axis', sw: 1 })
}

function drawAxisTitle(p: Painter, x: Axis, plot: Box, far: number, out: number): void {
  if (!x.title) return
  const st = p.text(x.f.titleText, LABEL_SIZE * 1.1, 'muted'), id = `axisTitle:${x.id}`
  const text = ellipsize(x.title, st.size, x.runsX ? Math.max(40, plot.w) : Math.max(40, plot.h)), w = textWidth(text, st.size), h = st.size * 1.35
  let cx = x.runsX ? plot.x + plot.w / 2 : far + out * (h / 2 + 2), cy = x.runsX ? far + out * (h / 2 + 2) : plot.y + plot.h / 2
  const [bw, bh] = x.runsX ? [w + 8, h] : [h, w + 8]
  if (x.f.titleLayout) { cx = x.f.titleLayout.x * p.width + bw / 2; cy = x.f.titleLayout.y * p.height + bh / 2 }
  p.as(id, () => p.write(text, cx, cy, st, 'middle', 'middle', x.runsX ? undefined : -90))
  p.element(id, `${AXIS_LABEL[x.id]} title`, { x: cx - bw / 2, y: cy - bh / 2, w: bw, h: bh })
}

// ---------------------------------------------------------------------------
// date axes
// ---------------------------------------------------------------------------

export interface DateSlots { base: DateUnit; first: number; slots: number; at: (number | null)[] }

const slotOf = (serial: number, base: DateUnit): number => {
  if (base === 'days') return Math.floor(serial)
  const d = serialToParts(serial)
  return base === 'years' ? d.year : d.year * 12 + d.month - 1
}
/** First day of a slot. */
const serialOf = (slot: number, base: DateUnit): number => (base === 'days' ? slot : base === 'years' ? dateToSerial(slot, 1, 1) : dateToSerial(Math.floor(slot / 12), (slot % 12) + 1, 1))

/** One slot per day, month or year from the first to the last date. */
export function dateSlots(dates: readonly (number | null)[], f: AxisFormat): DateSlots | null {
  const list = dates.filter((d): d is number => d !== null)
  if (!list.length) return null
  const uniq = [...new Set(list.map(Math.floor))].sort((a, b) => a - b)
  let base = f.baseUnit
  if (!base) {
    const same = (u: DateUnit) => new Set(uniq.map((d) => slotOf(d, u))).size === uniq.length
    let gap = Infinity
    for (let i = 1; i < uniq.length; i++) gap = Math.min(gap, uniq[i] - uniq[i - 1])
    base = uniq.length < 2 || gap < 28 || !same('months') ? 'days' : gap < 365 || !same('years') ? 'months' : 'years'
  }
  const at = dates.map((d) => (d === null ? null : slotOf(d, base)))
  let first = Infinity, last = -Infinity
  for (const v of at) if (v !== null) { if (v < first) first = v; if (v > last) last = v }
  if (f.min !== undefined) first = slotOf(f.min, base)
  if (f.max !== undefined) last = slotOf(f.max, base)
  const slots = Math.max(1, Math.min(200_000, last - first + 1))
  return { base, first, slots, at: at.map((v) => (v === null || v < first || v > last ? null : v - first)) }
}

/** Labels of a date axis: every major unit, chosen so that they fit. */
export function dateMarks(s: DateSlots, f: AxisFormat, format: string | undefined, len: number, size: number): { u: number; text: string }[] {
  const text = (serial: number) => fmtNum(serial, f.numberFormat ?? format ?? 'm/d/yyyy')
  const unit = f.majorUnit ?? s.base, sample = textWidth(text(serialOf(s.first, s.base)), size) + 8
  const most = Math.max(1, Math.floor(len / (len > 200 ? sample : sample * 1.2)))
  const per = { days: 1, months: 30.44, years: 365.25 }
  const span = (s.slots * per[s.base]) / per[unit]
  let step = f.major && f.major >= 1 ? Math.round(f.major) : 1
  if (!f.major) for (const k of unit === 'days' ? [1, 2, 7, 14, 28, 56, 91, 182, 364, 728, 1820, 3640] : unit === 'months' ? [1, 2, 3, 6, 12, 24, 60, 120, 240] : [1, 2, 5, 10, 20, 50, 100, 200]) { step = k; if (span / k <= (unit === 'days' ? most * 2 : Math.max(most, len / (size * 1.6)))) break }
  const out: { u: number; text: string }[] = []
  if (unit === s.base) for (let u = 0; u < s.slots && out.length < 2000; u += step) out.push({ u, text: text(serialOf(s.first + u, s.base)) })
  else {
    const d = serialToParts(serialOf(s.first, s.base))
    for (let k = 0; out.length < 2000; k += step) {
      const serial = unit === 'years' ? dateToSerial(d.year + k, d.month, d.day) : dateToSerial(d.year + Math.floor((d.month - 1 + k) / 12), ((d.month - 1 + k) % 12) + 1, d.day)
      const u = slotOf(serial, s.base) - s.first
      if (u >= s.slots) break
      out.push({ u, text: text(serial) })
      if (unit === 'days') break
    }
  }
  return out
}

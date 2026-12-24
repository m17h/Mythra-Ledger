/** Pie, doughnut, pie of pie and bar of pie. */
import type { ChartDef } from '../model/types'
import { chartColor } from './colors'
import { layered } from './gradient'
import { categoryName, pointFormats, SeriesLabels, seriesLabels } from './labels'
import { autoColor } from './palette'
import { fmtNum, LABEL_SIZE, maxOf, r1, textWidth, type Box, type Paint, type Painter, type SceneMarks } from './shapes'
import type { PieSplit } from './types'

export function arcPath(cx: number, cy: number, r: number, ri: number, a0: number, a1: number): string {
  const full = a1 - a0 >= Math.PI * 2 - 1e-6
  if (full) {
    // A single 360° arc has identical endpoints (SVG draws nothing): use two half circles.
    const circle = (rad: number, sweep: 0 | 1) => `M${r1(cx - rad)} ${r1(cy)}A${r1(rad)} ${r1(rad)} 0 1 ${sweep} ${r1(cx + rad)} ${r1(cy)}A${r1(rad)} ${r1(rad)} 0 1 ${sweep} ${r1(cx - rad)} ${r1(cy)}Z`
    return ri > 0 ? circle(r, 1) + circle(ri, 0) : circle(r, 1)
  }
  const large = a1 - a0 > Math.PI ? 1 : 0
  const p = (rad: number, a: number) => `${r1(cx + rad * Math.cos(a))} ${r1(cy + rad * Math.sin(a))}`
  if (ri <= 0) return `M${r1(cx)} ${r1(cy)}L${p(r, a0)}A${r1(r)} ${r1(r)} 0 ${large} 1 ${p(r, a1)}Z`
  return `M${p(r, a0)}A${r1(r)} ${r1(r)} 0 ${large} 1 ${p(r, a1)}L${p(ri, a1)}A${r1(ri)} ${r1(ri)} 0 ${large} 0 ${p(ri, a0)}Z`
}

export interface Slice { index: number; value: number; a0: number; a1: number; fraction: number }

export function pieSlices(values: (number | null)[], from = -Math.PI / 2): Slice[] {
  const vals = values.map((v) => Math.abs(v ?? 0))
  const total = vals.reduce((a, b) => a + b, 0)
  const out: Slice[] = []
  if (!total) return out
  let a = from
  vals.forEach((v, i) => {
    if (!v) return
    const da = (v / total) * Math.PI * 2
    out.push({ index: i, value: values[i]!, a0: a, a1: a + da, fraction: v / total })
    a += da
  })
  return out
}

/**
 * Percentages without decimals that add up to 100, as Excel shows them: the largest remainders are
 * rounded up. For slices of a whole pie.
 */
export function wholePercents(slices: readonly Slice[]): number[] {
  const at = slices.map((s) => s.fraction * 100), out = at.map((v) => Math.floor(v + 1e-9))
  let left = Math.round(at.reduce((a, b) => a + b, 0)) - out.reduce((a, b) => a + b, 0)
  for (const i of at.map((_, i) => i).sort((a, b) => at[b] - out[b] - (at[a] - out[a]) || a - b)) if (left-- > 0) out[i]++
  return out.map((v) => v / 100)
}

/** Colour of a pie's point. */
export function sliceColor(p: Painter, i: number): Paint {
  const { def, data } = p
  if ((def.varyColors === false || data.categories.length === 1) && def.series[0]?.color) return chartColor(def.series[0].color, p.theme)
  return chartColor(autoColor(def.varyColors === false ? 0 : i, def.palette), p.theme)
}

/** Points that go to the second plot of a pie of pie. */
export function splitPoints(values: readonly (number | null)[], split: PieSplit | undefined): Set<number> {
  const list = values.map((v, i) => [Math.abs(v ?? 0), i] as const), by = split?.by ?? 'auto'
  if (by === 'custom') return new Set(split?.points ?? [])
  if (by === 'value') return new Set(list.filter(([v]) => v < (split?.at ?? 0)).map(([, i]) => i))
  if (by === 'percent') { const total = list.reduce((a, [v]) => a + v, 0) || 1; return new Set(list.filter(([v]) => (v / total) * 100 < (split?.at ?? 10)).map(([, i]) => i)) }
  const count = Math.max(1, Math.min(values.length - 1, by === 'position' && split?.at !== undefined ? Math.round(split.at) : Math.ceil(values.length / 3)))
  return new Set(list.slice(values.length - count).map(([, i]) => i))
}

export function drawPie(p: Painter, box: Box): Box {
  const { def, data } = p, s = data.series[0]
  if (!s) return box
  const auto: Box = { x: box.x + 4, y: box.y + 4, w: Math.max(8, box.w - 8), h: Math.max(8, box.h - 8) }
  const l = def.plotLayout
  const area: Box = l ? { x: l.x * p.width, y: l.y * p.height, w: l.w * p.width, h: l.h * p.height } : auto
  if (def.type === 'pieOfPie' || def.type === 'barOfPie') { drawSplit(p, area); return area }
  const cx = area.x + area.w / 2, cy = area.y + area.h / 2
  let R = Math.max(4, Math.min(area.w, area.h) / 2)
  // Labels around the pie need room.
  const around = data.series.map((_, k) => new SeriesLabels(p, k, 'pie')).flatMap((lab, k) => (seriesLabels(def, k)?.position === 'outsideEnd' ? pieSlices(data.series[k].values).map((s) => { const t = lab.of(s.index); return t ? lab.size(lab.text(t, s.index, { value: s.value, percent: s.fraction }))[0] : 0 }) : []))
  if (!l && around.length) R = Math.max(R * 0.65, Math.min(area.h / 2 - LABEL_SIZE * 1.8, area.w / 2 - maxOf(around) - 6))
  const plot = { x: cx - R, y: cy - R, w: R * 2, h: R * 2 }
  p.element('plot', 'Plot area', plot)
  p.as('plot', () => p.box(def.plotArea, l ? area : plot))
  const start = -Math.PI / 2 + ((def.firstSlice ?? 0) * Math.PI) / 180
  const rings = def.type === 'doughnut' ? data.series.length : 1, hole = def.type === 'doughnut' ? Math.max(0.1, Math.min(0.9, (def.hole ?? 50) / 100)) : 0
  for (let k = 0; k < rings; k++) {
    const own = pointFormats(def, k), slices = pieSlices(data.series[k].values, start)
    const pull = (i: number) => Math.max(0, own.get(i)?.explosion ?? def.series[k]?.explosion ?? 0) / 100
    // Only the outer ring of a doughnut can come apart.
    const outer = k === rings - 1, most = outer ? maxOf([0, ...slices.map((x) => pull(x.index))]) : 0
    const r = R / (1 + most), step = (r - r * hole) / rings
    const ri = hole ? r * hole + step * k : 0, ro = hole ? ri + step : r
    ring(p, k, slices, (sl) => { const mid = (sl.a0 + sl.a1) / 2, d = outer ? pull(sl.index) * r : 0; return [cx + d * Math.cos(mid), cy + d * Math.sin(mid)] }, ro, ri, box)
  }
  return plot
}

function ring(p: Painter, k: number, slices: Slice[], centre: (s: Slice) => [number, number], r: number, ri: number, box: Box, name?: (i: number) => string | undefined): void {
  const { def, data } = p, s = data.series[k], own = pointFormats(def, k), d = def.series[k], lab = new SeriesLabels(p, k, 'pie')
  const m: SceneMarks = { series: k, index: [], x: [], y: [], arcs: [], tip: (j) => tips[j] }, tips: string[] = []
  p.marks.push(m)
  const texts: (() => void)[] = [], whole = wholePercents(slices)
  p.as(`series:${k}`, () => {
    for (const [at, sl] of slices.entries()) {
      const f = own.get(sl.index), [cx, cy] = centre(sl), auto = name?.(sl.index) !== undefined ? sliceColor(p, data.categories.length) : sliceColor(p, sl.index)
      const fill = p.fill(layered(d?.fill, f?.fill), auto)
      p.add({ t: 'path', d: arcPath(cx, cy, r, ri, sl.a0, sl.a1), ...fill, ...p.line(layered(d?.line, f?.line), (sl.a1 - sl.a0) * r < 2 ? undefined : 'bg', 1.5) })
      const label = name?.(sl.index) ?? categoryName(data, sl.index), mid = (sl.a0 + sl.a1) / 2, cos = Math.cos(mid), sin = Math.sin(mid)
      m.index.push(sl.index); m.x.push(cx + ((r + ri) / 2) * cos); m.y.push(cy + ((r + ri) / 2) * sin); m.arcs!.push({ cx, cy, r0: ri, r1: r, a0: sl.a0, a1: sl.a1 })
      tips.push(`${data.series.length > 1 ? s.name + '\n' : ''}${label}: ${fmtNum(sl.value, s.format ?? data.valueFormat)} (${fmtNum(sl.fraction, '0%')})`)
      const l = lab.any ? lab.of(sl.index) : undefined
      if (!l) continue
      const text = lab.text(l, sl.index, { value: sl.value, percent: l.numberFormat && l.numberFormat !== '0%' ? sl.fraction : whole[at], x: label })
      const [w, h] = lab.size(text), pos = l.position ?? 'bestFit'
      const lr = ri ? (r + ri) / 2 : pos === 'insideEnd' ? r - LABEL_SIZE * 1.2 : pos === 'center' ? r * 0.5 : r * 0.72
      // A label that does not fit in its slice goes outside.
      const chord = 2 * lr * Math.sin(Math.min(Math.PI / 2, (sl.a1 - sl.a0) / 2)), fits = chord >= Math.min(w, h * 0.9) && w < (ri ? (r - ri) * 1.6 : r * 1.2)
      const outside = !ri && (pos === 'outsideEnd' || (pos === 'bestFit' && !fits))
      if (outside) {
        const x = Math.max(box.x + (cos < -0.1 ? w : 0), Math.min(box.x + box.w - (cos > 0.1 ? w : 0), cx + (r + 5) * cos)), y = cy + (r + 5) * sin
        texts.push(() => lab.draw(l, sl.index, text, x, y, cos > 0.25 ? 'start' : cos < -0.25 ? 'end' : 'middle', sin > 0.6 ? 'top' : sin < -0.6 ? 'bottom' : 'middle', undefined, [cx + r * cos, cy + r * sin]))
      } else if (sl.fraction >= 0.02 || l.position) texts.push(() => lab.draw(l, sl.index, text, cx + lr * cos, cy + lr * sin, 'middle', 'middle', fill.fill, [cx + r * cos, cy + r * sin]))
    }
  })
  texts.forEach((f) => f())
}

function drawSplit(p: Painter, area: Box): void {
  const { def, data } = p, s = data.series[0], second = splitPoints(s.values, def.split)
  const size = Math.max(0.05, Math.min(2, (def.split?.size ?? 75) / 100)), gap = (def.gapWidth ?? 100) / 100
  // Widths: 2R, a gap, and the second plot (a pie, or a bar half as wide as it is high).
  const bar = def.type === 'barOfPie', lab = new SeriesLabels(p, 0, 'pie')
  // Names beside the bar need room.
  const beside = bar ? Math.max(0, ...[...second].map((i) => { const l = lab.of(i); return l ? 5 + lab.size(lab.text(l, i, { value: s.values[i], percent: 1 }))[0] : 0 })) : 0
  area = { ...area, w: area.w - Math.min(beside, area.w * 0.25) }
  const units = 2 + gap * 0.6 + (bar ? size : 2 * size)
  const R = Math.max(4, Math.min(area.w / units, area.h / 2, area.h / 2 / size)), total = units * R
  const cx = area.x + (area.w - total) / 2 + R, cy = area.y + area.h / 2
  p.element('plot', 'Plot area', { x: cx - R, y: cy - Math.max(R, R * size), w: total, h: 2 * Math.max(R, R * size) })
  p.as('plot', () => p.box(def.plotArea, area))
  const rest = [...second].reduce((a, i) => a + Math.abs(s.values[i] ?? 0), 0), all = s.values.reduce<number>((a, v) => a + Math.abs(v ?? 0), 0) || 1
  const main = s.values.map((v, i) => (second.has(i) ? null : v))
  const n = main.length
  main.push(rest)
  // The slice that is opened up lies to the right, in the middle.
  const share = rest / all, slices = pieSlices(main, share * Math.PI)
  ring(p, 0, slices, () => [cx, cy], R, 0, area, (i) => (i === n ? 'Other' : undefined))
  const r2 = R * size, half = share * Math.PI, a: [number, number] = [cx + R * Math.cos(half), cy - R * Math.sin(half)], left = cx + R + gap * 0.6 * R
  const lines = (x: number) => p.add({ t: 'path', d: `M${r1(a[0])} ${r1(a[1])}L${r1(x)} ${r1(cy - r2)}M${r1(a[0])} ${r1(2 * cy - a[1])}L${r1(x)} ${r1(cy + r2)}`, stroke: 'axis', sw: 1, el: 'plot' })
  if (!bar) {
    if (rest) lines(left + r2)
    ring(p, 0, pieSlices(s.values.map((v, i) => (second.has(i) ? v : null))).map((x) => ({ ...x, fraction: Math.abs(x.value) / all })), () => [left + r2, cy], r2, 0, area)
    return
  }
  if (rest) lines(left)
  const own = pointFormats(def, 0), tips: string[] = []
  const m: SceneMarks = { series: 0, index: [], x: [], y: [], w: [], h: [], tip: (j) => tips[j] }
  p.marks.push(m)
  let y = cy - r2
  const texts: (() => void)[] = []
  p.as('series:0', () => [...second].sort((x, z) => x - z).forEach((i) => {
    const v = Math.abs(s.values[i] ?? 0), h = rest ? (v / rest) * 2 * r2 : 0, f = own.get(i), fill = p.fill(layered(def.series[0]?.fill, f?.fill), sliceColor(p, i)), top = y
    if (!h) return
    p.add({ t: 'rect', x: r1(left), y: r1(y), w: r1(r2), h: r1(h), ...fill, ...p.line(layered(def.series[0]?.line, f?.line), 'bg', 1.5) })
    m.index.push(i); m.x.push(left); m.y.push(y); m.w!.push(r2); m.h!.push(h)
    tips.push(`${categoryName(data, i)}: ${fmtNum(s.values[i]!, s.format ?? data.valueFormat)} (${fmtNum(v / all, '0%')})`)
    const l = lab.of(i)
    if (l) texts.push(() => { const text = lab.text(l, i, { value: s.values[i], percent: v / all }), out = !l.position || l.position === 'bestFit' || l.position === 'outsideEnd' || textWidth(text, LABEL_SIZE) > r2; lab.draw(l, i, text, out ? left + r2 + 5 : left + r2 / 2, top + h / 2, out ? 'start' : 'middle', 'middle', out ? undefined : fill.fill) })
    y += h
  }))
  texts.forEach((f) => f())
}
export type { ChartDef }

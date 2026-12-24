/**
 * The chart types Excel added in 2016 (histogram, Pareto, box and whisker, waterfall, treemap,
 * sunburst, funnel) and the contour view of a surface. Those with axes are drawn as a column chart
 * of what they work out.
 */
import type { ChartDef } from '../model/types'
import { chartColor } from './colors'
import { layered } from './gradient'
import { drawAxesChart, type Overrides } from './cartesian'
import type { ChartData, SeriesData } from './data'
import { autoGap } from './defaults'
import { pointFormats, SeriesLabels, categoryName } from './labels'
import { autoColor } from './palette'
import { arcPath } from './pie'
import { niceScale, type AxisScale } from './scale'
import { ellipsize, fmtNum, LABEL_SIZE, maxOf, r1, textWidth, type Box, type Painter, type Paint, type SceneMarks } from './shapes'
import { boxStats, histogramBins, paretoTotals } from './stats'

type Drawn = { plot: Box; valueScale?: AxisScale }
const auto = (p: Painter, i: number): Paint => chartColor(autoColor(i, p.def.palette), p.theme)

/** The names of the categories stand at the foot of the plot, also below negative values. */
const lowLabels = (axes: ChartDef['axes']): ChartDef['axes'] => ({ ...axes, cat: { labels: 'low', ...axes?.cat } })

export function drawHistogram(p: Painter, box: Box): Drawn {
  const { def, data } = p, s = data.series[0], pareto = def.type === 'pareto'
  const byCategory = def.bins?.by === 'category' || (pareto && def.bins === undefined && !!def.series[0]?.categories)
  const cells = byCategory ? paretoTotals(data.categories.map((_, i) => categoryName(data, i)), s.values) : histogramBins(s.values, def.bins, (v) => fmtNum(v, def.axes?.cat?.numberFormat ?? s.format)).map((b) => ({ label: b.label, value: b.count }))
  if (pareto && !byCategory) cells.sort((a, b) => b.value - a.value)
  const total = cells.reduce((a, c) => a + c.value, 0) || 1
  let sum = 0
  const { errors: _e, labelTexts: _l, ...plain } = s
  const main: SeriesData = { ...plain, values: cells.map((c) => c.value), type: 'column', secondary: false, ...(byCategory ? {} : { format: undefined }) }
  const series = [main]
  const own = def.series[0] ?? { values: '' }
  const defs = [{ ...own, trendlines: undefined, errorBars: undefined, line: own.line ?? { color: 'bg1', width: 0.75 } }] as ChartDef['series']
  if (pareto) {
    series.push({ name: 'Cumulative share', values: cells.map((c) => (sum += c.value) / total), color: auto(p, 1), type: 'line', secondary: true, format: '0%' })
    defs.push({ values: '', labels: false })
  }
  const axes: ChartDef['axes'] = { ...def.axes, ...(pareto ? { val2: { min: 0, max: 1, ...(box.h > 240 ? { major: 0.1 } : {}), ...def.axes?.val2 } } : {}), ...(byCategory || !def.axes?.cat ? {} : { cat: { ...def.axes.cat, numberFormat: undefined } }) }
  const sub = p.with({ ...def, type: 'combo', stacked: 'none', series: defs, axes, gapWidth: def.gapWidth ?? (byCategory ? 5 : 0) }, { categories: cells.map((c) => c.label), series, valueFormat: byCategory ? data.valueFormat : undefined, numericCategories: false, theme: data.theme, titles: data.titles })
  const from = p.marks.length
  const out = drawAxesChart(sub, box)
  for (const m of p.marks.slice(from)) if (m.series > 0) m.series = -1
  return out
}

/** Running totals of a waterfall: where every column starts and ends. */
export function waterfallSteps(values: readonly (number | null)[], subtotals: readonly number[] = []): { lo: (number | null)[]; hi: (number | null)[]; kind: ('up' | 'down' | 'total')[] } {
  const totals = new Set(subtotals), lo: (number | null)[] = [], hi: (number | null)[] = [], kind: ('up' | 'down' | 'total')[] = []
  let sum = 0
  values.forEach((v, i) => {
    if (totals.has(i)) { if (v !== null) sum = v; lo.push(0); hi.push(sum); kind.push('total'); return }
    if (v === null) { lo.push(null); hi.push(null); kind.push('up'); return }
    lo.push(sum); sum += v; hi.push(sum); kind.push(v < 0 ? 'down' : 'up')
  })
  return { lo, hi, kind }
}
export const WATERFALL_NAMES = ['Increase', 'Decrease', 'Total']

export function drawWaterfall(p: Painter, box: Box): Drawn {
  const { def, data } = p, s = data.series[0], w = waterfallSteps(s.values, def.series[0]?.subtotals)
  const colors = w.kind.map((k) => (def.series[0]?.color ? s.color : auto(p, k === 'up' ? 0 : k === 'down' ? 1 : 2)))
  const over: Overrides = { stack: { lo: [w.lo], hi: [w.hi] }, colors, tip: (_k, i) => `${categoryName(data, i)}: ${fmtNum(s.values[i] ?? w.hi[i]!, s.format ?? data.valueFormat)}${w.kind[i] === 'total' ? '' : `\nTotal so far: ${fmtNum(w.hi[i]!, s.format ?? data.valueFormat)}`}` }
  // The label of a total is its height, also when the cell is empty.
  const values = s.values.map((v, i) => (w.kind[i] === 'total' ? w.hi[i] : v))
  const sub = p.with({ ...def, type: 'column', stacked: 'none', series: def.series.slice(0, 1), axes: lowLabels(def.axes), gapWidth: def.gapWidth ?? autoGap(def), style: { ...def.style, seriesLines: def.connectors !== false } }, { ...data, series: [{ ...s, values, type: 'column', secondary: false }] })
  return drawAxesChart(sub, box, over)
}

export function drawBox(p: Painter, box: Box): Drawn {
  const { def, data } = p, opts = def.box ?? {}
  const grouped = def.series.some((s) => s.categories), names = data.categories.map((_, i) => (grouped ? categoryName(data, i) : ''))
  const cats = [...new Set(names)], place = new Map(cats.map((c, i) => [c, i]))
  const stats = data.series.map((s) => {
    const lists: number[][] = cats.map(() => [])
    s.values.forEach((v, i) => { if (v !== null) lists[place.get(names[i] ?? '') ?? -1]?.push(v) })
    return lists.map((l) => boxStats(l, opts))
  })
  let lo = Infinity, hi = -Infinity
  for (const line of stats) for (const b of line) if (b) for (const v of [b.low, b.high, ...b.outliers]) { if (v < lo) lo = v; if (v > hi) hi = v }
  const n = data.series.length, gap = (def.gapWidth ?? autoGap(def)) / 100
  const fmt = (v: number) => fmtNum(v, data.valueFormat)
  const draw: Overrides['draw'] = ({ x, y, slot }) => {
    const w = slot / (n + gap)
    data.series.forEach((s, k) => {
      const d = def.series[k], tips: string[] = []
      const m: SceneMarks = { series: k, index: [], x: [], y: [], w: [], h: [], tip: (j) => tips[j] }
      p.marks.push(m)
      p.as(`series:${k}`, () => stats[k].forEach((b, c) => {
        if (!b) return
        const x0 = x(c) - (n * w) / 2 + k * w + w * 0.08, bw = w * 0.84, mid = x0 + bw / 2, line = p.line(d?.line, s.color), mark = p.line(d?.line, 'text')
        const whisk = (from: number, to: number) => (from === to ? '' : `M${r1(mid)} ${r1(y(from))}V${r1(y(to))}M${r1(mid - bw / 4)} ${r1(y(to))}h${r1(bw / 2)}`)
        const path = whisk(b.q1, b.low) + whisk(b.q3, b.high)
        if (path) p.add({ t: 'path', d: path, ...line })
        const top = Math.min(y(b.q1), y(b.q3)), h = Math.abs(y(b.q3) - y(b.q1))
        p.add({ t: 'rect', x: r1(x0), y: r1(top), w: r1(bw), h: r1(Math.max(1, h)), ...p.fill({ ...d?.fill, color: undefined }, s.color), ...line })
        p.add({ t: 'path', d: `M${r1(x0)} ${r1(y(b.median))}h${r1(bw)}`, ...mark })
        if (opts.innerPoints) for (const v of b.inner.slice(0, 500)) p.add({ t: 'circle', cx: r1(mid), cy: r1(y(v)), r: 2, fill: s.color, stroke: 'text', sw: 0.5 })
        for (const v of b.outliers.slice(0, 500)) p.add({ t: 'circle', cx: r1(mid), cy: r1(y(v)), r: 2.5, fill: s.color, ...(d?.line?.color ? line : {}) })
        if (opts.mean !== false) p.add({ t: 'path', d: `M${r1(mid - 3.5)} ${r1(y(b.mean) - 3.5)}l7 7m0 -7l-7 7`, stroke: 'text', sw: 1.25 })
        m.index.push(c); m.x.push(x0); m.y.push(top); m.w!.push(bw); m.h!.push(h)
        tips.push(`${s.name}${cats[c] ? `, ${cats[c]}` : ''}\nMaximum: ${fmt(b.high)}\nUpper quartile: ${fmt(b.q3)}\nMedian: ${fmt(b.median)}\nMean: ${fmt(b.mean)}\nLower quartile: ${fmt(b.q1)}\nMinimum: ${fmt(b.low)}`)
      }))
      if (opts.meanLine && cats.length > 1) p.add({ t: 'path', el: `series:${k}`, d: stats[k].map((b, c) => (b ? `${c ? 'L' : 'M'}${r1(x(c) - (n * w) / 2 + (k + 0.5) * w)} ${r1(y(b.mean))}` : '')).join('').replace(/^L/, 'M'), stroke: s.color, sw: 1.5 })
    })
  }
  const empty = data.series.map((s) => ({ ...s, values: cats.map(() => null), type: 'column' as const, secondary: false }))
  const sub = p.with({ ...def, type: 'column', stacked: 'none', axes: lowLabels(def.axes), series: def.series.map((s) => ({ values: s.values })) }, { ...data, categories: cats, levels: undefined, dates: undefined, series: empty })
  return drawAxesChart(sub, box, { range: lo === Infinity ? [0, 1] : [lo, hi], draw })
}

export function drawFunnel(p: Painter, box: Box): Drawn {
  const { def, data } = p, s = data.series[0], n = s.values.length, lab = new SeriesLabels(p, 0), own = pointFormats(def, 0), d = def.series[0]
  const f = def.axes?.cat ?? {}, named = !f.hidden && f.labels !== 'none', st = p.text(f.text, LABEL_SIZE)
  const w0 = named ? Math.min(box.w * 0.35, maxOf([0, ...data.categories.map((c) => textWidth(c, st.size))])) + 8 : 0
  const l = def.plotLayout
  const plot: Box = l ? { x: l.x * p.width, y: l.y * p.height, w: l.w * p.width, h: l.h * p.height } : { x: box.x + w0, y: box.y, w: Math.max(10, box.w - w0), h: box.h }
  p.element('plot', 'Plot area', plot)
  p.as('plot', () => p.box(def.plotArea, plot))
  let most = 0
  for (const v of s.values) most = Math.max(most, Math.abs(v ?? 0))
  const slot = plot.h / Math.max(1, n), every = slot < 4 ? Math.ceil((st.size * 1.1) / slot) : 1, h = Math.max(0.5, slot / (1 + (def.gapWidth ?? autoGap(def)) / 100))
  const m: SceneMarks = { series: 0, index: [], x: [], y: [], w: [], h: [], tip: (j) => { const i = m.index[j]; return `${categoryName(data, i)}: ${fmtNum(s.values[i]!, s.format ?? data.valueFormat)}${s.values[0] ? ` (${fmtNum(s.values[i]! / s.values[0], '0%')})` : ''}` } }
  p.marks.push(m)
  s.values.forEach((v, i) => {
    const y = plot.y + i * slot + (slot - h) / 2, w = most ? (Math.abs(v ?? 0) / most) * plot.w : 0, x = plot.x + (plot.w - w) / 2, pt = own.get(i)
    const fill = p.fill(layered(d?.fill, pt?.fill), s.color)
    if (v !== null) {
      p.as('series:0', () => p.add({ t: 'rect', x: r1(x), y: r1(y), w: r1(Math.max(1, w)), h: r1(h), ...fill, ...p.line(layered(d?.line, pt?.line), undefined) }))
      m.index.push(i); m.x.push(x); m.y.push(y); m.w!.push(w); m.h!.push(h)
      const lb = lab.of(i)
      if (lb) { const t = lab.text(lb, i, { value: v }), out = textWidth(t, LABEL_SIZE) > w - 6; lab.draw(lb, i, t, out ? x + w + 5 : x + w / 2, y + h / 2, out ? 'start' : 'middle', 'middle', out ? undefined : fill.fill) }
    }
    if (named && i % every === 0) p.as('axis:cat', () => p.write(ellipsize(categoryName(data, i), st.size, Math.max(20, plot.x - box.x - 6)), plot.x - 6, y + h / 2, st, 'end', 'middle'))
  })
  if (named) p.element('axis:cat', 'Category axis', { x: plot.x - w0, y: plot.y, w: w0, h: plot.h })
  return { plot }
}

// ---------------------------------------------------------------------------
// hierarchies
// ---------------------------------------------------------------------------

export interface TreeNode { name: string; value: number; /** Point of the series (leaves). */ index: number; children: TreeNode[]; /** Number of its top branch. */ top: number }

/** The categories as a tree: outer levels group what follows them until the next name. */
export function categoryTree(data: ChartData): TreeNode {
  const root: TreeNode = { name: '', value: 0, index: -1, children: [], top: -1 }, s = data.series[0]
  const now: string[] = [], named = new Map<TreeNode, Map<string, TreeNode>>()
  s?.values.forEach((v, i) => {
    ;(data.levels ?? []).forEach((l, k) => { if (l[i]) { now[k] = l[i]; now.length = k + 1 } })
    if (v === null || !(v > 0)) return
    const path = [...now, data.categories[i] ?? ''].filter(Boolean)
    if (!path.length) path.push(String(i + 1))
    let node = root
    path.forEach((name, d) => {
      // The first child of a name is the one that branches out.
      let known = named.get(node)
      if (!known) named.set(node, (known = new Map()))
      let next = known.get(name)
      if (next && d === path.length - 1 && !next.children.length) next = undefined
      if (!next) { next = { name, value: 0, index: d === path.length - 1 ? i : -1, children: [], top: d ? node.top : root.children.length }; node.children.push(next); if (!known.has(name)) known.set(name, next) }
      next.value += v
      node = next
    })
    root.value += v
  })
  return root
}

/** Squarified layout: tiles as close to squares as possible, largest first. */
export function squarify(values: number[], box: Box): Box[] {
  const order = values.map((_, i) => i).sort((a, b) => values[b] - values[a]), out: Box[] = new Array(values.length)
  const total = values.reduce((a, b) => a + b, 0)
  if (!total || box.w <= 0 || box.h <= 0) return values.map(() => ({ x: box.x, y: box.y, w: 0, h: 0 }))
  const k = (box.w * box.h) / total
  let { x, y, w, h } = box
  for (let from = 0; from < order.length;) {
    const side = Math.min(w, h)
    let to = from, sum = 0, worst = Infinity
    while (to < order.length) {
      const next = sum + values[order[to]] * k, big = values[order[from]] * k, small = values[order[to]] * k
      const bad = Math.max((side * side * big) / (next * next), (next * next) / (side * side * small))
      if (bad > worst) break
      worst = bad; sum = next; to++
    }
    const thick = side ? sum / side : 0
    let at = 0
    for (; from < to; from++) {
      const len = thick ? (values[order[from]] * k) / thick : 0
      out[order[from]] = w >= h ? { x, y: y + at, w: thick, h: len } : { x: x + at, y, w: len, h: thick }
      at += len
    }
    if (w >= h) { x += thick; w -= thick } else { y += thick; h -= thick }
  }
  return out
}

const hierarchyTip = (p: Painter, node: TreeNode, root: TreeNode, path: string) => `${path}: ${fmtNum(node.value, p.data.series[0].format ?? p.data.valueFormat)} (${fmtNum(node.value / root.value, '0.0%')})`

/** A colour of the series is the colour of everything, as in Excel. */
export const oneColor = (def: ChartDef): boolean => def.varyColors === false || !!def.series[0]?.color

export function drawTreemap(p: Painter, box: Box): Drawn {
  const { def, data } = p, root = categoryTree(data), lab = new SeriesLabels(p, 0), own = pointFormats(def, 0), tips: string[] = []
  const l = def.plotLayout, plot: Box = l ? { x: l.x * p.width, y: l.y * p.height, w: l.w * p.width, h: l.h * p.height } : box
  p.element('plot', 'Plot area', plot)
  const m: SceneMarks = { series: 0, index: [], x: [], y: [], w: [], h: [], tip: (j) => tips[j] }
  p.marks.push(m)
  const single = oneColor(def)
  const texts: (() => void)[] = []
  const walk = (node: TreeNode, b: Box, depth: number, path: string) => {
    if (b.w < 0.5 || b.h < 0.5) return
    if (!node.children.length) {
      const pt = own.get(node.index), fill = p.fill(layered(def.series[0]?.fill, pt?.fill), single ? data.series[0].color : auto(p, node.top))
      p.add({ t: 'rect', x: r1(b.x), y: r1(b.y), w: r1(b.w), h: r1(b.h), ...fill, ...p.line(layered(def.series[0]?.line, pt?.line), 'bg', 1.5) })
      m.index.push(node.index); m.x.push(b.x); m.y.push(b.y); m.w!.push(b.w); m.h!.push(b.h)
      tips.push(hierarchyTip(p, node, root, path))
      const lb = lab.any ? lab.of(node.index) : undefined
      if (lb && b.h > LABEL_SIZE && b.w > 18) texts.push(() => { const st = LABEL_SIZE - 1; lab.draw(lb, node.index, ellipsize(lab.text(lb, node.index, { value: data.series[0].values[node.index], x: node.name }), st, b.w - 6), b.x + 5, b.y + b.h - 3, 'start', 'bottom', fill.fill) })
      return
    }
    let inner = b
    if (depth === 1 && def.parentLabels !== 'none') {
      const st = p.text(undefined, LABEL_SIZE)
      if (def.parentLabels === 'banner' && b.h > LABEL_SIZE * 2.5) {
        const h = LABEL_SIZE * 1.6
        texts.push(() => p.write(ellipsize(node.name, st.size, b.w - 8), b.x + 4, b.y + h / 2, st, 'start'))
        inner = { ...b, y: b.y + h, h: b.h - h }
      } else if (b.w > 30 && b.h > LABEL_SIZE * 2) texts.push(() => p.write(ellipsize(node.name, 15, b.w - 8), b.x + b.w / 2, b.y + b.h / 2, { ...st, size: 15, fill: '#FFFFFF', bold: true }))
    }
    squarify(node.children.map((c) => c.value), inner).forEach((t, i) => walk(node.children[i], t, depth + 1, path ? `${path} › ${node.children[i].name}` : node.children[i].name))
  }
  p.as('series:0', () => walk(root, plot, 0, ''))
  // Two names in one place: the leaf label wins over the overlapping parent.
  texts.forEach((f) => f())
  return { plot }
}

export function drawSunburst(p: Painter, box: Box): Drawn {
  const { def, data } = p, root = categoryTree(data), lab = new SeriesLabels(p, 0), own = pointFormats(def, 0), tips: string[] = []
  const depth = Math.max(1, (data.levels?.length ?? 0) + 1), l = def.plotLayout
  const area: Box = l ? { x: l.x * p.width, y: l.y * p.height, w: l.w * p.width, h: l.h * p.height } : box
  const cx = area.x + area.w / 2, cy = area.y + area.h / 2, R = Math.max(4, Math.min(area.w, area.h) / 2 - 2), hole = R / (depth + 1), ring = hole
  const plot = { x: cx - R, y: cy - R, w: R * 2, h: R * 2 }
  p.element('plot', 'Plot area', plot)
  const m: SceneMarks = { series: 0, index: [], x: [], y: [], arcs: [], tip: (j) => tips[j] }
  p.marks.push(m)
  const texts: (() => void)[] = []
  const walk = (node: TreeNode, a0: number, a1: number, d: number, path: string) => {
    if (d) {
      const r0 = hole + (d - 1) * ring, rr = r0 + ring, pt = node.index >= 0 ? own.get(node.index) : undefined
      const fill = p.fill(layered(def.series[0]?.fill, pt?.fill), oneColor(def) ? data.series[0].color : auto(p, node.top))
      p.add({ t: 'path', d: arcPath(cx, cy, rr, r0, a0, a1), ...fill, ...p.line(layered(def.series[0]?.line, pt?.line), (a1 - a0) * rr < 2 ? undefined : 'bg', 1.5) })
      m.index.push(node.index); m.x.push(cx + ((r0 + rr) / 2) * Math.cos((a0 + a1) / 2)); m.y.push(cy + ((r0 + rr) / 2) * Math.sin((a0 + a1) / 2)); m.arcs!.push({ cx, cy, r0, r1: rr, a0, a1 })
      tips.push(hierarchyTip(p, node, root, path))
      const lb = lab.any ? (node.index >= 0 ? lab.of(node.index) : def.dataLabels || def.series[0]?.labels ? {} : undefined) : undefined
      if (lb && (a1 - a0) * ((r0 + rr) / 2) > LABEL_SIZE) {
        const mid = (a0 + a1) / 2, flip = Math.cos(mid) < 0
        texts.push(() => { const st = p.text(lb.text, LABEL_SIZE - 1.5, '#FFFFFF'); p.as(`label:0:${node.index}`, () => p.write(ellipsize(node.index >= 0 ? lab.text(lb, node.index, { value: data.series[0].values[node.index], x: node.name }) : node.name, st.size, ring - 6), cx + ((r0 + rr) / 2) * Math.cos(mid), cy + ((r0 + rr) / 2) * Math.sin(mid), st, 'middle', 'middle', (mid * 180) / Math.PI + (flip ? 180 : 0))) })
      }
    }
    let a = a0
    for (const c of [...node.children].sort((x, y) => y.value - x.value)) { const b = a + (c.value / node.value) * (a1 - a0); walk(c, a, b, d + 1, path ? `${path} › ${c.name}` : c.name); a = b }
  }
  p.as('series:0', () => walk(root, -Math.PI / 2, Math.PI * 1.5, 0, ''))
  texts.forEach((f) => f())
  return { plot }
}

// ---------------------------------------------------------------------------
// surface, seen from above
// ---------------------------------------------------------------------------

/** Value bands of a surface: one colour each. */
export function surfaceBands(p: Painter): { scale: AxisScale; bands: { from: number; to: number; label: string; color: Paint }[] } {
  let lo = Infinity, hi = -Infinity
  for (const s of p.data.series) for (const v of s.values) if (v !== null) { if (v < lo) lo = v; if (v > hi) hi = v }
  const scale = niceScale(lo, hi, { maxTicks: 6 }), f = p.def.axes?.val?.numberFormat ?? p.data.valueFormat
  return { scale, bands: scale.ticks.slice(0, -1).map((t, i) => ({ from: t, to: scale.ticks[i + 1], label: `${fmtNum(t, f)}-${fmtNum(scale.ticks[i + 1], f)}`, color: auto(p, i) })) }
}

export function drawSurface(p: Painter, box: Box): Drawn {
  const { data, def } = p, rows = data.series.length, cols = data.categories.length, st = p.text(undefined, LABEL_SIZE)
  const { scale, bands } = surfaceBands(p)
  const right = Math.min(box.w * 0.3, Math.max(0, ...data.series.map((s) => textWidth(s.name, st.size)))) + 10
  const plot: Box = { x: box.x + 10, y: box.y + 4, w: Math.max(10, box.w - right - 16), h: Math.max(10, box.h - st.size * 1.7) }
  p.element('plot', 'Plot area', plot)
  if (cols < 2 || rows < 2) { p.write('A surface needs at least two series and two categories', box.x + box.w / 2, box.y + box.h / 2, st); return { plot } }
  const cell = Math.max(2, Math.ceil(Math.sqrt((plot.w * plot.h) / 12_000))), nx = Math.ceil(plot.w / cell), ny = Math.ceil(plot.h / cell)
  const at = (u: number, v: number): number => {
    const c = Math.min(cols - 2, Math.floor(u)), r = Math.min(rows - 2, Math.floor(v)), fu = u - c, fv = v - r
    const z = (rr: number, cc: number) => data.series[rr].values[cc] ?? 0
    return (z(r, c) * (1 - fu) + z(r, c + 1) * fu) * (1 - fv) + (z(r + 1, c) * (1 - fu) + z(r + 1, c + 1) * fu) * fv
  }
  const bandOf = (v: number) => { const b = Math.floor((v - scale.min) / scale.step); return Math.max(0, Math.min(bands.length - 1, b)) }
  const paths = bands.map(() => '')
  const grid: number[][] = []
  for (let j = 0; j < ny; j++) {
    const line: number[] = [], v = ((ny - j - 0.5) / ny) * (rows - 1)
    for (let i = 0; i < nx; i++) line.push(bandOf(at(((i + 0.5) / nx) * (cols - 1), v)))
    grid.push(line)
    if (!def.wireframe) for (let i = 0; i < nx;) { let e = i; while (e < nx && line[e] === line[i]) e++; paths[line[i]] += `M${r1(plot.x + i * cell)} ${r1(plot.y + j * cell)}h${(e - i) * cell}v${cell + 0.4}h${-(e - i) * cell}Z`; i = e }
    else { for (let i = 1; i < nx; i++) if (line[i] !== line[i - 1]) paths[Math.max(line[i], line[i - 1])] += `M${r1(plot.x + i * cell)} ${r1(plot.y + j * cell)}v${cell}`; if (j) line.forEach((b, i) => { if (b !== grid[j - 1][i]) paths[Math.max(b, grid[j - 1][i])] += `M${r1(plot.x + i * cell)} ${r1(plot.y + j * cell)}h${cell}` }) }
  }
  p.as('series:0', () => paths.forEach((d, i) => { if (d) p.add(def.wireframe ? { t: 'path', d, stroke: bands[i].color, sw: 1.5, clip: true } : { t: 'path', d, fill: bands[i].color, clip: true }) }))
  const X = (c: number) => plot.x + (c / (cols - 1)) * plot.w, Y = (r: number) => plot.y + plot.h - (r / (rows - 1)) * plot.h
  if (def.gridlines !== false) p.as('grid:val', () => p.add({ t: 'path', d: data.categories.map((_, c) => `M${r1(X(c))} ${r1(plot.y)}v${r1(plot.h)}`).join('') + data.series.map((_, r) => `M${r1(plot.x)} ${r1(Y(r))}h${r1(plot.w)}`).join(''), stroke: 'axis', sw: 0.5 }))
  p.as('axis:cat', () => { const w = plot.w / (cols - 1), every = Math.max(1, Math.ceil(Math.max(...data.categories.map((c) => textWidth(c, st.size) + 6)) / w)); data.categories.forEach((c, i) => { if (i % every === 0) p.write(c, X(i), plot.y + plot.h + 5, st, 'middle', 'top') }) })
  p.as('axis:series', () => data.series.forEach((s, r) => p.write(ellipsize(s.name, st.size, right - 8), plot.x + plot.w + 6, Y(r), st, 'start')))
  data.series.forEach((s, r) => { const m: SceneMarks = { series: r, index: s.values.map((_, i) => i), x: s.values.map((_, i) => X(i)), y: s.values.map(() => Y(r)), tip: (j) => `${s.name}\n${data.categories[j]}: ${fmtNum(s.values[j] ?? 0, s.format ?? data.valueFormat)}` }; p.marks.push(m) })
  return { plot, valueScale: scale }
}

/** Charts with axes: column, bar, line, area, stock, combo, scatter, bubble, and what hangs on their series. */
import type { ChartDef, ChartType } from '../model/types'
import { categoryGroups, crossPx, dateMarks, dateSlots, drawAxis, drawGrid, layoutAxes, place, px, valueMarks, type Axis, type AxisPair, type DateSlots } from './axes'
import { chartColor } from './colors'
import type { ChartData, SeriesData } from './data'
import { autoBetween, autoGap, autoOverlap } from './defaults'
import { barLabelAt, categoryName, pointFormats, pointLabelAt, SeriesLabels } from './labels'
import { autoColor } from './palette'
import { axisScale, type AxisScale } from './scale'
import { AUTO_SYMBOLS, fmtNum, LABEL_SIZE, linePath, r1, smoothPath, textWidth, ellipsize, type Box, type Paint, type Painter, type SceneMarks } from './shapes'
import { errorAmounts, fitTrendline } from './stats'
import type { AxisFormat, AxisId, MarkerSymbol, PointFormat } from './types'

export interface Stack {
  lo: (number | null)[][]
  hi: (number | null)[][]
}

/**
 * Per-series [lo, hi] extents of each point after stacking (percent => 0..1). Series only stack with
 * series of the same effective plot type on the same axis (combo: columns stack with columns, the
 * line on the secondary axis stands alone). Unstacked lines have lo = hi (no zero baseline).
 */
export function stackSeries(series: SeriesData[], n: number, mode: 'none' | 'stacked' | 'percent'): Stack {
  const lo = series.map(() => new Array<number | null>(n).fill(null))
  const hi = series.map(() => new Array<number | null>(n).fill(null))
  const groups = new Map<string, number[]>()
  series.forEach((s, k) => {
    const key = `${s.type === 'bar' ? 'column' : s.type}|${s.secondary ? 2 : 1}`
    const g = groups.get(key)
    if (g) g.push(k)
    else groups.set(key, [k])
  })
  for (const members of groups.values()) {
    for (let i = 0; i < n; i++) {
      let pos = 0
      let neg = 0
      let total = 0
      if (mode === 'percent') for (const k of members) total += Math.abs(series[k].values[i] ?? 0)
      for (const k of members) {
        const s = series[k]
        const raw = s.values[i]
        if (raw === null || raw === undefined) continue
        if (mode === 'none' || s.type === 'scatter') {
          lo[k][i] = isPoint(s.type) ? raw : 0
          hi[k][i] = raw
          continue
        }
        const v = mode === 'percent' ? (total ? raw / total : 0) : raw
        // Bars pile up on their own side of zero; lines and areas simply add up.
        if (s.type === 'line' || s.type === 'area' || v >= 0) {
          lo[k][i] = pos
          hi[k][i] = pos + v
          pos += v
        } else {
          lo[k][i] = neg
          hi[k][i] = neg + v
          neg += v
        }
      }
    }
  }
  return { lo, hi }
}
const isPoint = (t: ChartType) => t === 'line' || t === 'radar' || t === 'scatter' || t === 'bubble' || t === 'stock'
const isBar = (t: ChartType) => t === 'column' || t === 'bar'

type Pt = [number, number] | null

const VERTICAL_NAMES: Partial<Record<AxisId, string>> = { cat: 'Vertical axis', val: 'Horizontal axis', cat2: 'Secondary vertical axis', val2: 'Secondary horizontal axis' }

/** Points whose colour or outline differs from the rest of the series. */
interface Look { fill?: Paint; fo?: number; stroke?: Paint; sw?: number; dash?: string; so?: number }

/** What the special charts change about a column chart. */
export interface Overrides {
  /** Bars from … to, per series and point. */
  stack?: Stack
  /** Colour per point. */
  colors?: string[]
  /** Value range, when it is not that of the plotted values. */
  range?: [number, number]
  tip?(k: number, i: number): string
  /** Draws the points itself. */
  draw?(at: { plot: Box; x(i: number): number; y(v: number): number; slot: number }): void
}

export function drawAxesChart(p: Painter, box: Box, over: Overrides = {}): { plot: Box; valueScale?: AxisScale } {
  const { def, data } = p
  const xy = def.type === 'scatter' || def.type === 'bubble'
  const horizontal = !xy && (def.type === 'bar' || (def.type === 'combo' && data.series.every((s) => s.type === 'bar')))
  const mode = def.stacked ?? 'none', pct = mode === 'percent'
  const n = data.categories.length
  const stack = over.stack ?? stackSeries(data.series, n, mode)
  // Lines of a combo chart are never piled up, whatever the columns do.
  if (def.type === 'combo' && mode !== 'none' && !over.stack) data.series.forEach((s, k) => { if (s.type === 'line') { stack.lo[k] = s.values.slice(); stack.hi[k] = s.values.slice(); while (stack.hi[k].length < n) { stack.lo[k].push(null); stack.hi[k].push(null) } } })
  const stock = data.series.map((_, k) => k).filter((k) => data.series[k].type === 'stock')
  const isStock = def.type === 'stock' && (stock.length === 3 || stock.length === 4)
  const ax = def.axes ?? {}
  const group = (k: number): 0 | 1 => (data.series[k].secondary ? 1 : 0)
  const second = data.series.some((s) => s.secondary)
  // Without a secondary axis of its own a series is measured on the primary one, as in Excel.
  const own = { val2: second && ax.val2?.hidden !== true, cat2: second && ax.cat2?.hidden === false }
  const onVal = (k: number): AxisId => (group(k) && own.val2 ? 'val2' : 'val'), onCat = (k: number): AxisId => (group(k) && own.cat2 ? 'cat2' : 'cat')

  // --- category or x axes
  const xOf = (s: SeriesData): (number | null)[] => s.xValues ?? s.values.map((_, i) => i + 1)
  const forward = Math.max(0, ...def.series.flatMap((s) => (s.trendlines ?? []).map((t) => t.forward ?? 0))), backward = Math.max(0, ...def.series.flatMap((s) => (s.trendlines ?? []).map((t) => t.backward ?? 0)))
  const only = (t: ChartType) => data.series.length > 0 && data.series.every((s) => s.type === t)
  const make = (id: AxisId, runsX: boolean): Axis => {
    const f: AxisFormat = ax[id] ?? {}
    const title = data.titles?.[id] || (id === 'cat' ? (horizontal ? def.yAxisTitle : def.xAxisTitle) : id === 'val' ? (horizontal ? def.xAxisTitle : def.yAxisTitle) : f.title)
    return { id, f, runsX, slots: 1, between: true, marks: [], outer: [], st: p.text(f.text, LABEL_SIZE), rot: 0, wrapped: null, shown: !f.hidden, labelled: !f.hidden && f.labels !== 'none', a: 0, b: 0, room: 0, ...(title ? { title } : {}) }
  }
  const len = { x: Math.max(40, box.w - 40), y: Math.max(30, box.h - LABEL_SIZE * 2) }
  const ticks = (runsX: boolean) => Math.max(2, Math.min(10, Math.floor((runsX ? len.x / 40 : len.y / 17) * (LABEL_SIZE / Math.max(6, p.text(ax[runsX === horizontal ? 'val' : 'cat']?.text, LABEL_SIZE).size)))))
  const wantsMinor = (f: AxisFormat) => !!f.minorGrid || (!!f.minorTick && f.minorTick !== 'none')
  let dates: DateSlots | null = null
  const shift = xy ? 0 : Math.ceil(backward)
  const catAxis = (id: AxisId): Axis => {
    const x = make(id, !horizontal)
    if (xy) {
      let lo = Infinity, hi = -Infinity
      data.series.forEach((s, k) => {
        if (onCat(k) !== id) return
        const xs = xOf(s)
        s.values.forEach((y, i) => { const v = xs[i]; if (y !== null && v !== null && v !== undefined) { if (v < lo) lo = v; if (v > hi) hi = v } })
      })
      if (lo === Infinity) { lo = 0; hi = 1 }
      x.scale = axisScale(lo - backward, hi + forward, x.f, { maxTicks: ticks(true), minor: wantsMinor(x.f) })
      valueMarks(x, data.xFormat)
      return x
    }
    x.between = ax[id === 'cat' ? 'val' : 'val2']?.between ?? (!!data.levels || (autoBetween(def) && !only('area')))
    if (data.dates && x.f.type !== 'text' && !data.levels) dates = dateSlots(data.dates, x.f)
    x.slots = Math.max(1, (dates ? dates.slots : n) + shift + Math.ceil(forward))
    if (dates) x.days = true
    if (dates) x.marks = dateMarks(dates, x.f, data.categoryFormat, horizontal ? len.y : len.x, x.st.size).map((m) => ({ ...m, u: m.u + shift }))
    else {
      const flat = data.levels && x.f.multiLevel === false
      const relabel = data.numericCategories && x.f.numberFormat
      x.marks = data.categories.map((text, i) => ({ u: i + shift, text: relabel && text !== '' && Number.isFinite(Number(text)) ? fmtNum(Number(text), x.f.numberFormat) : flat ? categoryName(data, i) : text }))
      if (data.levels && !flat) x.outer = categoryGroups(data).reverse()
    }
    return x
  }
  const cat = catAxis('cat'), cat2 = own.cat2 ? catAxis('cat2') : null
  const slotAt = (i: number): number | null => (dates ? (dates.at[i] === null ? null : dates.at[i]! + shift) : i + shift)

  // --- value axes
  const errors = data.series.map((s, k) => (def.series[k]?.errorBars ?? []).map((e, j) => ({ e, j, ...errorAmounts(e, e.axis === 'x' ? xOf(s) : s.values, s.errors?.[j] ?? undefined) })))
  const valAxis = (id: AxisId, like?: Axis): Axis => {
    const x = make(id, horizontal)
    const members = data.series.map((_, k) => k).filter((k) => onVal(k) === id)
    let lo = Infinity, hi = -Infinity
    const see = (v: number | null | undefined) => { if (v !== null && v !== undefined && Number.isFinite(v)) { if (v < lo) lo = v; if (v > hi) hi = v } }
    for (const k of members) {
      stack.lo[k].forEach(see)
      stack.hi[k].forEach(see)
      if (!pct) for (const e of errors[k]) if (e.e.axis !== 'x') stack.hi[k].forEach((v, i) => { if (v === null) return; const c = e.centre ?? v; if (e.e.show !== 'minus') see(c + (e.plus[i] ?? 0)); if (e.e.show !== 'plus') see(c - (e.minus[i] ?? 0)) })
    }
    if (over.range) [lo, hi] = over.range
    if (lo === Infinity) { lo = 0; hi = 1 }
    if (x.f.log) { lo = Infinity; for (const k of members) for (const v of stack.hi[k]) if (v !== null && v > 0 && v < lo) lo = v }
    const zero = !over.range && members.some((k) => isBar(data.series[k].type) || data.series[k].type === 'area')
    x.scale = axisScale(lo, hi, x.f, { maxTicks: like?.scale && !like.scale.log ? Math.max(2, like.scale.ticks.length - 1) : ticks(horizontal), includeZero: zero && !(isStock && id === 'val2'), minor: wantsMinor(x.f), ...(pct ? { fixedMin: lo < 0 ? -1 : 0, fixedMax: hi > 0 ? 1 : 0 } : {}) })
    const first = members.find((k) => data.series[k].values.some((y) => y !== null)) ?? members[0]
    valueMarks(x, pct ? '0%' : first === undefined ? undefined : data.series[first].format ?? (first === 0 ? data.valueFormat : undefined))
    return x
  }
  const val = valAxis('val'), val2 = own.val2 ? valAxis('val2', val) : null
  const axes: Record<AxisId, Axis | null> = { cat, val, cat2, val2 }
  const pairs: AxisPair[] = [{ x: cat, other: val }, { x: val, other: cat }]
  if (cat2) pairs.push({ x: cat2, other: val2 ?? val })
  if (val2) pairs.push({ x: val2, other: cat2 ?? cat })

  // --- layout
  const table = def.dataTable && !xy && !horizontal && !dates ? tableSize(p, box) : undefined
  const { plot } = layoutAxes(p, box, pairs, table)
  if (plot.w < 10 || plot.h < 10) return { plot, valueScale: val.scale }
  for (const { x } of pairs) place(x, plot)
  p.element('plot', 'Plot area', plot)
  p.as('plot', () => p.box(def.plotArea, plot))

  // --- gridlines
  for (const { x } of pairs) {
    const major = x.id === 'val' ? def.gridlines !== false : x.f.majorGrid ?? (xy && x.id === 'cat' && def.gridlines !== false)
    drawGrid(p, x, plot, major, !!x.f.minorGrid)
  }

  // --- series
  const labels: (() => void)[] = []
  const place2 = (k: number) => ({ c: axes[onCat(k)]!, v: axes[onVal(k)]! })
  const xOfPoint = (k: number, i: number): number | null => {
    const s = data.series[k], { c } = place2(k)
    if (!xy && s.type !== 'scatter') { const u = slotAt(i); return u === null ? null : px(c, u) }
    const v = xOf(s)[i]
    if (v === null || v === undefined || !Number.isFinite(v)) return null
    return c.scale ? px(c, v) : px(c, v - 1 + shift)
  }
  const at = (k: number, i: number, v: number | null | undefined): Pt => {
    if (v === null || v === undefined || !Number.isFinite(v)) return null
    const a = xOfPoint(k, i)
    if (a === null) return null
    const b = px(place2(k).v, v)
    return horizontal ? [b, a] : [a, b]
  }
  /** Points in the order of the axis: dates need not be sorted in the sheet. */
  const orderOf = (k: number): number[] => {
    const idx = data.series[k].values.map((_, i) => i)
    return dates && data.series[k].type !== 'scatter' ? idx.filter((i) => slotAt(i) !== null).sort((a, b) => slotAt(a)! - slotAt(b)! || a - b) : idx
  }
  const line = (k: number, vals: (number | null)[]): Pt[] => {
    const out = orderOf(k).map((i) => at(k, i, vals[i]))
    return def.blanks === 'span' ? out.filter((q) => q) : out
  }
  const valueText = (k: number, i: number) => fmtNum(data.series[k].values[i]!, data.series[k].format ?? data.valueFormat)
  const tip = (k: number, i: number) => {
    const s = data.series[k]
    if (over.tip) return over.tip(k, i)
    if (xy) return `${s.name}\n(${fmtNum(xOf(s)[i]!, data.xFormat)}, ${valueText(k, i)})${def.type === 'bubble' ? `\nSize: ${fmtNum(s.sizes?.[i] ?? 0, undefined)}` : ''}`
    let share = ''
    if (pct && stack.hi[k][i] !== null) share = ` (${fmtNum(Math.abs(stack.hi[k][i]! - (stack.lo[k][i] ?? 0)), '0.0%')})`
    return `${s.name}\n${categoryName(data, i)}: ${valueText(k, i)}${share}`
  }
  const marks = (k: number): SceneMarks => { const m: SceneMarks = { series: k, index: [], x: [], y: [], tip: (j) => tip(k, m.index[j]) }; p.marks.push(m); return m }
  const cut = (x: Axis) => x.f.min !== undefined || x.f.max !== undefined || !!x.scale?.log
  const clipFor = (k: number) => cut(place2(k).v) || cut(place2(k).c)

  // Lines connecting high and low, first and last series.
  const lineSeries = data.series.map((_, k) => k).filter((k) => data.series[k].type === 'line' || data.series[k].type === 'stock')
  const slotPx = Math.abs(cat.b - cat.a) / Math.max(1, cat.slots)
  const behind = () => {
    const hilo = def.highLowLines ?? (isStock ? {} : undefined), updown = def.upDownBars ?? (isStock && stock.length === 4 ? {} : undefined)
    const drop = def.dropLines
    if (drop) p.as('drop', () => {
      const members = data.series.map((_, k) => k).filter((k) => data.series[k].type === 'line' || data.series[k].type === 'area')
      let d = ''
      for (let i = 0; i < n; i++) {
        let best: Pt = null, top = -Infinity
        for (const k of members) { const v = stack.hi[k][i]; if (v !== null && v > top) { top = v; best = at(k, i, v) } }
        if (best) d += `M${r1(best[0])} ${r1(best[1])}${horizontal ? `H${r1(crossPx(cat, val))}` : `V${r1(crossPx(cat, val))}`}`
      }
      if (d) p.add({ t: 'path', d, ...p.line(drop, 'muted') })
    })
    const use = isStock ? stock : lineSeries
    if (!use.length) return
    if (hilo) p.as('hilo', () => {
      let d = ''
      for (let i = 0; i < n; i++) {
        let lo: number | null = null, hi: number | null = null
        for (const k of use) { const v = stack.hi[k][i]; if (v === null) continue; if (lo === null || v < lo) lo = v; if (hi === null || v > hi) hi = v }
        const a = at(use[0], i, hi), b = at(use[0], i, lo)
        if (a && b) d += `M${r1(a[0])} ${r1(a[1])}V${r1(b[1])}`
      }
      if (d) p.add({ t: 'path', d, ...p.line(hilo, 'muted') })
    })
    if (updown && use.length > 1) p.as('updown', () => {
      const w = Math.max(1, slotPx / (1 + (updown.gapWidth ?? 150) / 100)), first = use[0], last = use[use.length - 1]
      const paths = { up: '', down: '' }
      for (let i = 0; i < n; i++) {
        const o = at(first, i, stack.hi[first][i]), c = at(last, i, stack.hi[last][i])
        if (!o || !c) continue
        paths[c[1] <= o[1] ? 'up' : 'down'] += `M${r1(o[0] - w / 2)} ${r1(Math.min(o[1], c[1]))}h${r1(w)}v${r1(Math.max(1, Math.abs(o[1] - c[1])))}h${-r1(w)}Z`
      }
      if (paths.up) p.add({ t: 'path', d: paths.up, ...p.fill(updown.up?.fill, 'bg'), ...p.line(updown.up?.line, 'text') })
      if (paths.down) p.add({ t: 'path', d: paths.down, ...p.fill(updown.down?.fill, 'text'), ...p.line(updown.down?.line, 'text') })
    })
  }

  const rank = (t: ChartType) => (t === 'area' ? 0 : isBar(t) ? 1 : 2)
  const order = data.series.map((_, k) => k).sort((a, b) => rank(data.series[a].type) - rank(data.series[b].type) || group(a) - group(b) || a - b)
  let connected = false
  for (const k of order) {
    const t = data.series[k].type
    if (!connected && rank(t) === 2) { connected = true; behind() }
    p.clip = clipFor(k)
    if (isBar(t)) bars(k)
    else if (t === 'area') area(k)
    else points(k)
    p.clip = false
  }
  if (!connected) behind()

  if (over.draw) over.draw({ plot, x: (i) => px(cat, i), y: (v) => px(val, v), slot: slotPx })

  // --- axes in front of the series
  const lineOf = (x: Axis): Paint | undefined => (x.scale && !xy ? undefined : 'axis')
  for (const { x, other } of pairs) drawAxis(p, x, other, plot, lineOf(x), !(table && x.id === 'cat'))
  if (horizontal) for (const e of p.elements) { const [kind, id] = e.id.split(':'); const name = VERTICAL_NAMES[id as AxisId]; if (name && kind.startsWith('axis')) e.label = kind === 'axis' ? name : `${name} title` }
  if (table) drawTable(p, plot, cat, table)
  for (const f of labels) f()
  return { plot, valueScale: val.scale }

  // -------------------------------------------------------------------------

  function looks(k: number): { base: Look; of(i: number): Look; special: boolean; format(i: number): PointFormat | undefined } {
    const s = data.series[k], d = def.series[k] ?? { values: '' }, own = pointFormats(def, k)
    const vary = over.colors !== undefined || !!def.varyColors && data.series.length === 1
    const base: Look = { ...p.fill({ ...d.fill, color: undefined }, s.color), ...p.line(d.line, undefined) }
    const invert = !!d.invertIfNegative
    const of = (i: number): Look => {
      const f = own.get(i)
      if (!f && !vary && !invert) return base
      const auto = vary ? over.colors?.[i] ?? chartColor(autoColor(i, def.palette), p.theme) : s.color
      const neg = invert && (s.values[i] ?? 0) < 0 && !f?.fill
      return { ...p.fill(neg ? { color: 'bg1' } : { ...d.fill, color: undefined, ...f?.fill }, auto), ...p.line(neg ? { color: s.color, ...d.line } : { ...d.line, ...f?.line }, undefined) }
    }
    return { base, of, special: vary || invert || [...own.values()].some((f) => f.fill || f.line), format: (i) => own.get(i) }
  }

  function bars(k: number): void {
    const s = data.series[k], { c, v } = place2(k), look = looks(k), id = `series:${k}`
    const mine = data.series.map((_, j) => j).filter((j) => isBar(data.series[j].type) && group(j) === group(k))
    const side = mode === 'none' ? mine.length : 1, g = mode === 'none' ? mine.indexOf(k) : 0
    const gap = ((group(k) ? def.gapWidth2 : undefined) ?? def.gapWidth ?? autoGap(def, horizontal ? 'bar' : 'column')) / 100
    const lap = Math.max(-1, Math.min(1, ((group(k) ? def.overlap2 : undefined) ?? def.overlap ?? autoOverlap(def, horizontal ? 'bar' : 'column')) / 100))
    const slot = Math.abs(c.b - c.a) / Math.max(1, c.slots), units = 1 + (side - 1) * (1 - lap)
    const w = slot / (units + gap), flip = c.b < c.a
    const from = (centre: number) => { const start = -(units * w) / 2 + g * w * (1 - lap); return centre + (flip ? -start - w : start) }
    const lo = stack.lo[k], hi = stack.hi[k]
    const clampLo = Math.min(v.a, v.b), clampHi = Math.max(v.a, v.b), lim = (q: number) => Math.max(clampLo, Math.min(clampHi, q))
    // Unstacked bars grow from where the category axis stands.
    const flat = mode === 'none' && !over.stack
    const foot = v.scale!.log ? v.a : lim(mode === 'none' ? crossPx(c, v) : px(v, 0))
    const m = marks(k), lab = new SeriesLabels(p, k)
    m.w = []; m.h = []
    let d = ''
    const single = n > 600 || (w < 1.5 && n > 200)
    const col = new Map<number, [number, number]>()
    const connect: number[][] = []
    p.as(id, () => {
      for (let i = 0; i < n; i++) {
        const value = hi[i]
        if (value === null) continue
        const centre = xOfPoint(k, i)
        if (centre === null) continue
        const e = lim(px(v, value)), a = flat ? foot : lim(px(v, lo[i] ?? 0)), start = from(centre)
        const q = Math.min(a, e), size = Math.abs(e - a), x = horizontal ? q : start, y = horizontal ? start : q, bw = horizontal ? size : w, bh = horizontal ? w : size
        m.index.push(i); m.x.push(x); m.y.push(y); m.w!.push(bw); m.h!.push(bh)
        if (single && !look.special && w < 0.8) {
          // Thousands of bars narrower than a pixel: one line per pixel column.
          const b = Math.floor(start), was = col.get(b)
          col.set(b, was ? [Math.min(was[0], q), Math.max(was[1], q + size)] : [q, q + size])
        } else if (single && !look.special) d += `M${r1(x)} ${r1(y)}h${r1(Math.max(horizontal ? 0.5 : 0, bw))}v${r1(Math.max(horizontal ? 0 : 0.5, bh))}h${-r1(Math.max(horizontal ? 0.5 : 0, bw))}Z`
        else p.add({ t: 'rect', x: r1(x), y: r1(y), w: r1(Math.max(horizontal ? 0.5 : 0, bw)), h: r1(Math.max(horizontal ? 0 : 0.5, bh)), ...look.of(i) })
        if (!flat && def.style?.seriesLines) connect.push([start, e, a])
        if (lab.any && n <= 2000) {
          const l = lab.of(i)
          if (l) labels.push(() => {
            const fwd = value >= (flat ? 0 : lo[i] ?? 0) === (horizontal ? v.b > v.a : v.b < v.a)
            const spot = barLabelAt({ x, y, w: bw, h: bh }, horizontal, fwd, l.position && l.position !== 'bestFit' && !(mode !== 'none' && l.position === 'outsideEnd') ? l.position : mode === 'none' ? 'outsideEnd' : 'center')
            lab.draw(l, i, lab.text(l, i, { value: s.values[i], ...(pct ? { percent: Math.abs(value - (lo[i] ?? 0)) } : {}) }), spot.x, spot.y, spot.anchor, spot.baseline, spot.inside ? look.of(i).fill : undefined, [spot.x, spot.y])
          })
        }
      }
      if (col.size) d = [...col].map(([b, [a, e]]) => (horizontal ? `M${r1(a)} ${b}h${r1(Math.max(0.5, e - a))}v1.1h${-r1(Math.max(0.5, e - a))}Z` : `M${b} ${r1(a)}h1.1v${r1(Math.max(0.5, e - a))}h-1.1Z`)).join('')
      if (d) p.add({ t: 'path', d, ...look.base })
      if (connect.length > 1) {
        const back = c.b < c.a
        p.add({ t: 'path', d: connect.slice(1).map(([s1, e1, a1], j) => { const [s0, e0] = connect[j]; if (over.stack && Math.abs(a1 - e0) < 0.5) e1 = a1; const p0 = back ? s0 : s0 + w, p1 = back ? s1 + w : s1; return horizontal ? `M${r1(e0)} ${r1(p0)}L${r1(e1)} ${r1(p1)}` : `M${r1(p0)} ${r1(e0)}L${r1(p1)} ${r1(e1)}` }).join(''), stroke: over.stack ? 'axis' : 'muted', sw: 1 })
      }
    })
    const place = new Map(m.index.map((i, j) => [i, j]))
    const middle = (i: number): Pt => { const j = place.get(i); return j === undefined ? null : horizontal ? [px(v, hi[i]!), m.y[j] + w / 2] : [m.x[j] + w / 2, px(v, hi[i]!)] }
    extras(k, middle)
  }

  function area(k: number): void {
    const s = data.series[k], { c, v } = place2(k), look = looks(k), d = def.series[k], id = `series:${k}`
    const foot = Math.max(Math.min(v.a, v.b), Math.min(Math.max(v.a, v.b), v.scale!.log ? v.a : crossPx(c, v)))
    const idx = orderOf(k)
    const top: Pt[] = [], bottom: Pt[] = []
    const m = marks(k)
    for (const i of idx) {
      // Empty cells drop to the axis, unless the points are joined.
      if (stack.hi[k][i] === null && def.blanks === 'span') continue
      const a = at(k, i, stack.hi[k][i] ?? 0)
      if (!a) continue
      const low = mode === 'none' ? null : at(k, i, stack.lo[k][i] ?? 0)
      top.push(a)
      bottom.push(low ?? (horizontal ? [foot, a[1]] : [a[0], foot]))
      if (stack.hi[k][i] !== null) { m.index.push(i); m.x.push(a[0]); m.y.push(a[1]) }
    }
    if (!top.length) return
    const width = plot.w
    const upper = linePath(top, width), lower = linePath(bottom.reverse(), width)
    const outline = p.line(d?.line, undefined)
    p.as(id, () => {
      p.add({ t: 'path', d: `${upper}L${lower.slice(1)}Z`, ...p.fill({ ...d?.fill, color: undefined }, s.color), ...outline })
    })
    const lab = new SeriesLabels(p, k)
    if (lab.any && idx.length <= 500) m.index.forEach((i, j) => {
      const l = lab.of(i)
      if (l) labels.push(() => lab.draw(l, i, lab.text(l, i, { value: s.values[i] }), m.x[j], (m.y[j] + (mode === 'none' ? foot : at(k, i, stack.lo[k][i])?.[1] ?? foot)) / 2, 'middle', 'middle', look.base.fill, [m.x[j], m.y[j]]))
    })
    extras(k, (i) => at(k, i, stack.hi[k][i]))
  }

  function points(k: number): void {
    const s = data.series[k], d = def.series[k] ?? { values: '' }, id = `series:${k}`, t = s.type
    const bubble = def.type === 'bubble', scatter = t === 'scatter'
    const pts = line(k, stack.hi[k])
    const lines = bubble || t === 'stock' ? !!d.line && !d.line.none && !bubble : scatter ? (d.line ? !d.line.none : def.style?.lines === true || (def.type === 'combo' && !def.style)) : true
    const own = pointFormats(def, k)
    const smooth = (d.smooth ?? def.style?.smooth === true) && !bubble
    p.as(id, () => {
      if (lines) {
        const path = smooth && pts.length <= 2000 ? smoothPath(pts) : linePath(pts, plot.w)
        const st = p.line(d.line, s.color, 3)
        const special = [...own.values()].filter((f) => f.line)
        if (path && st.stroke) {
          if (!special.length || smooth) p.add({ t: 'path', d: path, ...st })
          else {
            // Segments with a format of their own (each leads to its point).
            const idx = def.blanks === 'span' ? null : orderOf(k)
            let rest = '', prev: Pt = null
            pts.forEach((q, j) => {
              const f = own.get(idx ? idx[j] : j)
              if (q && prev) {
                const seg = `M${r1(prev[0])} ${r1(prev[1])}L${r1(q[0])} ${r1(q[1])}`
                if (f?.line) { const o = p.line({ ...d.line, ...f.line }, s.color, 3); if (o.stroke) p.add({ t: 'path', d: seg, ...o }) } else rest += seg
              }
              prev = q
            })
            if (rest) p.add({ t: 'path', d: rest, ...st })
          }
        }
      }
    })
    // Markers
    const automatic: MarkerSymbol = scatter ? (def.style?.markers === false ? 'none' : 'circle') : t === 'stock' ? 'none' : def.style?.markers === true || n === 1 ? 'circle' : 'none'
    const symbolOf = (f: PointFormat | undefined): MarkerSymbol => { const want = f?.marker?.symbol ?? d.marker?.symbol; return want === 'auto' ? AUTO_SYMBOLS[k % AUTO_SYMBOLS.length] : want ?? automatic }
    const m = marks(k), lab = new SeriesLabels(p, k)
    const count = s.values.length, many = count > 3000
    const scaleBy = Math.sqrt((def.bubbleScale ?? 100) / 100)
    let biggest = 0
    if (bubble) for (const o of data.series) for (const z of o.sizes ?? []) if (z && Math.abs(z) > biggest) biggest = Math.abs(z)
    const maxR = Math.min(plot.w, plot.h) * 0.125 * (def.bubbleSizeIsWidth ? (def.bubbleScale ?? 100) / 100 : scaleBy)
    // Excel's 3-line close mark when a stock chart has no open.
    const closeMark = isStock && stock.length === 3 && k === stock[2] && !d.marker
    let dots = '', ticks = ''
    const seen = new Set<number>()
    p.as(id, () => {
      for (let i = 0; i < count; i++) {
        const q = at(k, i, stack.hi[k][i])
        if (!q) continue
        let r = 3.5
        if (bubble) {
          const z = s.sizes?.[i]
          if (z === null || z === undefined || z === 0 || (z < 0 && !def.style?.negativeBubbles)) continue
          const share = Math.abs(z) / (biggest || 1)
          r = Math.max(1.5, (def.bubbleSizeIsWidth ? share : Math.sqrt(share)) * maxR)
        }
        m.index.push(i); m.x.push(q[0]); m.y.push(q[1])
        if (bubble) {
          ;(m.r ??= []).push(r)
          const f = own.get(i)
          p.add({ t: 'circle', cx: r1(q[0]), cy: r1(q[1]), r: r1(r), ...p.fill({ ...d.fill, color: undefined, ...f?.fill }, s.color), ...p.line({ ...d.line, ...f?.line }, 'bg') })
        } else if (closeMark) ticks += `M${r1(q[0])} ${r1(q[1])}h${r1(Math.max(2, Math.min(7, slotPx * 0.3)))}`
        else {
          const f = own.get(i), sym = symbolOf(f)
          if (sym !== 'none') {
            if (many && !f) {
              const key = Math.round(q[0]) * 100_000 + Math.round(q[1])
              if (!seen.has(key)) { seen.add(key); dots += `M${r1(q[0]) - 1.5} ${r1(q[1])}h3` }
            } else p.marker(q[0], q[1], { size: d.marker || f?.marker ? 5 : scatter ? 5.25 : 4.5, ...d.marker, ...f?.marker, fill: { ...d.marker?.fill, ...f?.fill, ...f?.marker?.fill } }, sym, s.color)
          }
        }
        if (lab.any && count <= 2000) {
          const l = lab.of(i)
          if (l) labels.push(() => {
            const pos = l.position && !['outsideEnd', 'insideEnd', 'insideBase', 'bestFit'].includes(l.position) ? l.position : bubble ? 'right' : 'above'
            const [x, y, an, ba] = pointLabelAt(q[0], q[1], bubble ? r : lines && automatic === 'none' && !d.marker ? 2 : 3.5, pos)
            lab.draw(l, i, lab.text(l, i, { value: s.values[i], size: s.sizes?.[i], ...(xy ? { x: fmtNum(xOf(s)[i]!, data.xFormat) } : {}) }), x, y, an, ba, bubble && pos === 'center' ? s.color : undefined, q)
          })
        }
      }
      if (dots) p.add({ t: 'path', d: dots, stroke: d.marker?.fill?.color ? chartColor(d.marker.fill.color, p.theme) : s.color, sw: 3 })
      if (ticks) p.add({ t: 'path', d: ticks, stroke: 'text', sw: 1.5 })
    })
    extras(k, (i) => at(k, i, stack.hi[k][i]))
  }

  /** Error bars and trendlines of a series. */
  function extras(k: number, spot: (i: number) => Pt): void {
    const s = data.series[k], { c, v } = place2(k), ownErrors = errors[k]
    for (const e of ownErrors) {
      const alongX = e.e.axis === 'x'
      if (alongX && !xy) continue
      const scale = alongX ? c : v, flat = alongX || horizontal, cap = e.e.noCap ? 0 : 3
      let d = ''
      for (let i = 0; i < s.values.length; i++) {
        const q = spot(i)
        if (!q) continue
        const value = alongX ? xOf(s)[i]! : stack.hi[k][i]!, centre = e.centre ?? value
        const reach = (amount: number | null, sign: 1 | -1) => {
          if (amount === null || !Number.isFinite(amount) || (amount === 0 && e.centre === undefined)) return
          const to = px(scale, centre + sign * amount), from = e.centre === undefined ? (flat ? q[0] : q[1]) : px(scale, centre)
          d += flat ? `M${r1(from)} ${r1(q[1])}H${r1(to)}${cap ? `M${r1(to)} ${r1(q[1] - cap)}v${cap * 2}` : ''}` : `M${r1(q[0])} ${r1(from)}V${r1(to)}${cap ? `M${r1(q[0] - cap)} ${r1(to)}h${cap * 2}` : ''}`
        }
        if (e.e.show !== 'minus') reach(e.plus[i], 1)
        if (e.e.show !== 'plus') reach(e.minus[i], -1)
      }
      if (d) p.as(`error:${k}:${e.j}`, () => p.add({ t: 'path', d, ...p.line(e.e.line, 'text') }))
    }
    if (mode !== 'none') return
    ;(def.series[k]?.trendlines ?? []).forEach((t, j) => {
      // Category charts count 1, 2, 3 …; date axes use the dates themselves, as Excel does.
      const byDay = !xy && dates?.base === 'days'
      const xs = xy || s.type === 'scatter' ? xOf(s) : s.values.map((_, i) => (dates ? (dates.at[i] === null ? null : byDay ? dates.first + dates.at[i]! : dates.at[i]! + 1) : i + 1))
      const fit = fitTrendline(t, xs, s.values)
      if (!fit) return
      const toPx = (x: number, y: number): Pt => {
        const a = c.scale ? px(c, x) : px(c, (byDay ? x - dates!.first : x - 1) + shift), b = px(v, y)
        return Number.isFinite(a) && Number.isFinite(b) ? (horizontal ? [b, a] : [a, b]) : null
      }
      let path: string, end: Pt = null
      if (fit.points) { const q = fit.points.map((r) => toPx(r.x, r.y)); path = linePath(q, plot.w); end = q[q.length - 1] ?? null } else {
        let lo = Infinity, hi = -Infinity
        xs.forEach((x, i) => { if (x !== null && s.values[i] !== null) { if (x < lo) lo = x; if (x > hi) hi = x } })
        lo -= t.backward ?? 0; hi += t.forward ?? 0
        if (t.type === 'logarithmic' || t.type === 'power') lo = Math.max(lo, Math.min(hi, 1e-9 + (lo > 0 ? lo : (hi - lo) / 200)))
        const steps = t.type === 'linear' && !v.scale!.log && !c.scale?.log ? 1 : 80, q: Pt[] = []
        for (let i = 0; i <= steps; i++) { const x = lo + ((hi - lo) * i) / steps, y = fit.at!(x); q.push(y === null ? null : toPx(x, y)) }
        path = linePath(q, Infinity)
        end = q[q.length - 1] ?? null
      }
      p.as(`trend:${k}:${j}`, () => {
        const was = p.clip
        p.clip = true
        p.add({ t: 'path', d: path, ...p.line({ dash: 'sysDot', ...t.line }, s.color, 2) })
        p.clip = was
      })
      if (end && (t.equation || t.r2)) {
        const spotEnd = end
        labels.push(() => p.as(`trendLabel:${k}:${j}`, () => {
          const text = [t.equation ? fit.equation : undefined, t.r2 && fit.r2 !== undefined ? `R² = ${Number(fit.r2.toFixed(4))}` : undefined].filter((x): x is string => !!x)
          const st = p.text(undefined, LABEL_SIZE - 1), w = Math.max(...text.map((x) => textWidth(x, st.size)))
          const x = Math.max(plot.x + w / 2, Math.min(plot.x + plot.w - w / 2, spotEnd[0])), y = Math.max(plot.y + st.size * 1.3 * text.length, Math.min(plot.y + plot.h, spotEnd[1] - 6))
          text.forEach((line, i) => p.write(line, x, y - (text.length - 1 - i) * st.size * 1.3, st, 'middle', 'bottom'))
        }))
      }
    })
  }
}

// ---------------------------------------------------------------------------
// data table
// ---------------------------------------------------------------------------

const ROW = 1.55
function tableSize(p: Painter, box: Box): { h: number; w: number } {
  const st = p.text(p.def.dataTable?.text, LABEL_SIZE - 1), key = p.def.dataTable?.keys === false ? 0 : 22
  return { h: st.size * ROW * (p.data.series.length + 1) + 4, w: Math.min(box.w * 0.35, Math.max(0, ...p.data.series.map((s) => textWidth(s.name, st.size))) + key + 12) }
}

function drawTable(p: Painter, plot: Box, cat: Axis, size: { h: number; w: number }): void {
  const t = p.def.dataTable!, { data } = p, st = p.text(t.text, LABEL_SIZE - 1), row = st.size * ROW, n = cat.slots
  const left = plot.x - size.w, w = plot.w / Math.max(1, n), rows = data.series.length
  // Categories without room for their numbers are skipped evenly.
  const widest = Math.max(1, ...data.series.slice(0, 20).flatMap((s) => s.values.slice(0, 200).map((v) => (v === null ? 0 : textWidth(fmtNum(v, s.format), st.size)))))
  const every = w >= widest * 0.6 ? 1 : Math.ceil((widest + 4) / w)
  p.as('table', () => {
    let d = ''
    const y0 = plot.y + plot.h
    if (t.horizontal !== false) for (let r = 0; r < rows; r++) d += `M${r1(left)} ${r1(y0 + row * (r + 1)) + 0.5}H${r1(plot.x + plot.w)}`
    if (t.vertical !== false && every === 1) for (let i = 1; i < n; i++) d += `M${r1(plot.x + i * w) + 0.5} ${r1(y0)}v${r1(row * (rows + 1))}`
    if (t.outline !== false) d += `M${r1(plot.x) + 0.5} ${r1(y0)}H${r1(plot.x + plot.w) + 0.5}v${r1(row * (rows + 1))}H${r1(left) + 0.5}v${-r1(row * rows)}H${r1(plot.x) + 0.5}ZM${r1(plot.x) + 0.5} ${r1(y0 + row)}v${r1(row * rows)}`
    if (d) p.add({ t: 'path', d, ...p.line(undefined, 'grid') })
    for (let i = 0; i < data.categories.length; i += every) {
      const x = px(cat, i)
      p.write(ellipsize(categoryName(data, i), st.size, w * every - 4), x, y0 + row / 2, st)
      data.series.forEach((s, k) => { const v = s.values[i]; if (v !== null && v !== undefined) p.write(ellipsize(fmtNum(v, s.format ?? data.valueFormat), st.size, w * every - 2), x, y0 + row * (k + 1.5), st) })
    }
    data.series.forEach((s, k) => {
      const y = y0 + row * (k + 1.5), key = t.keys === false ? 0 : 22
      if (key) legendKey(p, k, left + 4, y, 16)
      p.write(ellipsize(s.name, st.size, size.w - key - 8), left + 5 + key, y, st, 'start')
    })
  })
  p.element('table', 'Data table', { x: left, y: plot.y + plot.h, w: size.w + plot.w, h: size.h })
}

/** The little picture of a series in the legend and the data table. */
export function legendKey(p: Painter, k: number, x: number, cy: number, w: number): void {
  const s = p.data.series[k], d = p.def.series[k] ?? { values: '' }, t = s.type
  const pointy = t === 'line' || t === 'scatter' || t === 'stock' || (t === 'radar' && !p.def.style?.filled)
  if (!pointy) {
    if (t === 'bubble') return p.add({ t: 'circle', cx: r1(x + w / 2), cy: r1(cy), r: 3.5, ...p.fill({ ...d.fill, color: undefined }, s.color) })
    return p.add({ t: 'rect', x: r1(x + w / 2 - 4.5), y: r1(cy - 4.5), w: 9, h: 9, ...p.fill({ ...d.fill, color: undefined }, s.color), ...p.line(d.line, undefined) })
  }
  const lines = t === 'line' || t === 'radar' ? !d.line?.none : d.line ? !d.line.none : t === 'scatter' && p.def.style?.lines === true
  if (lines) p.add({ t: 'path', d: `M${r1(x)} ${r1(cy)}h${w}`, ...p.line(d.line, s.color, 3) })
  const auto: MarkerSymbol = t === 'scatter' ? (p.def.style?.markers === false ? 'none' : 'circle') : p.def.style?.markers === true ? 'circle' : 'none'
  const symbol = d.marker?.symbol === 'auto' ? AUTO_SYMBOLS[k % AUTO_SYMBOLS.length] : d.marker?.symbol ?? auto
  p.marker(x + w / 2, cy, { ...d.marker, size: Math.min(6, d.marker?.size ?? 5) }, symbol, s.color)
}
export type { ChartDef, ChartData }

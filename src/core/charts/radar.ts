/** Radar charts: plain, with markers, filled. */
import { pointFormats, pointLabelAt, SeriesLabels } from './labels'
import { layered } from './gradient'
import { axisScale, type AxisScale } from './scale'
import { AUTO_SYMBOLS, ellipsize, fmtNum, LABEL_SIZE, maxOf, r1, textWidth, type Box, type Painter, type SceneMarks } from './shapes'
import type { MarkerSymbol } from './types'

export function drawRadar(p: Painter, box: Box): { plot: Box; valueScale: AxisScale } {
  const { def, data } = p, n = data.categories.length, f = def.axes?.val ?? {}, cf = def.axes?.cat ?? {}
  const st = p.text(cf.text, LABEL_SIZE), named = !cf.hidden && cf.labels !== 'none'
  const labelW = named ? Math.min(box.w * 0.2, maxOf([0, ...data.categories.map((c) => textWidth(c, st.size))])) : 0
  const l = def.plotLayout, area: Box = l ? { x: l.x * p.width, y: l.y * p.height, w: l.w * p.width, h: l.h * p.height } : box
  const cx = area.x + area.w / 2, cy = area.y + area.h / 2
  const r = l && !l.outer ? Math.min(area.w, area.h) / 2 : Math.max(10, Math.min(area.w / 2 - labelW - 8, area.h / 2 - (named ? st.size * 1.5 : 4)))
  let lo = Infinity, hi = -Infinity
  for (const s of data.series) for (const v of s.values) if (v !== null) { if (v < lo) lo = v; if (v > hi) hi = v }
  const scale = axisScale(f.log ? lo : Math.min(0, lo), hi, f, { maxTicks: Math.max(2, Math.floor(r / 17)), includeZero: true })
  const ang = (i: number) => -Math.PI / 2 + ((cf.reverse ? -i : i) / Math.max(1, n)) * Math.PI * 2
  const rad = (v: number) => {
    const t = scale.log ? Math.log(Math.max(v, scale.min) / scale.min) / Math.log(scale.max / scale.min) : (v - scale.min) / (scale.max - scale.min || 1)
    return Math.max(0, Math.min(1, f.reverse ? 1 - t : t)) * r
  }
  const at = (i: number, v: number): [number, number] => [cx + rad(v) * Math.cos(ang(i)), cy + rad(v) * Math.sin(ang(i))]
  const plot = { x: cx - r, y: cy - r, w: r * 2, h: r * 2 }
  p.element('plot', 'Plot area', plot)
  p.as('plot', () => p.box(def.plotArea, plot))
  // Hundreds of categories: only as many spokes and names as there is room for round the edge.
  const room = Math.PI * 2 * r, spokes = Math.max(1, Math.ceil((n * 3) / room)), names = Math.max(1, Math.ceil((n * st.size) / room))
  if (def.gridlines !== false) p.as('grid:val', () => {
    let grid = ''
    for (const t of scale.ticks) for (let i = 0; i <= n; i = i < n ? Math.min(n, i + spokes) : i + 1) { const [x, y] = at(i % n, t); grid += `${i ? 'L' : 'M'}${r1(x)} ${r1(y)}` }
    for (let i = 0; i < n; i += spokes) grid += `M${r1(cx)} ${r1(cy)}L${r1(cx + r * Math.cos(ang(i)))} ${r1(cy + r * Math.sin(ang(i)))}`
    p.add({ t: 'path', d: grid, ...p.line(f.majorGridLine, 'grid') })
  })
  if (named) p.as('axis:cat', () => data.categories.forEach((c, i) => {
    if (i % names) return
    const a = ang(i), cos = Math.cos(a), sin = Math.sin(a)
    p.write(ellipsize(c, st.size, Math.max(20, labelW + 4)), cx + (r + 6) * cos, cy + (r + 6) * sin, st, Math.abs(cos) < 0.2 ? 'middle' : cos > 0 ? 'start' : 'end', sin < -0.9 ? 'bottom' : sin > 0.9 ? 'top' : 'middle')
  }))
  const labels: (() => void)[] = [], filled = !!def.style?.filled
  data.series.forEach((s, k) => {
    const d = def.series[k], own = pointFormats(def, k), lab = new SeriesLabels(p, k)
    const m: SceneMarks = { series: k, index: [], x: [], y: [], tip: (j) => `${s.name}\n${data.categories[m.index[j]]}: ${fmtNum(s.values[m.index[j]]!, s.format ?? data.valueFormat)}` }
    p.marks.push(m)
    let path = '', pen = false, whole = true
    s.values.forEach((v, i) => {
      if (v === null) { whole = false; if (def.blanks !== 'span') pen = false; return }
      const [x, y] = at(i, v)
      m.index.push(i); m.x.push(x); m.y.push(y)
      path += `${pen ? 'L' : 'M'}${r1(x)} ${r1(y)}`
      pen = true
    })
    if (!path) return
    p.as(`series:${k}`, () => {
      if (filled) p.add({ t: 'path', d: path + 'Z', ...p.fill({ ...d?.fill, color: undefined }, s.color), ...p.line(d?.line, undefined) })
      else p.add({ t: 'path', d: path + (whole || def.blanks === 'span' ? 'Z' : ''), ...p.line(d?.line, s.color, 3) })
      const auto: MarkerSymbol = def.style?.markers === true && !filled ? 'circle' : 'none'
      m.index.forEach((i, j) => {
        const pt = own.get(i), want = pt?.marker?.symbol ?? d?.marker?.symbol, sym = want === 'auto' ? AUTO_SYMBOLS[k % AUTO_SYMBOLS.length] : want ?? auto
        p.marker(m.x[j], m.y[j], { ...d?.marker, ...pt?.marker, fill: layered(layered(d?.marker?.fill, pt?.fill), pt?.marker?.fill) }, sym, s.color)
        const lb = lab.any ? lab.of(i) : undefined
        if (lb) labels.push(() => { const [x, y, an, ba] = pointLabelAt(m.x[j], m.y[j], 3, lb.position ?? 'above'); lab.draw(lb, i, lab.text(lb, i, { value: s.values[i] }), x, y, an, ba, undefined, [m.x[j], m.y[j]]) })
      })
    })
  })
  if (!f.hidden && f.labels !== 'none') p.as('axis:val', () => {
    const vt = p.text(f.text, LABEL_SIZE - 1), w = Math.max(0, ...scale.ticks.map((t) => textWidth(fmtNum(t, f.numberFormat ?? data.valueFormat), vt.size)))
    scale.ticks.forEach((t) => p.write(fmtNum(t, f.numberFormat ?? data.valueFormat), cx - 5, cy - rad(t), vt, 'end', 'middle'))
    p.element('axis:val', 'Value axis', { x: cx - 7 - w, y: cy - r - 6, w: w + 6, h: r + 12 })
  })
  labels.forEach((g) => g())
  return { plot, valueScale: scale }
}

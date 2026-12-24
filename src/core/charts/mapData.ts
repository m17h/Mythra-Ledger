/**
 * Map charts. Drawing one needs the outlines of countries and regions, which this app neither has nor
 * asks a service for: the chart shows its data as a table instead, and the file keeps the map.
 */
import { categoryName } from './labels'
import { ellipsize, fmtNum, LABEL_SIZE, r1, textWidth, type Box, type Painter } from './shapes'

const ROW = 1.6
export const MAP_NOTE = 'Maps are not drawn here. Excel shows this chart as a map.'

export function drawMapData(p: Painter, box: Box): { plot: Box } {
  const { def, data } = p, st = p.text(undefined, LABEL_SIZE), size = st.size, row = size * ROW
  p.as('plot', () => p.box(def.plotArea, box))
  p.element('plot', 'Plot area', box)
  const text = (k: number, i: number) => { const s = data.series[k], t = s.labelTexts?.[i], v = s.values[i]; return t !== undefined ? t : v === null || v === undefined ? '' : fmtNum(v, s.format ?? data.valueFormat) }
  // One column for each level of the places, then the values.
  const levels = (data.levels ?? []).map((l) => (i: number) => l[i] ?? ''), places = [...levels, (i: number) => (data.levels ? data.categories[i] : categoryName(data, i))]
  const n = data.categories.length, room = Math.max(1, Math.floor((box.h - row) / row) - 1), shown = n > room ? Math.max(0, room - 1) : n
  const cols = [
    ...places.map((of, c) => ({ head: c === places.length - 1 ? 'Location' : '', of, right: false })),
    ...data.series.map((s, k) => ({ head: s.name, of: (i: number) => text(k, i), right: !s.labelTexts }))
  ]
  const want = cols.map((c) => { let w = textWidth(c.head, size) * 1.06; for (let i = 0; i < Math.min(shown, 500); i++) w = Math.max(w, textWidth(c.of(i), size)); return w + 14 })
  const total = want.reduce((a, b) => a + b, 0), scale = Math.min(1, box.w / total), w = want.map((x) => x * scale), all = total * scale, left = box.x + (box.w - all) / 2
  p.write(ellipsize(MAP_NOTE, size - 1, box.w), box.x + box.w / 2, box.y + row / 2, { ...st, size: size - 1, italic: true })
  const top = box.y + row
  let x = left
  cols.forEach((c, k) => {
    const at = c.right ? x + w[k] - 7 : x + 7, anchor = c.right ? 'end' : 'start'
    p.write(ellipsize(c.head, size, w[k] - 10), at, top + row / 2, { ...st, bold: true }, anchor)
    for (let i = 0; i < shown; i++) { const t = c.of(i); if (t) p.write(ellipsize(t, size, w[k] - 10), at, top + row * (i + 1.5), st, anchor) }
    x += w[k]
  })
  let d = ''
  for (let i = 1; i <= shown; i++) d += `M${r1(left)} ${Math.round(top + row * i) + 0.5}h${r1(all)}`
  if (d) p.as('plot', () => p.add({ t: 'path', d, stroke: 'grid', sw: 1 }))
  if (shown < n) p.write(`\u2026 and ${n - shown} more`, left + 7, top + row * (shown + 1.5), st, 'start')
  return { plot: box }
}

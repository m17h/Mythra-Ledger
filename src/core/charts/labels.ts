/** Data labels: which points have one, what it says, and drawing it. */
import type { ChartDef } from '../model/types'
import type { ChartData } from './data'
import { WHITE_LABELS } from './defaults'
import { fmtNum, LABEL_SIZE, PT, r1, textWidth, type Box, type Painter } from './shapes'
import type { DataLabels, LabelPosition, PointFormat, PointLabel } from './types'

export const pointFormats = (def: ChartDef, k: number): Map<number, PointFormat> => new Map((def.series[k]?.points ?? []).map((p) => [p.index, p]))

/** Labels of a whole series; undefined = none. */
export function seriesLabels(def: ChartDef, k: number): DataLabels | undefined {
  const own = def.series[k]?.labels
  if (own === false) return undefined
  return own ?? (def.dataLabels ? {} : undefined)
}

const PARTS = ['value', 'category', 'series', 'percent', 'bubbleSize'] as const
/** The label says something chosen (otherwise it shows the default: the value, or the percentage of a pie). */
export const saysNothing = (l: DataLabels): boolean => !PARTS.some((p) => l[p]) && !l.cells

export interface LabelParts { value: number | null; percent?: number; size?: number | null; x?: string; format?: string }

export class SeriesLabels {
  private readonly all: DataLabels | undefined
  private readonly points: Map<number, PointFormat>
  readonly any: boolean
  constructor(private readonly p: Painter, private readonly k: number, private readonly kind: 'pie' | 'other' = 'other') {
    this.all = seriesLabels(p.def, k)
    this.points = pointFormats(p.def, k)
    this.any = !!this.all || [...this.points.values()].some((x) => x.label && !x.label.hidden)
  }

  of(i: number): PointLabel | undefined {
    const own = this.points.get(i)?.label
    if (own?.hidden || (!own && !this.all)) return undefined
    if (!own) return this.all
    const l = { ...this.all, ...own }
    // A label with contents of its own does not inherit the others'.
    if (!saysNothing(own)) for (const part of PARTS) l[part] = own[part]
    return l
  }

  text(l: PointLabel, i: number, v: LabelParts): string {
    if (l.custom !== undefined) return l.custom
    const { data } = this.p, s = data.series[this.k]
    const num = (n: number) => fmtNum(n, l.numberFormat ?? v.format ?? s.format ?? data.valueFormat)
    const percent = (n: number) => fmtNum(n, l.numberFormat && /%/.test(l.numberFormat) ? l.numberFormat : '0%')
    const out: string[] = []
    if (l.cells && s.labelTexts?.[i]) out.push(s.labelTexts[i])
    if (l.series) out.push(s.name)
    if (l.category) out.push(v.x ?? categoryName(data, i))
    const plain = saysNothing(l)
    if (v.value !== null && (l.value || (plain && (this.kind !== 'pie' || v.percent === undefined)))) out.push(num(v.value))
    if (v.percent !== undefined && (l.percent || (plain && this.kind === 'pie'))) out.push(percent(v.percent))
    if (l.bubbleSize && v.size !== null && v.size !== undefined) out.push(fmtNum(v.size, l.numberFormat))
    return out.filter(Boolean).join(l.separator ?? (this.kind === 'pie' && out.length === 2 && l.percent ? '\n' : ', '))
  }

  /** Width and height of the text. */
  size(text: string): [number, number] { const lines = text.split('\n'); return [Math.max(...lines.map((t) => textWidth(t, LABEL_SIZE))), LABEL_SIZE * 1.25 * lines.length] }

  /** Draw at (x, y); `on` is the colour under the label when it sits on a filled shape. */
  draw(l: PointLabel, i: number, text: string, x: number, y: number, anchor: 'start' | 'middle' | 'end', baseline: 'top' | 'middle' | 'bottom', on?: string, leader?: [number, number]): void {
    if (!text) return
    const p = this.p
    if (l.offset) { x += l.offset.x * p.width; y += l.offset.y * p.height }
    const st = p.text(l.text, LABEL_SIZE, on && WHITE_LABELS.has(p.def.type) && !l.fill?.color ? '#FFFFFF' : 'text')
    const lines = text.split('\n'), h = st.size * 1.25, wide = Math.max(...lines.map((t) => textWidth(t, st.size)))
    const key = l.legendKey ? st.size * 0.9 : 0, w = wide + (key ? key + 3 : 0)
    const left = anchor === 'start' ? x : anchor === 'end' ? x - w : x - w / 2
    const top = baseline === 'top' ? y : baseline === 'bottom' ? y - h * lines.length : y - (h * lines.length) / 2
    const el = `label:${this.k}:${i}`
    p.as(el, () => {
      if (leader && l.offset && l.leaderLines !== false) p.add({ t: 'path', d: `M${r1(leader[0])} ${r1(leader[1])}L${r1(left > leader[0] ? left : left + w < leader[0] ? left + w : left + w / 2)} ${r1(top > leader[1] ? top : top + h * lines.length < leader[1] ? top + h * lines.length : top + (h * lines.length) / 2)}`, stroke: 'axis', sw: 1 })
      if (l.fill || l.line) p.box(l, { x: left - 3, y: top - 1, w: w + 6, h: h * lines.length + 2 })
      if (key) p.add({ t: 'rect', x: r1(left), y: r1(top + h / 2 - key / 2), w: r1(key), h: r1(key), fill: p.data.series[this.k].color })
      lines.forEach((t, n) => p.write(t, left + (key ? key + 3 : 0) + wide / 2, top + h * (n + 0.5), st, 'middle', 'middle'))
    })
  }
}

/** Category of a point with its outer levels: "2024 Q1". */
export function categoryName(data: ChartData, i: number): string {
  if (!data.levels) return data.categories[i] ?? ''
  const outer = data.levels.map((l) => { let k = i; while (k > 0 && !l[k]) k--; return l[k] ?? '' })
  return [...outer, data.categories[i] ?? ''].filter(Boolean).join(' ')
}

/** Where a label of a bar goes: the place along the bar and how the text hangs there. */
export function barLabelAt(b: Box, horizontal: boolean, forward: boolean, pos: LabelPosition): { x: number; y: number; anchor: 'start' | 'middle' | 'end'; baseline: 'top' | 'middle' | 'bottom'; inside: boolean } {
  const cx = b.x + b.w / 2, cy = b.y + b.h / 2, gap = 3 * PT * 0.75
  if (pos === 'center') return { x: cx, y: cy, anchor: 'middle', baseline: 'middle', inside: true }
  const end = pos !== 'insideBase', inside = pos === 'insideEnd' || pos === 'insideBase'
  // `forward`: the bar grows to the right / upwards.
  const far = end === forward
  if (horizontal) {
    const x = far ? b.x + b.w : b.x, out = far !== inside
    return { x: x + (out ? gap : -gap), y: cy, anchor: out ? 'start' : 'end', baseline: 'middle', inside }
  }
  const y = far ? b.y : b.y + b.h, up = far !== inside
  return { x: cx, y: y + (up ? -gap : gap), anchor: 'middle', baseline: up ? 'bottom' : 'top', inside }
}
export function pointLabelAt(x: number, y: number, r: number, pos: LabelPosition): [number, number, 'start' | 'middle' | 'end', 'top' | 'middle' | 'bottom'] {
  const g = r + 3
  if (pos === 'center') return [x, y, 'middle', 'middle']
  if (pos === 'left') return [x - g, y, 'end', 'middle']
  if (pos === 'right') return [x + g, y, 'start', 'middle']
  if (pos === 'below') return [x, y + g, 'middle', 'top']
  return [x, y - g, 'middle', 'bottom']
}

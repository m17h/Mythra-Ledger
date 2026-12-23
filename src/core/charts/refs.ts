/** Every formula reference inside a chart, in one place: structural edits, renames and saving use it. */
import type { ChartDef, ChartSeries } from '../model/types'

/** A text that names a cell, so that it follows it ("Sheet1!$B$1"); anything else is literal. */
export const isNameRef = (name: string | undefined): name is string => !!name && /!\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$/i.test(name)

/** The chart with `fn` applied to each reference; the same object when nothing changed. */
export function mapChartRefs(chart: ChartDef, fn: (ref: string) => string): ChartDef {
  let changed = false
  const f = <T extends string | undefined>(v: T): T => {
    if (!v) return v
    const next = fn(v)
    if (next !== v) changed = true
    return next as T
  }
  const opt = <O extends object, K extends keyof O>(o: O, ...keys: K[]): O => {
    let out = o
    for (const k of keys) {
      const v = o[k] as unknown
      if (typeof v !== 'string') continue
      const next = f(v)
      if (next !== v) out = { ...out, [k]: next }
    }
    return out
  }
  const series = chart.series.map((s): ChartSeries => {
    let n = opt(s, 'values', 'categories', 'xValues', 'sizes')
    if (isNameRef(s.name)) n = opt(n, 'name')
    if (s.errorBars) {
      const bars = s.errorBars.map((e) => (e.type === 'custom' ? opt(e, 'plus', 'minus') : e))
      if (bars.some((b, i) => b !== s.errorBars![i])) n = { ...n, errorBars: bars }
    }
    if (s.labels && s.labels.cells) {
      const labels = opt(s.labels, 'cells')
      if (labels !== s.labels) n = { ...n, labels }
    }
    return n
  })
  let out: ChartDef = opt(chart, 'titleRef')
  if (chart.axes) {
    const axes = { ...chart.axes }
    let any = false
    for (const id of ['cat', 'val', 'cat2', 'val2'] as const) {
      const a = axes[id]
      if (!a?.titleRef) continue
      const next = opt(a, 'titleRef')
      if (next !== a) { axes[id] = next; any = true }
    }
    if (any) out = { ...out, axes }
  }
  if (!changed) return chart
  return { ...out, series }
}

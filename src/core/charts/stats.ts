/** Statistics behind charts: trendlines, error amounts, histogram bins, quartiles. Pure, unit tested. */
import type { BoxOptions, ErrorBars, HistogramBins, Trendline } from './types'

export interface Fit {
  /** The trendline's height at x (null where it is not defined). Missing for moving averages. */
  at?: (x: number) => number | null
  /** Moving average: value per data point. */
  points?: { x: number; y: number }[]
  equation?: string
  r2?: number
}

const SUP = '⁰¹²³⁴⁵⁶⁷⁸⁹'
/** Coefficients as Excel's label shows them: about five digits. */
export function coefficient(v: number): string {
  if (v === 0 || !Number.isFinite(v)) return '0'
  const a = Math.abs(v)
  if (a >= 1e10 || a < 0.0001) {
    const [m, e] = v.toExponential(a >= 1e10 ? 1 : 0).split('e')
    return `${m}E${e[0] === '-' ? '-' : '+'}${e.replace(/^[+-]/, '').padStart(2, '0')}`
  }
  return String(Number(a >= 1 ? v.toPrecision(5) : v.toFixed(4)))
}

/** Least squares for y = Σ c[k]·basis[k](x) + fixed. Householder-free: normal equations on scaled columns. */
function leastSquares(rows: number[][], y: number[]): number[] | null {
  const m = rows[0]?.length ?? 0
  if (!m || rows.length < m) return null
  const scale = Array.from({ length: m }, (_, k) => Math.sqrt(rows.reduce((a, r) => a + r[k] * r[k], 0)) || 1)
  const a = Array.from({ length: m }, (_, i) => {
    const line = Array.from({ length: m }, (_, j) => rows.reduce((s, r) => s + (r[i] / scale[i]) * (r[j] / scale[j]), 0))
    line.push(rows.reduce((s, r, n) => s + (r[i] / scale[i]) * y[n], 0))
    return line
  })
  for (let i = 0; i < m; i++) {
    let p = i
    for (let r = i + 1; r < m; r++) if (Math.abs(a[r][i]) > Math.abs(a[p][i])) p = r
    if (Math.abs(a[p][i]) < 1e-13) return null
    ;[a[i], a[p]] = [a[p], a[i]]
    for (let r = 0; r < m; r++) {
      if (r === i) continue
      const f = a[r][i] / a[i][i]
      for (let c = i; c <= m; c++) a[r][c] -= f * a[i][c]
    }
  }
  return a.map((line, i) => line[m] / line[i] / scale[i])
}

function rSquared(y: number[], est: number[]): number {
  const mean = y.reduce((a, b) => a + b, 0) / y.length
  let res = 0, tot = 0
  y.forEach((v, i) => { res += (v - est[i]) ** 2; tot += (v - mean) ** 2 })
  return tot ? 1 - res / tot : 1
}

/** Fit a trendline to the points (null values are skipped). Null when the data cannot carry it. */
export function fitTrendline(t: Trendline, xs: readonly (number | null)[], ys: readonly (number | null)[]): Fit | null {
  let pts: { x: number; y: number }[] = []
  for (let i = 0; i < ys.length; i++) {
    const x = xs[i], y = ys[i]
    if (typeof x === 'number' && typeof y === 'number' && Number.isFinite(x) && Number.isFinite(y)) pts.push({ x, y })
  }
  if (t.type === 'movingAverage') {
    const n = Math.max(2, Math.round(t.period ?? 2))
    if (pts.length < n) return null
    const out: { x: number; y: number }[] = []
    let sum = 0
    pts.forEach((p, i) => {
      sum += p.y
      if (i >= n) sum -= pts[i - n].y
      if (i >= n - 1) out.push({ x: p.x, y: sum / n })
    })
    return { points: out }
  }
  // Logarithms exist for positive numbers only.
  const logX = t.type === 'logarithmic' || t.type === 'power', logY = t.type === 'exponential' || t.type === 'power'
  if ((logX && pts.some((p) => p.x <= 0)) || (logY && pts.some((p) => p.y <= 0))) return null
  if (pts.length < 2) return null
  // Reduce huge series evenly: the fit does not change visibly.
  if (pts.length > 20_000) { const k = Math.ceil(pts.length / 20_000); pts = pts.filter((_, i) => i % k === 0) }
  const X = pts.map((p) => (logX ? Math.log(p.x) : p.x)), Y = pts.map((p) => (logY ? Math.log(p.y) : p.y))
  const order = t.type === 'polynomial' ? Math.max(2, Math.min(6, Math.round(t.order ?? 2))) : 1
  if (pts.length < order + 1 && !(t.intercept !== undefined && pts.length >= order)) return null
  const fixed = t.intercept !== undefined && (t.type === 'linear' || t.type === 'polynomial' || (t.type === 'exponential' && t.intercept > 0))
  const c0 = fixed ? (t.type === 'exponential' ? Math.log(t.intercept!) : t.intercept!) : 0
  // Centre x for stable polynomials (only possible with a free constant).
  const mid = !fixed && order > 1 ? X.reduce((a, b) => a + b, 0) / X.length : 0
  const rows = X.map((x) => Array.from({ length: order + (fixed ? 0 : 1) }, (_, k) => (x - mid) ** (fixed ? k + 1 : k)))
  const c = leastSquares(rows, Y.map((y) => y - c0))
  if (!c) return null
  let coef = fixed ? [c0, ...c] : c
  if (mid) coef = expand(coef, -mid)
  const poly = (x: number) => coef.reduceRight((acc, v) => acc * x + v, 0)
  const stable = mid ? (x: number) => c.reduceRight((acc, v) => acc * (x - mid) + v, 0) : poly
  const at = (x: number): number | null => {
    if (logX && x <= 0) return null
    const v = stable(logX ? Math.log(x) : x)
    return logY ? Math.exp(v) : v
  }
  const r2 = rSquared(Y, X.map(stable))
  return { at, r2, equation: equation(t.type, coef) }
}

/** Coefficients of p(x + shift). */
function expand(c: number[], shift: number): number[] {
  let out = [0]
  for (let k = c.length - 1; k >= 0; k--) {
    const next = new Array<number>(out.length + 1).fill(0)
    out.forEach((v, i) => { next[i + 1] += v; next[i] += v * shift })
    next[0] += c[k]
    out = next
  }
  return out.slice(0, c.length)
}

function equation(type: Trendline['type'], c: number[]): string {
  const n = coefficient
  const one = (v: string) => (v === '1' ? '' : v === '-1' ? '-' : v)
  const plus = (v: number) => (n(v) === '0' ? '' : v < 0 ? ` - ${n(-v)}` : ` + ${n(v)}`)
  if (type === 'exponential') return `y = ${one(n(Math.exp(c[0])))}e${superscript(n(c[1]))}ˣ`
  if (type === 'power') return `y = ${one(n(Math.exp(c[0])))}x${superscript(n(c[1]))}`
  if (type === 'logarithmic') return `y = ${one(n(c[1]))}ln(x)${plus(c[0])}`
  let out = ''
  for (let k = c.length - 1; k > 0; k--) {
    const v = n(Math.abs(c[k]))
    if (v === '0') continue
    out += `${out ? (c[k] < 0 ? ' - ' : ' + ') : c[k] < 0 ? '-' : ''}${v === '1' ? '' : v}x${k > 1 ? SUP[k] : ''}`
  }
  if (!out) return `y = ${n(c[0])}`
  return `y = ${out}${plus(c[0])}`
}
const superscript = (s: string) => s.replace(/[\d.\-+E]/g, (ch) => (ch === '-' ? '⁻' : ch === '+' ? '⁺' : ch === '.' ? '·' : ch === 'E' ? 'ᴱ' : SUP[Number(ch)]))

const LABEL: Record<Trendline['type'], string> = { linear: 'Linear', exponential: 'Expon.', logarithmic: 'Log.', polynomial: 'Poly.', power: 'Power', movingAverage: '' }
/** The legend text Excel gives a trendline without a name. */
export const trendlineName = (t: Trendline, series: string): string =>
  t.name ?? `${t.type === 'movingAverage' ? `${t.period ?? 2} per. Mov. Avg.` : LABEL[t.type]} (${series})`

/** What an error bar adds and takes away at each point; `centre`: the bars stand around this value instead. */
export function errorAmounts(e: ErrorBars, values: readonly (number | null)[], custom?: { plus: (number | null)[]; minus: (number | null)[] }): { plus: (number | null)[]; minus: (number | null)[]; centre?: number } {
  const nums = values.filter((v): v is number => v !== null)
  const n = nums.length
  const same = (v: number | null) => values.map((x) => (x === null ? null : v))
  if (e.type === 'custom') {
    const pick = (list: (number | null)[] | undefined) => values.map((v, i) => (v === null || !list?.length ? null : list.length === 1 ? list[0] : list[i] ?? null))
    return { plus: pick(custom?.plus), minus: pick(custom?.minus) }
  }
  if (e.type === 'percent') { const p = values.map((v) => (v === null ? null : Math.abs(v) * ((e.value ?? 5) / 100))); return { plus: p, minus: p } }
  if (e.type === 'fixed') { const p = same(e.value ?? 1); return { plus: p, minus: p } }
  const mean = nums.reduce((a, b) => a + b, 0) / (n || 1)
  const sd = n > 1 ? Math.sqrt(nums.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1)) : 0
  if (e.type === 'stdErr') { const p = same(n ? sd / Math.sqrt(n) : 0); return { plus: p, minus: p } }
  const p = same(sd * (e.value ?? 1))
  return { plus: p, minus: p, centre: mean }
}

export interface Bin { from: number; to: number; count: number; label: string }

const digits = (v: number) => String(Number(v.toPrecision(12)))
/** Round to two significant digits, up when `v` would lose values otherwise. */
const niceWidth = (v: number) => { const p = 10 ** (Math.floor(Math.log10(v)) - 1); return Number((Math.ceil(v / p - 1e-9) * p).toPrecision(12)) }

/** Histogram bins as Excel makes them: Scott's rule, closed on the right except the first. */
export function histogramBins(values: readonly (number | null)[], opts: HistogramBins | undefined, format: (v: number) => string = digits): Bin[] {
  const v = values.filter((x): x is number => x !== null)
  if (!v.length) return []
  let lo = Infinity, hi = -Infinity, sum = 0
  for (const x of v) { if (x < lo) lo = x; if (x > hi) hi = x; sum += x }
  const under = opts?.underflow, over = opts?.overflow
  const start = under ?? lo, end = over ?? hi
  let width: number, count: number
  if (opts?.by === 'width' && opts.width && opts.width > 0) { width = opts.width; count = Math.ceil((end - start) / width - 1e-9) }
  else if (opts?.by === 'count' && opts.count && opts.count > 0) { count = Math.max(1, Math.round(opts.count) - (under !== undefined ? 1 : 0) - (over !== undefined ? 1 : 0)); width = (end - start) / count }
  else {
    const mean = sum / v.length, sd = v.length > 1 ? Math.sqrt(v.reduce((a, x) => a + (x - mean) ** 2, 0) / (v.length - 1)) : 0
    const w = (3.5 * sd) / Math.cbrt(v.length)
    width = w > 0 ? niceWidth(w) : 1
    count = Math.ceil((end - start) / width - 1e-9)
  }
  count = Math.max(1, Math.min(1000, count))
  if (!(width > 0)) width = 1
  const bins: Bin[] = []
  if (under !== undefined) bins.push({ from: -Infinity, to: under, count: 0, label: `≤ ${format(under)}` })
  for (let i = 0; i < count; i++) {
    const a = start + i * width, b = start + (i + 1) * width
    bins.push({ from: a, to: b, count: 0, label: `${i || under !== undefined ? '(' : '['}${format(Number(a.toPrecision(12)))}, ${format(Number(b.toPrecision(12)))}]` })
  }
  if (over !== undefined) bins.push({ from: over, to: Infinity, count: 0, label: `> ${format(over)}` })
  const first = under !== undefined ? 1 : 0
  for (const x of v) {
    let i: number
    if (under !== undefined && x <= under) i = 0
    else if (over !== undefined && x > over) i = bins.length - 1
    else i = first + Math.max(0, Math.min(count - 1, Math.ceil((x - start) / width - 1e-9) - 1))
    bins[i].count++
  }
  return bins
}

export interface BoxStats { q1: number; median: number; q3: number; mean: number; low: number; high: number; outliers: number[]; inner: number[] }

export function boxStats(values: readonly (number | null)[], opts: BoxOptions = {}): BoxStats | null {
  const v = values.filter((x): x is number => x !== null).sort((a, b) => a - b)
  const n = v.length
  if (!n) return null
  const at = (p: number) => {
    const pos = opts.inclusive ? p * (n - 1) : p * (n + 1) - 1
    const k = Math.max(0, Math.min(n - 1, pos)), i = Math.floor(k)
    return v[i] + (k - i) * ((v[i + 1] ?? v[i]) - v[i])
  }
  const q1 = at(0.25), median = at(0.5), q3 = at(0.75), fence = 1.5 * (q3 - q1)
  const within = opts.outliers === false ? v : v.filter((x) => x >= q1 - fence && x <= q3 + fence)
  const low = Math.min(within[0] ?? q1, q1), high = Math.max(within[within.length - 1] ?? q3, q3)
  return { q1, median, q3, mean: v.reduce((a, b) => a + b, 0) / n, low, high, outliers: opts.outliers === false ? [] : v.filter((x) => x < q1 - fence || x > q3 + fence), inner: within.filter((x) => x !== low && x !== high) }
}

/** Totals per category in descending order, with the running share (Pareto of text categories). */
export function paretoTotals(categories: readonly string[], values: readonly (number | null)[]): { label: string; value: number }[] {
  const sums = new Map<string, number>()
  values.forEach((v, i) => { if (v !== null) sums.set(categories[i] ?? '', (sums.get(categories[i] ?? '') ?? 0) + v) })
  return [...sums].map(([label, value]) => ({ label, value })).sort((a, b) => b.value - a.value)
}

/**
 * FORECAST.ETS, FORECAST.ETS.CONFINT, FORECAST.ETS.SEASONALITY, FORECAST.ETS.STAT.
 *
 * Excel uses the AAA version of exponential triple smoothing (additive error, trend and
 * seasonality). This is an additive Holt-Winters model whose smoothing parameters are fitted by
 * minimising the one-step-ahead squared error (Nelder-Mead). Argument handling follows Excel:
 *   - the timeline needs a constant step (gaps are completed per `data_completion`, 1 = average of
 *     neighbours, 0 = zeros); duplicate time points are combined with `aggregation`
 *   - seasonality: 1 (default) = detect, 0 = none, n = season length (max 8760)
 *   - aggregation: 1 AVERAGE, 2 COUNT, 3 COUNTA, 4 MAX, 5 MEDIAN, 6 MIN, 7 SUM
 * Fitted parameters can differ slightly from Excel's (its optimiser is not documented), so
 * forecasts agree closely but not to every digit.
 */
import type { Ctx } from '../evaluator'
import { define } from './registry'
import { ERR, isErr, num, type Scalar, type Value } from './helpers'
import { normInv } from './special'
import { median } from './stats'
import { dateToSerial, serialToParts } from '../../model/dates'

const C = 'Statistical'
const MAX_SEASON = 8760

interface Series {
  y: number[]
  /** Step reported by FORECAST.ETS.STAT type 8 (days, or months for calendar-month timelines). */
  step: number
  /** Position of a time on the series' axis, in steps from y[0] (fractional between points). */
  pos(t: number): number
}

/** Longest series Cellar builds (the 30% missing-data rule bounds it by the input size anyway). */
const MAX_POINTS = 2_000_000

function optNum(v: Value | undefined, ctx: Ctx): number | undefined {
  if (v === undefined || v === null) return undefined
  const s = ctx.scalar(v)
  if (isErr(s)) throw s
  if (s === null) return undefined
  return num(s)
}

function aggregate(xs: Scalar[], how: number): number {
  const nums = xs.filter((x): x is number => typeof x === 'number')
  switch (how) {
    case 1: return nums.reduce((a, b) => a + b, 0) / nums.length
    case 2: return nums.length
    case 3: return xs.filter((x) => x !== null).length
    case 4: return nums.reduce((a, b) => (b > a ? b : a), -Infinity)
    case 5: return median(nums)
    case 6: return nums.reduce((a, b) => (b < a ? b : a), Infinity)
    case 7: return nums.reduce((a, b) => a + b, 0)
  }
  throw ERR.NUM
}

/** Values + timeline -> evenly spaced series (sorted, duplicates aggregated, gaps completed). */
function series(valuesV: Value, timelineV: Value, completionV: Value | undefined, aggregationV: Value | undefined, ctx: Ctx): Series {
  const vals = ctx.matrix(valuesV)
  const tl = ctx.matrix(timelineV)
  if (vals.rows * vals.cols !== tl.rows * tl.cols) throw ERR.NA
  const completion = optNum(completionV, ctx) ?? 1
  if (completion !== 0 && completion !== 1) throw ERR.NUM
  const how = Math.trunc(optNum(aggregationV, ctx) ?? 1)
  if (how < 1 || how > 7) throw ERR.NUM
  const byTime = new Map<number, Scalar[]>()
  for (let i = 0; i < tl.data.length; i++) {
    const t = tl.data[i]
    const v = vals.data[i]
    if (isErr(t)) throw t
    if (isErr(v)) throw v
    if (t === null) continue
    if (typeof t !== 'number') throw ERR.VALUE
    let list = byTime.get(t)
    if (!list) byTime.set(t, (list = []))
    list.push(v)
  }
  const times = [...byTime.keys()].sort((a, b) => a - b)
  if (times.length < 2) throw ERR.NUM
  const axis = timelineAxis(times)
  if (!axis) throw ERR.NUM
  const { index, length } = axis
  // Excel tolerates up to 30% missing points. Check before allocating: a sparse timeline such as
  // {1, 1e9} would otherwise build a billion-point series first.
  if (length - times.length > 0.3 * length || length > MAX_POINTS) throw ERR.NUM
  const y: (number | null)[] = new Array(length).fill(null)
  for (let i = 0; i < times.length; i++) {
    const list = byTime.get(times[i])!
    const agg = list.some((x) => typeof x === 'number') || how === 2 || how === 3 ? aggregate(list, how) : null
    y[index[i]] = agg === null || !isFinite(agg) ? null : agg
  }
  const out = y.map((v, i) => {
    if (v !== null) return v
    if (completion === 0) return 0
    let a = i - 1
    while (a >= 0 && y[a] === null) a--
    let b = i + 1
    while (b < y.length && y[b] === null) b++
    if (a < 0) return y[b] as number
    if (b >= y.length) return y[a] as number
    const ya = y[a] as number
    const yb = y[b] as number
    return ya + ((yb - ya) * (i - a)) / (b - a)
  })
  return { y: out, step: axis.step, pos: axis.pos }
}

interface Axis {
  /** Point index of each (sorted, distinct) time. */
  index: number[]
  length: number
  step: number
  pos(t: number): number
}

/**
 * The timeline's constant step: a fixed number of days (or any unit) when every gap is a multiple
 * of the smallest one, else whole calendar months/years when every date falls on the same day of
 * the month (or always on the month's last day) — e.g. DATE(2024, SEQUENCE(12), 1).
 */
function timelineAxis(times: number[]): Axis | null {
  let step = Infinity
  for (let i = 1; i < times.length; i++) step = Math.min(step, times[i] - times[i - 1])
  if (!(step > 0)) return null
  const t0 = times[0]
  const multiples = times.every((t) => {
    const g = (t - t0) / step
    return Math.abs(g - Math.round(g)) <= 1e-6 * Math.max(1, g)
  })
  if (multiples) {
    const index = times.map((t) => Math.round((t - t0) / step))
    return { index, length: index[index.length - 1] + 1, step, pos: (t) => (t - t0) / step }
  }
  return monthAxis(times)
}

function monthAxis(times: number[]): Axis | null {
  if (!times.every((t) => Number.isInteger(t) && t >= 61)) return null
  const parts = times.map((t) => serialToParts(t))
  const lastDay = (y: number, m: number) => serialToParts(dateToSerial(y, m + 1, 0)).day
  const endOfMonth = parts.every((p) => p.day === lastDay(p.year, p.month))
  const day = parts[0].day
  if (!endOfMonth && !parts.every((p) => p.day === day)) return null
  const mi = parts.map((p) => p.year * 12 + p.month - 1)
  let step = Infinity
  for (let i = 1; i < mi.length; i++) step = Math.min(step, mi[i] - mi[i - 1])
  if (!(step > 0) || mi.some((m) => (m - mi[0]) % step !== 0)) return null
  const anchor = (m: number) => {
    const y = Math.floor(m / 12)
    const mo = (m % 12) + 1
    return endOfMonth ? dateToSerial(y, mo + 1, 0) : dateToSerial(y, mo, Math.min(day, lastDay(y, mo)))
  }
  const index = mi.map((m) => (m - mi[0]) / step)
  return {
    index,
    length: index[index.length - 1] + 1,
    step,
    pos: (t) => {
      const p = serialToParts(t)
      let m = p.year * 12 + p.month - 1
      if (t < anchor(m)) m--
      const a = anchor(m)
      const frac = (t - a) / (anchor(m + 1) - a)
      return (m - mi[0] + frac) / step
    }
  }
}

// ---------------------------------------------------------------------------
// Seasonality detection
// ---------------------------------------------------------------------------

/** Season length detected from the autocorrelation of the linearly detrended series (1 = none). */
export function detectSeasonality(y: number[]): number {
  const n = y.length
  if (n < 6) return 1
  const xm = (n - 1) / 2
  const ym = y.reduce((a, b) => a + b, 0) / n
  let sxy = 0
  let sxx = 0
  for (let i = 0; i < n; i++) {
    sxy += (i - xm) * (y[i] - ym)
    sxx += (i - xm) ** 2
  }
  const slope = sxy / sxx
  const r = y.map((v, i) => v - (ym + slope * (i - xm)))
  const denom = r.reduce((a, b) => a + b * b, 0)
  if (denom === 0) return 1
  const maxLag = Math.min(MAX_SEASON, Math.floor(n / 2))
  const acf: number[] = []
  for (let lag = 0; lag <= maxLag + 1; lag++) {
    let s = 0
    for (let i = 0; i + lag < n; i++) s += r[i] * r[i + lag]
    acf.push(s / denom)
  }
  let best = 1
  let bestVal = 0.2
  for (let lag = 2; lag <= maxLag; lag++) {
    const v = acf[lag]
    if (v > acf[lag - 1] && v >= (acf[lag + 1] ?? -Infinity) && v > bestVal + 1e-9) {
      best = lag
      bestVal = v
    }
  }
  return best
}

// ---------------------------------------------------------------------------
// AAA exponential smoothing
// ---------------------------------------------------------------------------

export interface EtsFit {
  alpha: number
  beta: number
  gamma: number
  /** Season length (1 = no seasonality). */
  m: number
  level: number
  trend: number
  /** Seasonal components; season[i] applies to series index i (mod m) beyond the end. */
  season: number[]
  n: number
  /** One-step-ahead errors over the fitted part of the series. */
  errors: number[]
  /** One-step-ahead forecasts aligned with `errors`. */
  forecasts: number[]
  actuals: number[]
}

function run(y: number[], m: number, alpha: number, beta: number, gamma: number, keep: boolean): EtsFit {
  const n = y.length
  let level: number
  let trend: number
  const season: number[] = new Array(Math.max(1, m)).fill(0)
  let start: number
  if (m > 1) {
    const mean = (a: number, b: number) => {
      let s = 0
      for (let i = a; i < b; i++) s += y[i]
      return s / (b - a)
    }
    const m1 = mean(0, m)
    level = m1
    trend = n >= 2 * m ? (mean(m, 2 * m) - m1) / m : (y[m - 1] - y[0]) / Math.max(1, m - 1)
    for (let i = 0; i < m; i++) season[i] = y[i] - (m1 + (i - (m - 1) / 2) * trend)
    // states describe time m-1
    level = m1 + ((m - 1) / 2) * trend
    start = m
  } else {
    level = y[0]
    trend = n > 1 ? y[1] - y[0] : 0
    start = 1
  }
  const errors: number[] = []
  const forecasts: number[] = []
  const actuals: number[] = []
  let sse = 0
  for (let t = start; t < n; t++) {
    const si = m > 1 ? t % m : 0
    const s = m > 1 ? season[si] : 0
    const f = level + trend + s
    const e = y[t] - f
    sse += e * e
    if (keep) {
      errors.push(e)
      forecasts.push(f)
      actuals.push(y[t])
    }
    const prevLevel = level
    const prevTrend = trend
    level = alpha * (y[t] - s) + (1 - alpha) * (level + trend)
    trend = beta * (level - prevLevel) + (1 - beta) * prevTrend
    if (m > 1) season[si] = gamma * (y[t] - prevLevel - prevTrend) + (1 - gamma) * s
  }
  const fit: EtsFit = { alpha, beta, gamma: m > 1 ? gamma : 0, m, level, trend, season, n, errors, forecasts, actuals }
  ;(fit as EtsFit & { sse: number }).sse = sse
  return fit
}

/** Nelder-Mead on the unit cube (parameters are clamped into [0, 1]). */
function minimise(f: (p: number[]) => number, start: number[]): number[] {
  const dim = start.length
  const clamp = (p: number[]) => p.map((x) => Math.min(1, Math.max(0, x)))
  let simplex = [clamp(start)]
  for (let i = 0; i < dim; i++) {
    const p = [...start]
    p[i] = p[i] + 0.25 > 1 ? p[i] - 0.25 : p[i] + 0.25
    simplex.push(clamp(p))
  }
  let values = simplex.map(f)
  for (let iter = 0; iter < 300 * dim; iter++) {
    const order = values.map((_, i) => i).sort((a, b) => values[a] - values[b])
    simplex = order.map((i) => simplex[i])
    values = order.map((i) => values[i])
    if (Math.abs(values[dim] - values[0]) <= 1e-12 * (Math.abs(values[0]) + 1e-12)) break
    const centroid = new Array(dim).fill(0)
    for (let i = 0; i < dim; i++) for (let d = 0; d < dim; d++) centroid[d] += simplex[i][d] / dim
    const worst = simplex[dim]
    const along = (t: number) => clamp(centroid.map((c, d) => c + t * (worst[d] - c)))
    const xr = along(-1)
    const fr = f(xr)
    if (fr < values[0]) {
      const xe = along(-2)
      const fe = f(xe)
      if (fe < fr) {
        simplex[dim] = xe
        values[dim] = fe
      } else {
        simplex[dim] = xr
        values[dim] = fr
      }
    } else if (fr < values[dim - 1]) {
      simplex[dim] = xr
      values[dim] = fr
    } else {
      const xc = along(0.5)
      const fc = f(xc)
      if (fc < values[dim]) {
        simplex[dim] = xc
        values[dim] = fc
      } else {
        for (let i = 1; i <= dim; i++) {
          simplex[i] = clamp(simplex[i].map((x, d) => simplex[0][d] + 0.5 * (x - simplex[0][d])))
          values[i] = f(simplex[i])
        }
      }
    }
  }
  let best = 0
  for (let i = 1; i < values.length; i++) if (values[i] < values[best]) best = i
  return simplex[best]
}

export function fitEts(y: number[], m: number): EtsFit {
  const seasonal = m > 1
  const sse = (p: number[]) => (run(y, m, p[0], p[1], seasonal ? p[2] : 0, false) as EtsFit & { sse: number }).sse
  // Several starts guard against the local minima of small series.
  let best: number[] | null = null
  let bestV = Infinity
  const starts = seasonal ? [[0.3, 0.1, 0.1], [0.7, 0.05, 0.3], [0.1, 0.01, 0.05]] : [[0.3, 0.1], [0.8, 0.05], [0.1, 0.01]]
  for (const s of starts) {
    const p = minimise(sse, s)
    const v = sse(p)
    if (v < bestV) {
      bestV = v
      best = p
    }
  }
  const p = best!
  return run(y, m, p[0], p[1], seasonal ? p[2] : 0, true)
}

/** Validate the seasonality argument (before truncating: -0.5 is invalid). */
function seasonValue(v: Value | undefined, ctx: Ctx): number | undefined {
  const s = optNum(v, ctx)
  if (s === undefined) return undefined
  if (!(s >= 0) || s > MAX_SEASON) throw ERR.NUM
  return Math.trunc(s)
}

function seasonArg(v: Value | undefined, ctx: Ctx, y: number[]): number {
  const k = seasonValue(v, ctx)
  if (k === undefined) return detectSeasonality(y)
  if (k === 1) return detectSeasonality(y)
  if (k === 0) return 1
  if (k >= y.length) throw ERR.NUM
  return k
}

/** Forecast `h` steps after the last observation (fractional steps interpolate). */
function forecastAt(fit: EtsFit, h: number): number {
  const at = (k: number) => fit.level + k * fit.trend + (fit.m > 1 ? fit.season[(fit.n - 1 + k) % fit.m] : 0)
  const lo = Math.floor(h)
  if (lo === h) return at(h)
  return at(lo) + (at(lo + 1) - at(lo)) * (h - lo)
}

function stepsAhead(target: number, s: Series): number {
  const h = s.pos(target) - (s.y.length - 1)
  if (h < -1e-9) throw ERR.NUM
  return Math.max(0, h)
}

function rmse(fit: EtsFit): number {
  if (!fit.errors.length) return 0
  return Math.sqrt(fit.errors.reduce((a, e) => a + e * e, 0) / fit.errors.length)
}

/** Lift a scalar computation over an array of target dates (Excel accepts arrays of targets). */
function overTargets(target: Value, ctx: Ctx, f: (t: number) => number): Value {
  const m = ctx.matrix(target)
  const out = m.map((v) => {
    if (isErr(v)) return v
    try {
      return f(num(v))
    } catch (e) {
      if (isErr(e)) return e
      throw e
    }
  })
  return out.rows === 1 && out.cols === 1 ? out.data[0] : out
}

define(C, [
  {
    name: 'FORECAST.ETS',
    sig: 'FORECAST.ETS(target_date, values, timeline, [seasonality], [data_completion], [aggregation])',
    desc: 'Returns a future value based on existing historical values using the AAA version of the Exponential Smoothing (ETS) algorithm.',
    kinds: 'a',
    fn: ([target, values, timeline, seas, completion, aggregation], ctx) => {
      const s = series(values, timeline, completion, aggregation, ctx)
      const fit = fitEts(s.y, seasonArg(seas, ctx, s.y))
      return overTargets(target, ctx, (t) => forecastAt(fit, stepsAhead(t, s)))
    }
  },
  {
    name: 'FORECAST.ETS.CONFINT',
    sig: 'FORECAST.ETS.CONFINT(target_date, values, timeline, [confidence_level], [seasonality], [data_completion], [aggregation])',
    desc: 'Returns a confidence interval for the forecast value at the specified target date.',
    kinds: 'a',
    fn: ([target, values, timeline, level, seas, completion, aggregation], ctx) => {
      const cl = optNum(level, ctx) ?? 0.95
      if (!(cl > 0 && cl < 1)) throw ERR.NUM
      const s = series(values, timeline, completion, aggregation, ctx)
      const fit = fitEts(s.y, seasonArg(seas, ctx, s.y))
      const sigma = rmse(fit)
      const z = normInv((1 + cl) / 2)
      return overTargets(target, ctx, (t) => {
        const h = Math.max(1, Math.ceil(stepsAhead(t, s)))
        let v = 1
        for (let j = 1; j < h; j++) {
          const c = fit.alpha * (1 + j * fit.beta) + (fit.m > 1 && j % fit.m === 0 ? fit.gamma * (1 - fit.alpha) : 0)
          v += c * c
        }
        return z * sigma * Math.sqrt(v)
      })
    }
  },
  {
    name: 'FORECAST.ETS.SEASONALITY',
    sig: 'FORECAST.ETS.SEASONALITY(values, timeline, [data_completion], [aggregation])',
    desc: 'Returns the length of the repetitive pattern Excel detects for the specified time series.',
    kinds: 'a',
    fn: ([values, timeline, completion, aggregation], ctx) => {
      const s = series(values, timeline, completion, aggregation, ctx)
      return detectSeasonality(s.y)
    }
  },
  {
    name: 'FORECAST.ETS.STAT',
    sig: 'FORECAST.ETS.STAT(values, timeline, statistic_type, [seasonality], [data_completion], [aggregation])',
    desc: 'Returns a statistical value (alpha, beta, gamma, MASE, SMAPE, MAE, RMSE or step size) as a result of time series forecasting.',
    kinds: 'a',
    fn: ([values, timeline, type, seas, completion, aggregation], ctx) => {
      const st = Math.trunc(optNum(type, ctx) ?? NaN)
      if (!(st >= 1 && st <= 8)) throw ERR.NUM
      // Every argument is validated before any result, including the step size.
      seasonValue(seas, ctx)
      const s = series(values, timeline, completion, aggregation, ctx)
      if (st === 8) return s.step
      const fit = fitEts(s.y, seasonArg(seas, ctx, s.y))
      const e = fit.errors
      const n = e.length || 1
      switch (st) {
        case 1: return fit.alpha
        case 2: return fit.beta
        case 3: return fit.gamma
        case 4: {
          let naive = 0
          for (let i = 1; i < s.y.length; i++) naive += Math.abs(s.y[i] - s.y[i - 1])
          naive /= Math.max(1, s.y.length - 1)
          if (naive === 0) throw ERR.DIV0
          return e.reduce((a, x) => a + Math.abs(x), 0) / n / naive
        }
        case 5: {
          let sm = 0
          for (let i = 0; i < e.length; i++) {
            const d = Math.abs(fit.actuals[i]) + Math.abs(fit.forecasts[i])
            if (d) sm += (2 * Math.abs(e[i])) / d
          }
          return sm / n
        }
        case 6: return e.reduce((a, x) => a + Math.abs(x), 0) / n
        default: return rmse(fit)
      }
    }
  }
])

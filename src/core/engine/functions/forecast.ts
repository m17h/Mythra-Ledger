/**
 * FORECAST.ETS, FORECAST.ETS.CONFINT, FORECAST.ETS.SEASONALITY, FORECAST.ETS.STAT: the arguments and
 * the time axis. The model itself is in ets.ts.
 *   - the timeline needs a constant step (gaps are completed per `data_completion`, 1 = average of
 *     neighbours, 0 = zeros); duplicate time points are combined with `aggregation`
 *   - seasonality: 1 (default) = detect, 0 = none, n = season length (max 8760)
 *   - aggregation: 1 AVERAGE, 2 COUNT, 3 COUNTA, 4 MAX, 5 MEDIAN, 6 MIN, 7 SUM
 */
import type { Ctx } from '../evaluator'
import { define } from './registry'
import { ERR, isErr, num, type Scalar, type Value } from './helpers'
import { detectSeason, etsDeviation, fitEts, type EtsFit } from './ets'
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

/** Validate the seasonality argument (before truncating: -0.5 is invalid). */
function seasonValue(v: Value | undefined, ctx: Ctx): number | undefined {
  const s = optNum(v, ctx)
  if (s === undefined) return undefined
  if (!(s >= 0) || s > MAX_SEASON) throw ERR.NUM
  return Math.trunc(s)
}

function seasonArg(v: Value | undefined, ctx: Ctx, y: number[]): number {
  const k = seasonValue(v, ctx)
  if (k === undefined || k === 1) return detectSeason(y) || 1
  if (k === 0) return 1
  if (k >= y.length) throw ERR.NUM
  return k
}

/** Forecast `h` steps after the last observation (fractional steps interpolate). */
function forecastAt(fit: EtsFit, h: number): number {
  const lo = Math.floor(h)
  const at = fit.forecast(lo)
  return lo === h ? at : at + (fit.forecast(lo + 1) - at) * (h - lo)
}

function stepsAhead(target: number, s: Series): number {
  const h = s.pos(target) - (s.y.length - 1)
  if (h < -1e-9) throw ERR.NUM
  return Math.max(0, h)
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
      const m = seasonArg(seas, ctx, s.y)
      const fit = fitEts(s.y, m)
      const z = normInv((1 + cl) / 2)
      return overTargets(target, ctx, (t) => z * etsDeviation(fit, m, Math.max(1, Math.ceil(stepsAhead(t, s)))))
    }
  },
  {
    name: 'FORECAST.ETS.SEASONALITY',
    sig: 'FORECAST.ETS.SEASONALITY(values, timeline, [data_completion], [aggregation])',
    desc: 'Returns the length of the repetitive pattern Excel detects for the specified time series.',
    kinds: 'a',
    fn: ([values, timeline, completion, aggregation], ctx) => {
      const s = series(values, timeline, completion, aggregation, ctx)
      return detectSeason(s.y)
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
      if (st === 1) return fit.alpha
      if (st === 2) return fit.beta
      if (st === 3) return fit.gamma
      const { y } = s
      const from = fit.statFrom
      const mean = (f: (e: number, i: number) => number): number => {
        let sum = 0
        for (let i = from; i < y.length; i++) sum += f(fit.errors[i], i)
        return sum / (y.length - from)
      }
      if (st === 7) return Math.sqrt(mean((e) => e * e))
      if (st === 5) return mean((e, i) => (e ? (2 * Math.abs(e)) / (Math.abs(y[i]) + Math.abs(y[i] - e)) : 0))
      const mae = mean(Math.abs)
      if (st === 6) return mae
      // Scaled by what "as the value before" misses in the part before (in all of a short series).
      const known = from || y.length
      let naive = 0
      for (let i = 1; i < known; i++) naive += Math.abs(y[i] - y[i - 1]) / (known - 1)
      if (naive === 0 && mae > 0) throw ERR.DIV0
      return naive && mae / naive
    }
  }
])

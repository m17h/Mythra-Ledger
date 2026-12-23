/**
 * Axis scaling: "nice" tick values like Excel's automatic axis bounds.
 * Pure TS (no DOM) — unit tested.
 */

import type { AxisFormat } from './types'

export interface AxisScale {
  min: number
  max: number
  step: number
  ticks: number[]
  /** Base of a logarithmic scale. */
  log?: number
  /** Minor tick values (only when asked for). */
  minor?: number[]
}

/** Round a span to 1, 2, 2.5, 5 or 10 × 10^k. `round` picks the nearest, otherwise the next larger. */
export function niceNum(span: number, round: boolean): number {
  if (!(span > 0) || !Number.isFinite(span)) return 1
  const exp = Math.floor(Math.log10(span))
  const f = span / Math.pow(10, exp)
  let nf: number
  if (round) nf = f < 1.5 ? 1 : f < 2.25 ? 2 : f < 3.5 ? 2.5 : f < 7.5 ? 5 : 10
  else nf = f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10
  return nf * Math.pow(10, exp)
}

/** Distance between the ticks of an automatic axis: the smallest of 1, 2, 5 × 10^k that leaves at most `most` intervals. */
export function tickStep(span: number, most: number): number {
  if (!(span > 0) || !Number.isFinite(span)) return 1
  const raw = (span / most) * (1 - 1e-9), unit = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / unit
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * unit
}

/** Remove binary noise from tick values (0.30000000000000004 -> 0.3). */
export function cleanNumber(v: number, step: number): number {
  // Snap to the step grid, then drop noise relative to the step's magnitude (works for 1e-16 too).
  const s = Math.abs(step)
  const snapped = s > 0 && Number.isFinite(s) && Math.abs(v / s) < 1e15 ? Math.round(v / s) * s : v
  if (snapped === 0 || !Number.isFinite(snapped)) return 0
  const digits = Math.max(1, Math.min(15, Math.floor(Math.log10(Math.abs(snapped))) - Math.floor(Math.log10(s || Math.abs(snapped))) + 3))
  const r = Number(snapped.toPrecision(digits))
  return Object.is(r, -0) ? 0 : r
}

export interface ScaleOptions {
  /** Approximate maximum number of intervals. */
  maxTicks?: number
  /** Force zero into the range (column/bar/area value axes). */
  includeZero?: boolean
  /** Fixed bounds override automatic ones. */
  fixedMin?: number
  fixedMax?: number
}

/**
 * Compute a nice axis covering [lo, hi]. Like Excel, a value axis whose data are all positive starts
 * at zero unless the data sit in a narrow band far from zero (min > 5/6 of max); then it starts half
 * the band below the data.
 */
export function niceScale(lo: number, hi: number, opts: ScaleOptions = {}): AxisScale {
  const maxTicks = Math.max(2, opts.maxTicks ?? 6)
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) {
    lo = 0
    hi = 1
  }
  if (lo > hi) [lo, hi] = [hi, lo]
  if (opts.includeZero) {
    if (lo > 0) lo = 0
    if (hi < 0) hi = 0
  } else if (lo > 0) lo = lo < (hi * 5) / 6 ? 0 : lo - (hi - lo) / 2
  else if (hi < 0) hi = hi > (lo * 5) / 6 ? 0 : hi + (hi - lo) / 2
  if (opts.fixedMin !== undefined) lo = opts.fixedMin
  if (opts.fixedMax !== undefined) hi = opts.fixedMax
  if (lo === hi) {
    if (lo === 0) hi = 1
    else if (lo > 0) lo = opts.fixedMin ?? 0
    else hi = opts.fixedMax ?? 0
    if (lo === hi) hi = lo + 1
  }
  // Excel leaves ~5% headroom beyond the data before rounding out to the next tick.
  const pad = (hi - lo) * 0.05
  const step = tickStep((opts.fixedMax === undefined && hi > 0 ? hi + pad : hi) - (opts.fixedMin === undefined && lo < 0 ? lo - pad : lo), maxTicks)
  const min = opts.fixedMin ?? Math.floor((lo < 0 ? lo - pad : lo) / step + 1e-9) * step
  const max = opts.fixedMax ?? Math.ceil((hi > 0 ? hi + pad : hi) / step - 1e-9) * step
  const ticks: number[] = []
  const n = Math.round((max - min) / step)
  for (let i = 0; i <= n && ticks.length < 200; i++) ticks.push(cleanNumber(min + i * step, step))
  if (opts.fixedMax !== undefined && ticks[ticks.length - 1] < max - step * 1e-6) ticks.push(cleanNumber(max, step))
  return { min: cleanNumber(min, step), max: cleanNumber(max, step), step, ticks }
}

/** Most ticks an axis gets, whatever units are asked for. */
const TICK_CAP = 1000

function ticksFrom(min: number, max: number, step: number): number[] {
  const out: number[] = []
  for (let i = 0; out.length < TICK_CAP; i++) {
    const v = min + i * step
    if (v > max + step * 1e-6) break
    // Only binary noise goes: the lower bound need not be a multiple of the unit.
    out.push(Math.abs(v) < step * 1e-9 ? 0 : Number(v.toPrecision(12)))
  }
  return out
}

/** The scale of a value axis with its format: fixed bounds and units, logarithmic, minor ticks. */
export function axisScale(lo: number, hi: number, f: AxisFormat = {}, opts: ScaleOptions & { minor?: boolean } = {}): AxisScale {
  if (f.log && f.log > 1) return logScale(lo, hi, f, opts)
  const min = f.min ?? opts.fixedMin, max = f.max ?? opts.fixedMax
  let s: AxisScale
  if (min === undefined && max === undefined && !(f.major && f.major > 0)) s = niceScale(lo, hi, opts)
  else {
    const auto = niceScale(lo, hi, { ...opts, fixedMin: min, fixedMax: max })
    const from = auto.min, to = auto.max > auto.min ? auto.max : auto.min + 1
    // Never more ticks than an axis can hold, even with a tiny unit.
    const step = f.major && f.major > 0 && (to - from) / f.major <= TICK_CAP ? f.major : auto.step
    const a = min ?? Math.floor(from / step + 1e-9) * step, b = max ?? Math.ceil(to / step - 1e-9) * step
    s = { min: a, max: b > a ? b : a + step, step, ticks: [] }
    // Values run from the lower bound, as in Excel (also when it is no multiple of the unit).
    s.ticks = ticksFrom(s.min, s.max, step)
  }
  if (opts.minor) {
    const m = f.minor && f.minor > 0 && (s.max - s.min) / f.minor <= TICK_CAP ? f.minor : s.step / 5
    s.minor = ticksFrom(s.min, s.max, m)
  }
  return s
}

function logScale(lo: number, hi: number, f: AxisFormat, opts: ScaleOptions & { minor?: boolean }): AxisScale {
  const base = f.log!, at = (v: number) => Math.log(v) / Math.log(base)
  if (!(hi > 0)) { lo = 1; hi = base }
  if (!(lo > 0)) lo = Math.min(1, hi)
  const min = f.min && f.min > 0 ? f.min : base ** Math.floor(at(Math.min(lo, 1) === lo ? lo : 1) + 1e-9)
  let max = f.max && f.max > min ? f.max : base ** Math.ceil(at(hi) - 1e-9)
  if (max <= min) max = min * base
  const decades = Math.log(max / min) / Math.log(base)
  let step = f.major && f.major > 1 ? f.major : base
  while (Math.log(max / min) / Math.log(step) > Math.max(2, opts.maxTicks ?? 10) && !f.major) step *= base
  const ticks: number[] = []
  for (let v = min; v <= max * (1 + 1e-9) && ticks.length < TICK_CAP; v *= step) ticks.push(Number(v.toPrecision(12)))
  const s: AxisScale = { min, max, step, ticks, log: base }
  if (opts.minor) {
    s.minor = []
    if (decades < 100) for (let d = min; d < max; d *= base) for (let k = 1; k < Math.min(base, 100); k++) if (d * k <= max) s.minor.push(d * k)
  }
  return s
}

/** Map a value into pixel space. */
export function project(v: number, s: AxisScale, from: number, to: number): number {
  if (s.max === s.min) return from
  if (s.log) return from + ((Math.log(Math.max(v, s.min * 1e-6)) - Math.log(s.min)) / (Math.log(s.max) - Math.log(s.min))) * (to - from)
  return from + ((v - s.min) / (s.max - s.min)) * (to - from)
}

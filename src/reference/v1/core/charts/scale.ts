/**
 * Axis scaling: "nice" tick values like Excel's automatic axis bounds.
 * Pure TS (no DOM) — unit tested.
 */

export interface AxisScale {
  min: number
  max: number
  step: number
  ticks: number[]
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
 * at zero unless the data sit in a narrow band far from zero (min > 5/6 of max).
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
  } else if (lo > 0 && lo < (hi * 5) / 6) lo = 0
  else if (hi < 0 && hi > (lo * 5) / 6) hi = 0
  if (opts.fixedMin !== undefined) lo = opts.fixedMin
  if (opts.fixedMax !== undefined) hi = opts.fixedMax
  if (lo === hi) {
    if (lo === 0) hi = 1
    else if (lo > 0) lo = opts.fixedMin ?? 0
    else hi = opts.fixedMax ?? 0
    if (lo === hi) hi = lo + 1
  }
  const step = niceNum((hi - lo) / maxTicks, false)
  // Excel leaves ~5% headroom beyond the data before rounding out to the next tick.
  const pad = (hi - lo) * 0.05
  const min = opts.fixedMin ?? Math.floor((lo < 0 ? lo - pad : lo) / step + 1e-9) * step
  const max = opts.fixedMax ?? Math.ceil((hi > 0 ? hi + pad : hi) / step - 1e-9) * step
  const ticks: number[] = []
  const n = Math.round((max - min) / step)
  for (let i = 0; i <= n && ticks.length < 200; i++) ticks.push(cleanNumber(min + i * step, step))
  if (opts.fixedMax !== undefined && ticks[ticks.length - 1] < max - step * 1e-6) ticks.push(cleanNumber(max, step))
  return { min: cleanNumber(min, step), max: cleanNumber(max, step), step, ticks }
}

/** Map a value into pixel space. */
export function project(v: number, s: AxisScale, from: number, to: number): number {
  if (s.max === s.min) return from
  return from + ((v - s.min) / (s.max - s.min)) * (to - from)
}

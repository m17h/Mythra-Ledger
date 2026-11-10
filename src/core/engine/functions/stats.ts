/** Descriptive-statistics kernels on plain number arrays (throw Excel errors). */
import { ERR } from '../values'
import { ksum, variance } from './helpers'

export function sortedCopy(xs: number[]): number[] {
  return Float64Array.from(xs).sort() as unknown as number[]
}

export function median(xs: number[]): number {
  if (!xs.length) throw ERR.NUM
  const s = Array.from(sortedCopy(xs))
  const n = s.length
  return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2
}

/** Most frequent value; ties -> first occurring. #N/A if no duplicates. */
export function modeSngl(xs: number[]): number {
  const counts = new Map<number, number>()
  let best = NaN
  let bestCount = 1
  for (const x of xs) {
    const c = (counts.get(x) ?? 0) + 1
    counts.set(x, c)
    if (c > bestCount) {
      bestCount = c
      best = x
    }
  }
  if (bestCount < 2) throw ERR.NA
  // first occurring among the maximum counts
  for (const x of xs) if (counts.get(x) === bestCount) return x
  return best
}

export function modeMult(xs: number[]): number[] {
  const counts = new Map<number, number>()
  for (const x of xs) counts.set(x, (counts.get(x) ?? 0) + 1)
  let max = 1
  for (const c of counts.values()) max = Math.max(max, c)
  if (max < 2) throw ERR.NA
  const out: number[] = []
  const seen = new Set<number>()
  for (const x of xs) {
    if (counts.get(x) === max && !seen.has(x)) {
      seen.add(x)
      out.push(x)
    }
  }
  return out
}

export function percentileInc(xs: number[], k: number): number {
  if (!xs.length || k < 0 || k > 1) throw ERR.NUM
  const s = Array.from(sortedCopy(xs))
  const h = (s.length - 1) * k
  const lo = Math.floor(h)
  const hi = Math.min(lo + 1, s.length - 1)
  return s[lo] + (h - lo) * (s[hi] - s[lo])
}

export function percentileExc(xs: number[], k: number): number {
  const n = xs.length
  if (!n || k <= 0 || k >= 1) throw ERR.NUM
  const h = (n + 1) * k
  if (h < 1 || h > n) throw ERR.NUM
  const s = Array.from(sortedCopy(xs))
  const lo = Math.floor(h)
  if (lo >= n) return s[n - 1]
  return s[lo - 1] + (h - lo) * (s[lo] - s[lo - 1])
}

export function quartileInc(xs: number[], q: number): number {
  q = Math.trunc(q)
  if (q < 0 || q > 4) throw ERR.NUM
  return percentileInc(xs, q / 4)
}

export function quartileExc(xs: number[], q: number): number {
  q = Math.trunc(q)
  if (q <= 0 || q >= 4) throw ERR.NUM
  return percentileExc(xs, q / 4)
}

export function large(xs: number[], k: number): number {
  const kk = Math.ceil(k)
  if (!xs.length || kk < 1 || kk > xs.length) throw ERR.NUM
  const s = Array.from(sortedCopy(xs))
  return s[s.length - kk]
}

export function small(xs: number[], k: number): number {
  const kk = Math.ceil(k)
  if (!xs.length || kk < 1 || kk > xs.length) throw ERR.NUM
  const s = Array.from(sortedCopy(xs))
  return s[kk - 1]
}

export function stdev(xs: number[], sample: boolean): number {
  return Math.sqrt(variance(xs, sample))
}

export function product(xs: number[]): number {
  if (!xs.length) return 0
  let p = 1
  for (const x of xs) p *= x
  return p
}

export function sum(xs: number[]): number {
  return ksum(xs)
}

export function average(xs: number[]): number {
  if (!xs.length) throw ERR.DIV0
  return ksum(xs) / xs.length
}

export function maxOf(xs: number[]): number {
  let m = -Infinity
  for (const x of xs) if (x > m) m = x
  return xs.length ? m : 0
}

export function minOf(xs: number[]): number {
  let m = Infinity
  for (const x of xs) if (x < m) m = x
  return xs.length ? m : 0
}

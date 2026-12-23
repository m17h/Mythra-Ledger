/** Numbers behind the analysis tools: plain arrays in, plain numbers out. */
import { betaI, invert, normCdf, normInv, tCdf, fCdf } from '../engine/functions/special'
import { ksum, variance } from '../engine/functions/helpers'

export { normCdf, normInv }

export const mean = (x: readonly number[]): number => ksum(x as number[]) / x.length
/** Sample variance; NaN below two values. */
export const varS = (x: readonly number[]): number => (x.length < 2 ? NaN : variance(x as number[], true))
export const varP = (x: readonly number[]): number => (x.length ? variance(x as number[], false) : NaN)
export const cross = (x: readonly number[], y: readonly number[]): number => { const a = mean(x), b = mean(y); return ksum(x.map((v, i) => (v - a) * (y[i] - b))) }
export const correlation = (x: readonly number[], y: readonly number[]): number => { const d = Math.sqrt(cross(x, x) * cross(y, y)); return d === 0 ? NaN : cross(x, y) / d }

export function skewness(x: readonly number[]): number {
  const n = x.length, m = mean(x), s = Math.sqrt(varS(x))
  return n < 3 || !(s > 0) ? NaN : (n / ((n - 1) * (n - 2))) * ksum(x.map((v) => ((v - m) / s) ** 3))
}
export function kurtosis(x: readonly number[]): number {
  const n = x.length, m = mean(x), s = Math.sqrt(varS(x))
  return n < 4 || !(s > 0) ? NaN : ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * ksum(x.map((v) => ((v - m) / s) ** 4)) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3))
}

// Tails computed directly, so small probabilities keep their digits.
export const tTail = (t: number, df: number): number => { const p = 0.5 * betaI(df / (df + t * t), df / 2, 0.5); return t >= 0 ? p : 1 - p }
export const fTail = (f: number, d1: number, d2: number): number => (f <= 0 ? 1 : betaI(d2 / (d1 * f + d2), d2 / 2, d1 / 2))
/** Value that is exceeded with probability p. */
export const tCrit = (p: number, df: number): number => invert((x) => tCdf(x, df), 1 - p, -10, 10)
export const fCrit = (p: number, d1: number, d2: number): number => invert((x) => fCdf(Math.max(0, x), d1, d2), 1 - p, 0, 10)

export interface Regression {
  /** Constant first (0 when it is forced to 0). */
  beta: number[]
  se: number[]
  fitted: number[]
  residuals: number[]
  ssReg: number
  ssRes: number
  dfReg: number
  dfRes: number
  /** Variables that are combinations of the others: their coefficient is 0. */
  dropped: boolean[]
}

/** Least squares by Householder reflections, which keep far more digits than normal equations. x: one array per variable. */
export function regression(y: readonly number[], x: readonly (readonly number[])[], zero = false): Regression {
  const n = y.length, cols = [...(zero ? [] : [new Array<number>(n).fill(1)]), ...x.map((c) => [...c])], p = cols.length
  const q = [...y], norms = cols.map((c) => Math.hypot(...c)), used: number[] = [], diag: number[] = [], dropped = new Array<boolean>(p).fill(false)
  let rank = 0
  for (let j = 0; j < p; j++) {
    const c = cols[j]
    let s = 0
    for (let i = rank; i < n; i++) s += c[i] * c[i]
    s = Math.sqrt(s)
    if (rank >= n || !(s > 1e-10 * norms[j]) || norms[j] === 0) { dropped[j] = true; continue }
    const alpha = c[rank] > 0 ? -s : s, v = c.slice(rank)
    v[0] -= alpha
    const vv = v.reduce((t, w) => t + w * w, 0)
    const turn = (a: number[]) => { let d = 0; for (let i = 0; i < v.length; i++) d += v[i] * a[rank + i]; d = (2 * d) / vv; for (let i = 0; i < v.length; i++) a[rank + i] -= d * v[i] }
    for (let k = j + 1; k < p; k++) turn(cols[k])
    turn(q)
    diag.push(alpha)
    used.push(j)
    rank++
  }
  // R b = q, and the rows of the inverse of R for the standard errors.
  const r = (i: number, k: number) => (i === k ? diag[i] : cols[used[k]][i])
  const solve = (b: number[]) => { const out = new Array<number>(rank).fill(0); for (let i = rank - 1; i >= 0; i--) { let t = b[i]; for (let k = i + 1; k < rank; k++) t -= r(i, k) * out[k]; out[i] = t / diag[i] } return out }
  const b = solve(q.slice(0, rank)), size = new Array<number>(rank).fill(0)
  for (let k = 0; k < rank; k++) { const e = new Array<number>(rank).fill(0); e[k] = 1; solve(e).forEach((v, i) => (size[i] += v * v)) }
  const all = new Array<number>(p).fill(0), wide = new Array<number>(p).fill(0)
  used.forEach((j, i) => { all[j] = b[i]; wide[j] = size[i] })
  const source = [...(zero ? [] : [null]), ...x]
  const fitted = y.map((_, i) => ksum(all.map((v, j) => (dropped[j] ? 0 : v * (source[j]?.[i] ?? 1)))))
  const residuals = y.map((v, i) => v - fitted[i]), ssRes = ksum(residuals.map((e) => e * e))
  const m = zero ? 0 : mean(y), total = ksum(y.map((v) => (v - m) ** 2)), dfRes = n - rank
  const se = wide.map((v) => (dfRes > 0 ? Math.sqrt((v * ssRes) / dfRes) : NaN))
  return { beta: zero ? [0, ...all] : all, se: zero ? [NaN, ...se] : se, fitted, residuals, ssReg: total - ssRes, ssRes, dfReg: rank - (zero ? 0 : 1), dfRes, dropped: zero ? [false, ...dropped] : dropped }
}

/** Discrete Fourier transform of 2^k numbers; `inverse` divides by the count. */
export function fourier(re: number[], im: number[], inverse = false): void {
  const n = re.length
  for (let i = 1, j = 0; i < n; i++) {
    let bit = n >> 1
    for (; j & bit; bit >>= 1) j ^= bit
    j ^= bit
    if (i < j) { [re[i], re[j]] = [re[j], re[i]]; [im[i], im[j]] = [im[j], im[i]] }
  }
  for (let len = 2; len <= n; len *= 2) {
    const half = len / 2, sign = inverse ? 1 : -1
    for (let k = 0; k < half; k++) {
      // Exact values on the axes, so that zeros come out as zeros.
      const q = (4 * k) / len, c = q === 0 ? 1 : q === 1 ? 0 : Math.cos((2 * Math.PI * k) / len), s = q === 0 ? 0 : q === 1 ? sign : sign * Math.sin((2 * Math.PI * k) / len)
      for (let i = k; i < n; i += len) {
        const j = i + half, a = re[j] * c - im[j] * s, b = re[j] * s + im[j] * c
        re[j] = re[i] - a; im[j] = im[i] - b; re[i] += a; im[i] += b
      }
    }
  }
  if (inverse) for (let i = 0; i < n; i++) { re[i] /= n; im[i] /= n }
}

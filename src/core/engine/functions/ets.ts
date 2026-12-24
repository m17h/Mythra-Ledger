/**
 * The model behind the FORECAST.ETS functions, worked out from Excel's own answers (Excel documents
 * only "AAA exponential smoothing"): the season, the start, the choice of the parameters, the
 * forecast and its statistics. How sure each part is, and how it was found: the engine README.
 *
 * The parameters are not optimised: Excel tries a fixed list and keeps the best, so its answers can
 * be matched to the last digits. Finding the season is the part that is not fully known.
 */

const MAX_SEASON = 8760

/** Slope of the least-squares line through equally spaced values. */
function slope(v: ArrayLike<number>, from = 0, step = 1): number {
  const n = Math.ceil((v.length - from) / step)
  if (n < 2) return 0
  let mean = 0
  for (let i = 0; i < n; i++) mean += v[from + i * step]
  mean /= n
  const mid = (n - 1) / 2
  let xy = 0
  let xx = 0
  for (let i = 0; i < n; i++) {
    xy += (i - mid) * (v[from + i * step] - mean)
    xx += (i - mid) * (i - mid)
  }
  return xy / xx
}

// ---------------------------------------------------------------------------
// The season
// ---------------------------------------------------------------------------

/** In-place Fourier transform; the length is a power of two. */
function fft(re: Float64Array, im: Float64Array): void {
  const n = re.length
  for (let i = 1, j = 0; i < n; i++) {
    let bit = n >> 1
    for (; j & bit; bit >>= 1) j ^= bit
    j ^= bit
    if (i < j) {
      const a = re[i]; re[i] = re[j]; re[j] = a
      const b = im[i]; im[i] = im[j]; im[j] = b
    }
  }
  for (let len = 2; len <= n; len <<= 1) {
    const half = len >> 1
    const cos = new Float64Array(half)
    const sin = new Float64Array(half)
    for (let k = 0; k < half; k++) {
      cos[k] = Math.cos((2 * Math.PI * k) / len)
      sin[k] = -Math.sin((2 * Math.PI * k) / len)
    }
    for (let i = 0; i < n; i += len) {
      for (let k = 0; k < half; k++) {
        const p = i + k
        const q = p + half
        const a = re[q] * cos[k] - im[q] * sin[k]
        const b = re[q] * sin[k] + im[q] * cos[k]
        re[q] = re[p] - a
        im[q] = im[p] - b
        re[p] += a
        im[p] += b
      }
    }
  }
}

const powerOfTwo = (n: number): number => 2 ** Math.ceil(Math.log2(n))

/** Power of the frequencies k/n, k = 1 … n/2 (index 0 is not used). */
function periodogram(x: Float64Array): Float64Array {
  const n = x.length
  const out = new Float64Array((n >> 1) + 1)
  if (n <= 256) {
    for (let k = 1; k < out.length; k++) {
      let c = 0
      let s = 0
      for (let i = 0; i < n; i++) {
        const w = (2 * Math.PI * ((k * i) % n)) / n
        c += x[i] * Math.cos(w)
        s += x[i] * Math.sin(w)
      }
      out[k] = c * c + s * s
    }
    return out
  }
  // Bluestein's transform: any length through powers of two.
  const size = powerOfTwo(2 * n)
  const chirp = (i: number): number => (Math.PI * ((i * i) % (2 * n))) / n
  const ar = new Float64Array(size)
  const ai = new Float64Array(size)
  const br = new Float64Array(size)
  const bi = new Float64Array(size)
  for (let i = 0; i < n; i++) {
    const w = chirp(i)
    ar[i] = x[i] * Math.cos(w)
    ai[i] = -x[i] * Math.sin(w)
    br[i] = Math.cos(w)
    bi[i] = Math.sin(w)
    if (i) {
      br[size - i] = br[i]
      bi[size - i] = bi[i]
    }
  }
  fft(ar, ai)
  fft(br, bi)
  for (let i = 0; i < size; i++) {
    const r = ar[i] * br[i] - ai[i] * bi[i]
    ai[i] = -(ar[i] * bi[i] + ai[i] * br[i]) // (conjugated: the next transform is the inverse one)
    ar[i] = r
  }
  fft(ar, ai)
  for (let k = 1; k < out.length; k++) out[k] = (ar[k] * ar[k] + ai[k] * ai[k]) / size / size
  return out
}

/** Autocorrelation at every lag, corrected for the shorter overlap: sum(x[i] x[i+k]) / sum(x²) · n/(n−k). */
function autocorrelation(x: Float64Array): Float64Array {
  const n = x.length
  const u = new Float64Array(n)
  if (n <= 256) {
    for (let k = 0; k < n; k++) for (let i = 0; i + k < n; i++) u[k] += x[i] * x[i + k]
  } else {
    const size = powerOfTwo(2 * n)
    const re = new Float64Array(size)
    const im = new Float64Array(size)
    re.set(x)
    fft(re, im)
    for (let i = 0; i < size; i++) {
      re[i] = re[i] * re[i] + im[i] * im[i]
      im[i] = 0
    }
    fft(re, im)
    for (let k = 0; k < n; k++) u[k] = re[k]
  }
  const all = u[0]
  for (let k = 0; k < n; k++) u[k] = ((u[k] / all) * n) / (n - k)
  return u
}

/**
 * The season Excel finds, 0 for none. The line through the series is taken out, a tenth of the
 * points at each end is tapered, and the strongest frequencies of what is left are looked at:
 *   - a frequency above the average counts when the autocorrelation at its period (or at the peak
 *     next to it) is at least 0.45; only for periods from 4 and series from 11 values;
 *   - else the strongest one counts when it stands out: for periods below 6 against the second
 *     strongest (2 − 3/n times), from 6 against all of them (the 99% limit of a normal distribution).
 * A period must fit 2.5 times into the series. Excel's rule for choosing among several candidates is
 * known only in part (see `short`), so this agrees with Excel in most but not in all cases.
 */
export function detectSeason(y: ArrayLike<number>): number {
  const n = y.length
  const longest = Math.min(MAX_SEASON, n / 2.5 + 1e-9)
  if (longest < 2) return 0
  const b = slope(y)
  let mean = 0
  let size = 0
  for (let i = 0; i < n; i++) {
    mean += y[i] / n
    size += y[i] * y[i]
  }
  const x = new Float64Array(n)
  let left = 0
  for (let i = 0; i < n; i++) {
    x[i] = y[i] - mean - b * (i - (n - 1) / 2)
    left += x[i] * x[i]
  }
  if (!(left > 1e-22 * size)) return 0 // a straight line, but for rounding

  const tapered = x.slice()
  const ends = Math.floor(n * 0.1 + 1e-9)
  for (let i = 0; i < ends; i++) {
    const w = 0.5 * (1 - Math.cos((Math.PI * (2 * i + 1)) / (2 * ends)))
    tapered[i] *= w
    tapered[n - 1 - i] *= w
  }
  const power = periodogram(tapered)
  const count = power.length - 1
  let sum = 0
  for (let k = 1; k <= count; k++) sum += power[k]
  const average = sum / count
  let spread = 0
  for (let k = 1; k <= count; k++) spread += (power[k] - average) ** 2
  spread = Math.sqrt(spread / (count - 1))
  const strong: number[] = []
  let top = 1
  for (let k = 1; k <= count; k++) {
    if (power[k] > average) strong.push(k)
    if (power[k] > power[top]) top = k
  }
  strong.sort((p, q) => power[q] - power[p])
  let second = 0
  for (let k = 1; k <= count; k++) if (k !== top && power[k] > second) second = power[k]

  const topPeriod = n / top
  const topLag = Math.max(2, Math.ceil(topPeriod - 0.5)) // a half goes down
  const standsOut =
    topPeriod <= longest &&
    (topLag >= 6 ? power[top] > average + 2.5758293035489 * spread : power[top] > (2 - 3 / n) * second)

  if (n >= 11) {
    const u = autocorrelation(x)
    for (const k of strong) {
      let lag = Math.max(2, Math.round(n / k))
      for (;;) {
        const before = lag > 2 ? u[lag - 1] : -Infinity
        const after = lag < n - 2 ? u[lag + 1] : -Infinity
        if (before > u[lag] && before >= after) lag--
        else if (after > u[lag]) lag++
        else break
      }
      if (lag < 4 || lag > longest || !(u[lag] >= 0.45)) continue
      // A stronger, shorter period repeats at 4 and 5 as well: then only that one is in question.
      const short = k !== top && lag < 6 && lag !== topLag && lag % topLag === 0 && topPeriod <= longest
      if (short) break
      return lag
    }
  }
  return standsOut ? topLag : 0
}

// ---------------------------------------------------------------------------
// The model
// ---------------------------------------------------------------------------

type Parameters = readonly [alpha: number, beta: number, gamma: number]

// (Rounded like this in Excel too.)
const T = 0.333333
const T2 = 0.666667
const S = 0.166667
const S5 = 0.833333
const W = 0.0833333

/** The combinations Excel tries without a season. */
const PLAIN: Parameters[] = (
  [
    [0.9, 0.001], [0.002, 0.001], [0.1, 0.001], [0.126, 0.001], [0.25, 0.001], [0.5, 0.001], [0.75, 0.001],
    [0.1, 0.099], [0.126, 0.125], [0.25, 0.249], [0.5, 0.499], [0.75, 0.749], [0.9, 0.899],
    [0.998, 0.099], [0.998, 0.249], [0.998, 0.499], [0.998, 0.749], [0.998, 0.899],
    [S, W], [T, S], [0.5, 0.25], [T2, S], [T2, 0.5], [S5, W], [S5, 0.75]
  ] as const
).map(([a, b]) => [a, b, 0])

/** … and with one. The first of each list is what Excel reports when everything fits perfectly. */
const SEASONAL: Parameters[] = [
  [0.751, 0.001, 0.001], [0.002, 0.001, 0.125], [0.002, 0.001, 0.25], [0.002, 0.001, 0.5], [0.002, 0.001, 0.75],
  [0.1, 0.001, 0.899], [0.1, 0.099, 0.899], [0.126, 0.001, 0.001], [0.126, 0.125, 0.001], [S, W, W], [S, W, 0.75],
  [0.25, 0.001, 0.749], [0.25, 0.249, 0.749], [0.251, 0.001, 0.001], [0.251, 0.001, 0.25], [0.251, 0.25, 0.001],
  [0.251, 0.25, 0.25], [T, S, S], [T, S, 0.5], [0.5, 0.001, 0.499], [0.5, 0.25, 0.001], [0.5, 0.25, 0.25],
  [0.5, 0.499, 0.499], [0.501, 0.001, 0.001], [0.501, 0.5, 0.001], [T2, S, S], [T2, 0.5, S],
  [0.75, 0.001, 0.249], [0.75, 0.749, 0.249], [0.751, 0.75, 0.001], [S5, W, W], [S5, 0.75, W],
  [0.9, 0.001, 0.099], [0.9, 0.899, 0.099], [0.998, 0.099, 0.001], [0.998, 0.249, 0.001], [0.998, 0.499, 0.001],
  [0.998, 0.749, 0.001], [0.998, 0.899, 0.001]
]

/** Values at the end of a series that are forecast from what comes before them to judge a model. */
function heldBack(n: number, m: number): number {
  return n <= 10 ? 0 : Math.max(Math.ceil(0.2 * n), Math.min(Math.max(10, 2 * m), Math.floor(0.4 * n)))
}

interface Start {
  level: number
  trend: number
  season: Float64Array
  /** The series, made longer when it is too short to start from. */
  x: Float64Array
}

function start(y: number[], m: number): Start {
  const n = y.length
  const length = Math.max(n, 7, Math.ceil(3.5 * m))
  const x = new Float64Array(length)
  x.set(y)
  if (length > n) {
    let step = 0
    for (let k = 0; k < m; k++) step += slope(y, k, m) / m
    for (let i = n; i < length; i++) x[i] = y[i % m] + Math.floor(i / m) * step
  }
  const season = new Float64Array(m)
  if (m > 1) {
    // Distance from the average of the two seasons around each value.
    const from = Math.max(0, Math.floor(m / 2) - 1)
    const count = Math.min(length - 2 * m, 3 * m)
    const seen = new Float64Array(m)
    let sum = 0
    for (let i = 0; i < 2 * m; i++) sum += x[i]
    for (let j = 0; j < count; j++) {
      const i = from + j
      season[i % m] += x[i] - sum / (2 * m)
      seen[i % m]++
      sum += (x[j + 2 * m] ?? 0) - x[j]
    }
    for (let k = 0; k < m; k++) if (seen[k]) season[k] /= seen[k]
  }
  const trend = slope(x.map((v, i) => v - season[i % m]))
  return { level: y[0] - trend - season[0], trend, season, x }
}

/** Squared errors of one combination: step by step first, then a forecast over the held-back values. */
function judge(s: Start, m: number, [alpha, beta, gamma]: Parameters, limit: number): number {
  const { x } = s
  const h = heldBack(x.length, m)
  const known = x.length - h
  const season = s.season.slice()
  let { level, trend } = s
  let sum = 0
  for (let i = 0, k = 0; i < known; i++) {
    const e = x[i] - level - trend - season[k]
    sum += e * e
    if (sum > limit) return Infinity
    level += trend + alpha * e
    trend += beta * e
    season[k] += gamma * e
    if (++k === m) k = 0
  }
  for (let j = 0; j < h; j++) {
    const e = x[known + j] - (level + (j + 1) * trend + season[(known + j) % m])
    sum += e * e
  }
  return sum
}

export interface EtsFit {
  /** As FORECAST.ETS.STAT reports them. */
  alpha: number
  beta: number
  gamma: number
  /** One-step-ahead errors, one for each value. */
  errors: Float64Array
  /** The errors the statistics are about are the last ones, from here. */
  statFrom: number
  /** Forecast `h` whole steps after the last value. */
  forecast(h: number): number
}

/** Fit the series with a season of `m` values (1 = none). */
export function fitEts(y: number[], m: number): EtsFit {
  const n = y.length
  const s = start(y, m)
  const list = m > 1 ? SEASONAL : PLAIN
  let size = 0
  for (const v of s.x) size += v * v
  let best = list[0]
  let least = judge(s, m, best, Infinity)
  if (least > 1e-22 * size) {
    for (const p of list) {
      const sum = judge(s, m, p, least)
      if (sum < least) {
        least = sum
        best = p
      }
    }
  }
  const [alpha, beta, gamma] = best

  const season = s.season.slice()
  let { level, trend } = s
  const errors = new Float64Array(n)
  const trends = new Float64Array(n + 1)
  trends[0] = trend
  for (let i = 0; i < n; i++) {
    const k = i % m
    const e = y[i] - level - trend - season[k]
    errors[i] = e
    level += trend + alpha * e
    trend += beta * e
    season[k] += gamma * e
    trends[i + 1] = trend
  }

  // A trend that wanders around zero is not carried on: the last value and the first trend are.
  const late = trends.subarray(n <= 10 ? 2 : Math.floor(n / 2) + 2)
  const width = n <= 10 ? n : Math.floor(n / 2)
  const count = late.length
  let mean = 0
  for (const v of late) mean += v / count
  let variance = 0
  for (const v of late) variance += (v - mean) ** 2 / count
  const factor = width === count ? (count * (count - 1)) / (count * (count - 1) + 1) : (width / count) ** 2
  const wanders = mean * mean < factor * variance
  const at = (h: number): number => season[(n + h - 1) % m]
  return {
    alpha,
    beta: wanders ? 0.001 : beta,
    gamma: m > 1 ? gamma : Number.EPSILON,
    errors,
    statFrom: n - (heldBack(n, m) || n),
    forecast: wanders
      ? (h) => y[n - 1] + h * s.trend + at(h) - at(0)
      : (h) => level + h * trend + at(h)
  }
}

/** Half the width of the interval `h` steps ahead, in units of the normal distribution's quantile. */
export function etsDeviation(fit: EtsFit, m: number, h: number): number {
  let sum = 0
  for (const e of fit.errors) sum += e * e
  let v = 1
  for (let j = 1; j < h; j++) v += (fit.alpha + j * fit.beta + (m > 1 && j % m === 0 ? fit.gamma : 0)) ** 2
  return Math.sqrt((sum / fit.errors.length) * v)
}

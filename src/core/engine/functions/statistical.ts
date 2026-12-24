/** Statistical functions. */
import type { Ctx } from '../evaluator'
import { define, alias } from './registry'
import {
  ERR,
  isErr,
  Matrix,
  RefValue,
  arrayNumbers,
  bool,
  boolOr,
  check,
  collectNumbers,
  compileCriteria,
  criteriaMemoKey,
  devsq,
  flatten,
  ksum,
  mean,
  memoGrids,
  num,
  numOr,
  pairedNumbers,
  resizedGrid,
  scanCriteria,
  toGrid,
  variance,
  type Grid,
  type Predicate,
  type Scalar,
  type Value
} from './helpers'
import * as S from './stats'
import { parseNumber } from '../values'
import {
  betaI,
  chi2Cdf,
  combin,
  fCdf,
  gamma,
  gammaln,
  gammaP,
  invert,
  lnComb,
  normCdf,
  normInv,
  normPdf,
  tCdf,
  tPdf
} from './special'

const C = 'Statistical'

// ---------------------------------------------------------------------------
// helpers
// ---------------------------------------------------------------------------

function ifsPairs(args: Value[], start: number, ctx: Ctx): [Grid, Predicate][] {
  if ((args.length - start) % 2 !== 0 || args.length - start < 2) throw ERR.VALUE
  const pairs: [Grid, Predicate][] = []
  for (let i = start; i < args.length; i += 2) pairs.push([toGrid(args[i], ctx), compileCriteria(args[i + 1] as Scalar)])
  return pairs
}

/** Memo key for a criteria function: name + every criteria value. */
function critKey(name: string, args: Value[], start: number): string {
  const crits: Scalar[] = []
  for (let i = start; i < args.length; i += 2) crits.push(args[i] as Scalar)
  return criteriaMemoKey(name, crits)
}

/** Count of positions matching every pair (COUNTIF / COUNTIFS), memoised per criteria. */
function countWhere(pairs: [Grid, Predicate][], key: string, ctx: Ctx): number {
  return memoGrids(
    ctx,
    pairs.map((p) => p[0]),
    key,
    () => {
      let n = 0
      const blanks = scanCriteria(pairs, () => n++, ctx)
      return n + blanks
    }
  )
}

/**
 * Aggregate (`agg`) of the numbers in `target` where every criteria pair matches (AVERAGEIF,
 * MAXIFS, ...), memoised per criteria until any of the ranges changes.
 */
function aggWhere(target: Value, pairs: [Grid, Predicate][], key: string, ctx: Ctx, strict: boolean, agg: (xs: number[]) => number): number {
  const tg = strict ? toGrid(target, ctx) : resizedGrid(target, pairs[0][0], ctx)
  return memoGrids(ctx, [...pairs.map((p) => p[0]), tg], key, () => {
    if (strict && (tg.rows !== pairs[0][0].rows || tg.cols !== pairs[0][0].cols)) throw ERR.VALUE
    const xs: number[] = []
    scanCriteria(
      pairs,
      (r, c) => {
        const v = tg.get(r, c)
        if (typeof v === 'number') xs.push(v)
        else if (isErr(v)) throw v
      },
      ctx
    )
    return agg(xs)
  })
}

function countA(args: Value[], ctx: Ctx): number {
  let n = 0
  for (const a of args) ctx.forEach(a, (v, fromRef) => (v !== null || !fromRef ? n++ : 0))
  return n
}

function fail(): never {
  throw ERR.NUM
}

function pos(x: number): number {
  if (!(x > 0)) throw ERR.NUM
  return x
}

function prob(p: number, open = true): number {
  if (open ? p <= 0 || p >= 1 : p < 0 || p > 1) throw ERR.NUM
  return p
}

const dot = (a: number[], b: number[]): number => ksum(a.map((v, i) => v * b[i]))

/**
 * Least squares fit. xs: n rows of k predictors. Returns coefficients [b0(const), b1..bk] and stats.
 * By orthogonal columns (largest first), so a predictor that depends on others is found and left out: its coefficient
 * and error are 0, as in Excel.
 */
function regress(ys: number[], xs: number[][], withConst: boolean) {
  const n = ys.length
  const k = xs[0]?.length ?? 0
  const column = (j: number) => xs.map((r) => r[j])
  const centre = Array.from({ length: k }, (_, j) => (withConst ? mean(column(j)) : 0))
  const ymean = withConst ? mean(ys) : 0
  const y = ys.map((v) => v - ymean)
  const cols = centre.map((m, j) => column(j).map((v) => v - m))
  const size = cols.map((c) => Math.sqrt(dot(c, c)))
  const scale = Array.from({ length: k }, (_, j) => Math.sqrt(dot(column(j), column(j))))
  const q: number[][] = []
  const used: number[] = []
  /** How much of each unit vector is in the columns: cols[used[i]] = sum over h of r[h][i] * q[h] */
  const r: number[][] = Array.from({ length: k }, () => new Array<number>(k).fill(0))
  const rest = new Set(cols.keys())
  const parts = cols.map(() => new Array<number>(k).fill(0))
  while (rest.size) {
    let best = -1
    let norm = 0
    for (const j of rest) {
      const len = Math.sqrt(dot(cols[j], cols[j]))
      if (len > norm && len > 1e-11 * size[j] && len > 1e-14 * scale[j]) [best, norm] = [j, len]
    }
    if (best < 0 || used.length === n) break
    rest.delete(best)
    const h = used.length
    used.push(best)
    const unit = cols[best].map((v) => v / norm)
    q.push(unit)
    for (let i = 0; i < h; i++) r[i][h] = parts[best][i]
    r[h][h] = norm
    // twice, against rounding
    for (const j of rest)
      for (let pass = 0; pass < 2; pass++) {
        const d = dot(unit, cols[j])
        parts[j][h] += d
        cols[j] = cols[j].map((v, i) => v - d * unit[i])
      }
  }
  const m = used.length
  // back substitution: r * beta = q' * y, and the inverse of r for the errors
  const solve = (rhs: number[]): number[] => {
    const out = new Array<number>(m).fill(0)
    for (let i = m - 1; i >= 0; i--) {
      let v = rhs[i]
      for (let j = i + 1; j < m; j++) v -= r[i][j] * out[j]
      out[i] = v / r[i][i]
    }
    return out
  }
  const slopes = new Array<number>(k).fill(0)
  solve(q.map((u) => dot(u, y))).forEach((v, i) => (slopes[used[i]] = v))
  const inverse = used.map((_, c) => solve(used.map((__, i) => (i === c ? 1 : 0))))
  const spread = new Array<number>(k).fill(0)
  used.forEach((j, i) => (spread[j] = ksum(inverse.map((c) => c[i] ** 2))))
  const xbar = used.map((j) => centre[j])
  const beta = withConst ? [ymean - dot(slopes, centre), ...slopes] : slopes
  const sstotal = dot(y, y)
  const resid = y.map((v, t) => v - ksum(slopes.map((b, j) => b * (xs[t][j] - centre[j]))))
  let ssresid = dot(resid, resid)
  if (ssresid < 1e-30 * sstotal) ssresid = 0
  const ssreg = sstotal - ssresid
  const df = n - m - (withConst ? 1 : 0)
  const s2 = df > 0 ? ssresid / df : 0
  const r2 = sstotal === 0 ? 1 : ssreg / sstotal
  const sey = Math.sqrt(s2)
  const se = spread.map((v) => Math.sqrt(v * s2))
  if (withConst) se.unshift(Math.sqrt(s2 * (1 / n + ksum(inverse.map((c) => dot(c, xbar) ** 2)))))
  const F = s2 > 0 && m > 0 ? ssreg / m / s2 : NaN
  return { beta, se, r2, sey, F, df, ssreg, ssresid, withConst, k }
}

/** Numbers of a range or array of regression data; anything else in it is #VALUE!. */
function regressionNumbers(m: Matrix): number[] {
  return m.data.map((v) => {
    if (isErr(v)) throw v
    if (typeof v !== 'number') throw ERR.VALUE
    return v
  })
}

/** Parse known_y / known_x into regression inputs. */
function regressionData(ky: Value | undefined, kx: Value | undefined, ctx: Ctx): { ys: number[]; xs: number[][]; ky: Matrix } {
  if (isErr(ky)) throw ky
  if (isErr(kx)) throw kx
  if (ky === undefined) throw ERR.VALUE
  const my = ctx.matrix(ky)
  const n = my.data.length
  if (kx === undefined) return { ys: regressionNumbers(my), xs: my.data.map((_, i) => [i + 1]), ky: my }
  const mx = ctx.matrix(kx)
  const cells = (): number[] => regressionNumbers(mx)
  let xs: () => number[][]
  if (mx.rows === my.rows && mx.cols === my.cols) xs = () => cells().map((v) => [v])
  else if (my.cols === 1 && mx.rows === n)
    xs = () => {
      const nums = cells()
      return Array.from({ length: n }, (_, i) => nums.slice(i * mx.cols, (i + 1) * mx.cols))
    }
  else if (my.rows === 1 && mx.cols === n)
    xs = () => {
      const nums = cells()
      return Array.from({ length: n }, (_, j) => Array.from({ length: mx.rows }, (_x, i) => nums[i * mx.cols + j]))
    }
  else throw ERR.REF
  return { ys: regressionNumbers(my), xs: xs(), ky: my }
}

/** The first value of an argument that says yes or no; not supplied it is `def`. */
function flag(v: Value | undefined, def: boolean, ctx: Ctx): boolean {
  if (v === undefined) return def
  const first = flatten(v, ctx)[0]
  if (isErr(first)) throw first
  return bool(first)
}

/** Values of TREND and GROWTH at the new x's, before `out`. */
function predict(d: ReturnType<typeof regressionData>, reg: ReturnType<typeof regress>, nx: Value | undefined, ctx: Ctx, out: (y: number) => number): Matrix {
  const at = (x: number[]) => out((reg.withConst ? reg.beta[0] : 0) + ksum(x.map((v, j) => v * reg.beta[j + (reg.withConst ? 1 : 0)])))
  const { k } = reg
  const down = d.ky.cols === 1
  if (isErr(nx)) throw nx
  if (nx === undefined) {
    const preds = d.xs.map(at)
    return new Matrix(d.ky.rows, d.ky.cols, preds)
  }
  const m = ctx.matrix(nx)
  if (k === 1) return new Matrix(m.rows, m.cols, regressionNumbers(m).map((v) => at([v])))
  if ((down ? m.cols : m.rows) !== k) throw ERR.REF
  const nums = regressionNumbers(m)
  if (down) return Matrix.col(Array.from({ length: m.rows }, (_, i) => at(nums.slice(i * k, (i + 1) * k))))
  return Matrix.row(Array.from({ length: m.cols }, (_, j) => at(Array.from({ length: k }, (_x, i) => nums[i * m.cols + j]))))
}

function linestResult(reg: ReturnType<typeof regress>, stats: boolean): Matrix {
  const { beta, se, withConst, k } = reg
  const row1: Scalar[] = withConst ? [...beta.slice(1).reverse(), beta[0]] : [...beta.slice().reverse(), 0]
  if (!stats) return Matrix.row(row1)
  const pad = (vals: Scalar[]) => [...vals, ...Array(k + 1 - vals.length).fill(ERR.NA)]
  return Matrix.fromRows([
    row1,
    withConst ? [...se.slice(1).reverse(), se[0]] : [...se.slice().reverse(), ERR.NA],
    pad([reg.r2, reg.sey]),
    pad([isFinite(reg.F) ? reg.F : ERR.NUM, reg.df]),
    pad([reg.ssreg, reg.ssresid])
  ])
}

/**
 * Numbers of one argument of a test (T.TEST, FREQUENCY, MODE, ...): nothing (or a blank cell) is #VALUE!, and texts and
 * logicals do not count, even typed into the formula.
 */
function listNumbers(v: Value | undefined, ctx: Ctx): number[] {
  if (v === undefined) throw ERR.VALUE
  const all = flatten(v, ctx)
  if (all.length === 1 && (all[0] ?? null) === null) throw ERR.VALUE
  const out: number[] = []
  for (const x of all) {
    if (isErr(x)) throw x
    if (typeof x === 'number') out.push(x)
  }
  return out
}

function orderArg(v: Scalar | undefined): number {
  if (typeof v === 'string') throw ERR.VALUE
  return numOr(v, 0)
}

function rankOf(x: number, ref: Value, order: number, avg: boolean, ctx: Ctx): number {
  const xs = arrayNumbers(ref, ctx)
  let better = 0
  let equal = 0
  for (const v of xs) {
    if (v === x) equal++
    else if (order === 0 ? v > x : v < x) better++
  }
  if (!equal) throw ERR.NA
  return avg ? better + (equal + 1) / 2 : better + 1
}

function percentRank(data: number[], x: number, sig: number, exc: boolean): number {
  const s = Array.from(S.sortedCopy(data))
  const n = s.length
  if (!n) throw ERR.NA
  if (sig < 1) throw ERR.NUM
  if (x < s[0] || x > s[n - 1]) throw ERR.NA
  let rank: number
  let i = 0
  while (i < n && s[i] < x) i++
  if (s[i] === x) rank = i
  else {
    const lo = s[i - 1]
    const hi = s[i]
    rank = i - 1 + (x - lo) / (hi - lo)
  }
  const r = n === 1 ? 1 : exc ? (rank + 1) / (n + 1) : rank / (n - 1)
  const f = Math.pow(10, sig)
  if (!isFinite(f)) throw ERR.DIV0
  return Math.floor(r * f + 1e-9) / f
}

function binomPmf(k: number, n: number, p: number): number {
  if (k < 0 || k > n) return 0
  if (p === 0) return k === 0 ? 1 : 0
  if (p === 1) return k === n ? 1 : 0
  return Math.exp(lnComb(n, k) + k * Math.log(p) + (n - k) * Math.log(1 - p))
}

function binomCdf(k: number, n: number, p: number): number {
  let s = 0
  for (let i = 0; i <= k; i++) s += binomPmf(i, n, p)
  return Math.min(1, s)
}

function hypgeomPmf(k: number, n: number, K: number, N: number): number {
  if (k > n || k > K || n - k > N - K) return 0
  return Math.exp(lnComb(K, k) + lnComb(N - K, n - k) - lnComb(N, n))
}

function tTest(x: Value, y: Value, tails: number, type: number, ctx: Ctx): number {
  const [a, b] = type === 1 ? pairedNumbers(x, y, ctx) : [listNumbers(x, ctx), listNumbers(y, ctx)]
  if (tails !== 1 && tails !== 2) throw ERR.NUM
  let t: number
  let df: number
  if (type === 1) {
    const d = a.map((x, i) => x - b[i])
    const n = d.length
    if (n < 2) throw ERR.DIV0
    t = mean(d) / Math.sqrt(variance(d, true) / n)
    df = n - 1
  } else if (type === 2) {
    const n1 = a.length
    const n2 = b.length
    if (n1 < 2 || n2 < 2) throw ERR.DIV0
    const sp = ((n1 - 1) * variance(a, true) + (n2 - 1) * variance(b, true)) / (n1 + n2 - 2)
    t = (mean(a) - mean(b)) / Math.sqrt(sp * (1 / n1 + 1 / n2))
    df = n1 + n2 - 2
  } else if (type === 3) {
    const n1 = a.length
    const n2 = b.length
    if (n1 < 2 || n2 < 2) throw ERR.DIV0
    const v1 = variance(a, true) / n1
    const v2 = variance(b, true) / n2
    t = (mean(a) - mean(b)) / Math.sqrt(v1 + v2)
    df = (v1 + v2) ** 2 / (v1 ** 2 / (n1 - 1) + v2 ** 2 / (n2 - 1))
  } else throw ERR.NUM
  if (isNaN(t)) throw ERR.DIV0
  const p = 1 - tCdf(Math.abs(t), df)
  return tails === 2 ? 2 * p : p
}

function gammaCdf(x: number, a: number, b: number): number {
  return gammaP(a, x / b)
}

function gammaPdf(x: number, a: number, b: number): number {
  if (x < 0) return 0
  if (x === 0) return a === 1 ? 1 / b : a < 1 ? Infinity : 0
  return Math.exp((a - 1) * Math.log(x) - x / b - gammaln(a) - a * Math.log(b))
}

function betaPdf(x: number, a: number, b: number): number {
  return Math.exp((a - 1) * Math.log(x) + (b - 1) * Math.log(1 - x) - (gammaln(a) + gammaln(b) - gammaln(a + b)))
}

function nums(args: Value[], ctx: Ctx, aMode = false): number[] {
  return collectNumbers(args, ctx, { aMode })
}

// ---------------------------------------------------------------------------
// definitions
// ---------------------------------------------------------------------------

define(C, [
  {
    name: 'COUNT',
    sig: 'COUNT(value1, [value2], ...)',
    desc: 'Counts the number of cells in a range that contain numbers.',
    kinds: 'a',
    fn: (args, ctx) => {
      let n = 0
      for (const a of args) {
        // an argument left empty counts as 0
        if (a === null) n++
        ctx.forEach(a, (v, fromRef) => {
          if (typeof v === 'number') n++
          else if (!fromRef) {
            if (typeof v === 'boolean') n++
            else if (typeof v === 'string' && parseNumber(v) !== null) n++
          }
        })
      }
      return n
    }
  },
  {
    name: 'COUNTA',
    sig: 'COUNTA(value1, [value2], ...)',
    desc: 'Counts the number of cells in a range that are not empty.',
    kinds: 'a',
    fn: (args, ctx) => countA(args, ctx)
  },
  {
    name: 'COUNTBLANK',
    sig: 'COUNTBLANK(range)',
    desc: 'Counts the number of empty cells in a specified range of cells.',
    kinds: 'a',
    fn: ([r], ctx) => {
      const g = toGrid(r, ctx)
      let blank = (g.rows * g.cols) - g.scanRows * g.scanCols
      for (let i = 0; i < g.scanRows; i++) for (let j = 0; j < g.scanCols; j++) {
        const v = g.get(i, j)
        if (v === null || v === '') blank++
      }
      return blank
    }
  },
  {
    name: 'COUNTIF',
    sig: 'COUNTIF(range, criteria)',
    desc: 'Counts the number of cells within a range that meet the given condition.',
    kinds: 'ae',
    fn: ([r, crit], ctx) => countWhere([[toGrid(r, ctx), compileCriteria(crit)]], criteriaMemoKey('COUNTIF', [crit]), ctx)
  },
  {
    name: 'COUNTIFS',
    sig: 'COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], ...)',
    desc: 'Counts the number of cells specified by a given set of conditions or criteria.',
    kinds: '(ae)',
    fn: (args, ctx) => countWhere(ifsPairs(args, 0, ctx), critKey('COUNTIFS', args, 1), ctx)
  },
  {
    name: 'AVERAGE',
    sig: 'AVERAGE(number1, [number2], ...)',
    desc: 'Returns the average (arithmetic mean) of its arguments.',
    kinds: 'a',
    fn: (args, ctx) => S.average(nums(args, ctx))
  },
  {
    name: 'AVERAGEA',
    sig: 'AVERAGEA(value1, [value2], ...)',
    desc: 'Returns the average of its arguments, evaluating text and FALSE in arguments as 0; TRUE evaluates as 1.',
    kinds: 'a',
    fn: (args, ctx) => S.average(nums(args, ctx, true))
  },
  {
    name: 'AVERAGEIF',
    sig: 'AVERAGEIF(range, criteria, [average_range])',
    desc: 'Finds the average (arithmetic mean) for the cells specified by a given condition or criteria.',
    kinds: 'aea',
    fn: ([r, crit, avg], ctx) => aggWhere(avg ?? r, [[toGrid(r, ctx), compileCriteria(crit)]], criteriaMemoKey('AVERAGEIF', [crit]), ctx, false, S.average)
  },
  {
    name: 'AVERAGEIFS',
    sig: 'AVERAGEIFS(average_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)',
    desc: 'Finds the average (arithmetic mean) for the cells specified by a given set of conditions or criteria.',
    kinds: 'a(ae)',
    fn: (args, ctx) => aggWhere(args[0], ifsPairs(args, 1, ctx), critKey('AVERAGEIFS', args, 2), ctx, true, S.average)
  },
  {
    name: 'MAX',
    sig: 'MAX(number1, [number2], ...)',
    desc: 'Returns the largest value in a set of values. Ignores logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => S.maxOf(nums(args, ctx))
  },
  {
    name: 'MIN',
    sig: 'MIN(number1, [number2], ...)',
    desc: 'Returns the smallest number in a set of values. Ignores logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => S.minOf(nums(args, ctx))
  },
  {
    name: 'MAXA',
    sig: 'MAXA(value1, [value2], ...)',
    desc: 'Returns the largest value in a set of values. Does not ignore logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => S.maxOf(nums(args, ctx, true))
  },
  {
    name: 'MINA',
    sig: 'MINA(value1, [value2], ...)',
    desc: 'Returns the smallest value in a set of values. Does not ignore logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => S.minOf(nums(args, ctx, true))
  },
  {
    name: 'MAXIFS',
    sig: 'MAXIFS(max_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)',
    desc: 'Returns the maximum value among cells specified by a given set of conditions or criteria.',
    kinds: 'a(ae)',
    fn: (args, ctx) => aggWhere(args[0], ifsPairs(args, 1, ctx), critKey('MAXIFS', args, 2), ctx, true, S.maxOf)
  },
  {
    name: 'MINIFS',
    sig: 'MINIFS(min_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)',
    desc: 'Returns the minimum value among cells specified by a given set of conditions or criteria.',
    kinds: 'a(ae)',
    fn: (args, ctx) => aggWhere(args[0], ifsPairs(args, 1, ctx), critKey('MINIFS', args, 2), ctx, true, S.minOf)
  },
  {
    name: 'MEDIAN',
    sig: 'MEDIAN(number1, [number2], ...)',
    desc: 'Returns the median, or the number in the middle of the set of given numbers.',
    kinds: 'a',
    fn: (args, ctx) => S.median(nums(args, ctx))
  },
  {
    name: 'MODE.SNGL',
    sig: 'MODE.SNGL(number1, [number2], ...)',
    desc: 'Returns the most frequently occurring, or repetitive, value in an array or range of data.',
    kinds: 'b',
    fn: (args, ctx) => S.modeSngl(args.flatMap((a: Value) => listNumbers(a, ctx)))
  },
  {
    name: 'MODE.MULT',
    sig: 'MODE.MULT(number1, [number2], ...)',
    desc: 'Returns a vertical array of the most frequently occurring, or repetitive, values in an array or range of data.',
    kinds: 'b',
    fn: (args, ctx) => Matrix.col(S.modeMult(args.flatMap((a: Value) => listNumbers(a, ctx))))
  },
  {
    name: 'STDEV.S',
    sig: 'STDEV.S(number1, [number2], ...)',
    desc: 'Estimates standard deviation based on a sample (ignores logical values and text in the sample).',
    kinds: 'a',
    fn: (args, ctx) => S.stdev(nums(args, ctx), true)
  },
  {
    name: 'STDEV.P',
    sig: 'STDEV.P(number1, [number2], ...)',
    desc: 'Calculates standard deviation based on the entire population given as arguments (ignores logical values and text).',
    kinds: 'a',
    fn: (args, ctx) => S.stdev(nums(args, ctx), false)
  },
  {
    name: 'STDEVA',
    sig: 'STDEVA(value1, [value2], ...)',
    desc: 'Estimates standard deviation based on a sample, including logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => S.stdev(nums(args, ctx, true), true)
  },
  {
    name: 'STDEVPA',
    sig: 'STDEVPA(value1, [value2], ...)',
    desc: 'Calculates standard deviation based on an entire population, including logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => S.stdev(nums(args, ctx, true), false)
  },
  {
    name: 'VAR.S',
    sig: 'VAR.S(number1, [number2], ...)',
    desc: 'Estimates variance based on a sample (ignores logical values and text in the sample).',
    kinds: 'a',
    fn: (args, ctx) => variance(nums(args, ctx), true)
  },
  {
    name: 'VAR.P',
    sig: 'VAR.P(number1, [number2], ...)',
    desc: 'Calculates variance based on the entire population (ignores logical values and text in the population).',
    kinds: 'a',
    fn: (args, ctx) => variance(nums(args, ctx), false)
  },
  {
    name: 'VARA',
    sig: 'VARA(value1, [value2], ...)',
    desc: 'Estimates variance based on a sample, including logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => variance(nums(args, ctx, true), true)
  },
  {
    name: 'VARPA',
    sig: 'VARPA(value1, [value2], ...)',
    desc: 'Calculates variance based on the entire population, including logical values and text.',
    kinds: 'a',
    fn: (args, ctx) => variance(nums(args, ctx, true), false)
  },
  {
    name: 'LARGE',
    sig: 'LARGE(array, k)',
    desc: 'Returns the k-th largest value in a data set. For example, the fifth largest number.',
    kinds: 'av',
    fn: ([a, k], ctx) => S.large(arrayNumbers(a, ctx), num(k))
  },
  {
    name: 'SMALL',
    sig: 'SMALL(array, k)',
    desc: 'Returns the k-th smallest value in a data set. For example, the fifth smallest number.',
    kinds: 'av',
    fn: ([a, k], ctx) => S.small(arrayNumbers(a, ctx), num(k))
  },
  {
    name: 'RANK.EQ',
    sig: 'RANK.EQ(number, ref, [order])',
    desc: 'Returns the rank of a number in a list of numbers; if more than one value has the same rank, the top rank of that set of values is returned.',
    kinds: 'vav',
    fn: ([x, ref, o], ctx) => rankOf(num(x), ref, orderArg(o), false, ctx)
  },
  {
    name: 'RANK.AVG',
    sig: 'RANK.AVG(number, ref, [order])',
    desc: 'Returns the rank of a number in a list of numbers; if more than one value has the same rank, the average rank is returned.',
    kinds: 'vav',
    fn: ([x, ref, o], ctx) => rankOf(num(x), ref, orderArg(o), true, ctx)
  },
  {
    name: 'PERCENTILE.INC',
    sig: 'PERCENTILE.INC(array, k)',
    desc: 'Returns the k-th percentile of values in a range, where k is in the range 0..1, inclusive.',
    kinds: 'av',
    fn: ([a, k], ctx) => S.percentileInc(arrayNumbers(a, ctx), num(k))
  },
  {
    name: 'PERCENTILE.EXC',
    sig: 'PERCENTILE.EXC(array, k)',
    desc: 'Returns the k-th percentile of values in a range, where k is in the range 0..1, exclusive.',
    kinds: 'av',
    fn: ([a, k], ctx) => S.percentileExc(arrayNumbers(a, ctx), num(k))
  },
  {
    name: 'QUARTILE.INC',
    sig: 'QUARTILE.INC(array, quart)',
    desc: 'Returns the quartile of a data set, based on percentile values from 0..1, inclusive.',
    kinds: 'av',
    fn: ([a, q], ctx) => S.quartileInc(arrayNumbers(a, ctx), num(q))
  },
  {
    name: 'QUARTILE.EXC',
    sig: 'QUARTILE.EXC(array, quart)',
    desc: 'Returns the quartile of a data set, based on percentile values from 0..1, exclusive.',
    kinds: 'av',
    fn: ([a, q], ctx) => S.quartileExc(arrayNumbers(a, ctx), num(q))
  },
  {
    name: 'PERCENTRANK.INC',
    sig: 'PERCENTRANK.INC(array, x, [significance])',
    desc: 'Returns the rank of a value in a data set as a percentage (0..1, inclusive) of the data set.',
    kinds: 'avo',
    fn: ([a, x, s], ctx) => percentRank(arrayNumbers(a, ctx), num(x), Math.trunc(numOr(s, 3)), false)
  },
  {
    name: 'PERCENTRANK.EXC',
    sig: 'PERCENTRANK.EXC(array, x, [significance])',
    desc: 'Returns the rank of a value in a data set as a percentage (0..1, exclusive) of the data set.',
    kinds: 'avo',
    fn: ([a, x, s], ctx) => percentRank(arrayNumbers(a, ctx), num(x), Math.trunc(numOr(s, 3)), true)
  },
  {
    name: 'CORREL',
    sig: 'CORREL(array1, array2)',
    desc: 'Returns the correlation coefficient between two data sets.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const [x, y] = pairedNumbers(a, b, ctx)
      if (x.length < 2) throw ERR.DIV0
      const mx = mean(x)
      const my = mean(y)
      let sxy = 0
      let sxx = 0
      let syy = 0
      for (let i = 0; i < x.length; i++) {
        sxy += (x[i] - mx) * (y[i] - my)
        sxx += (x[i] - mx) ** 2
        syy += (y[i] - my) ** 2
      }
      if (sxx === 0 || syy === 0) throw ERR.DIV0
      return sxy / Math.sqrt(sxx * syy)
    }
  },
  {
    name: 'COVARIANCE.P',
    sig: 'COVARIANCE.P(array1, array2)',
    desc: 'Returns population covariance, the average of the products of deviations for each data point pair in two data sets.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const [x, y] = pairedNumbers(a, b, ctx)
      if (!x.length) throw ERR.DIV0
      const mx = mean(x)
      const my = mean(y)
      return ksum(x.map((v, i) => (v - mx) * (y[i] - my))) / x.length
    }
  },
  {
    name: 'COVARIANCE.S',
    sig: 'COVARIANCE.S(array1, array2)',
    desc: 'Returns the sample covariance, the average of the products of deviations for each data point pair in two data sets.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const [x, y] = pairedNumbers(a, b, ctx)
      if (x.length < 2) throw ERR.DIV0
      const mx = mean(x)
      const my = mean(y)
      return ksum(x.map((v, i) => (v - mx) * (y[i] - my))) / (x.length - 1)
    }
  },
  {
    name: 'SLOPE',
    sig: "SLOPE(known_y's, known_x's)",
    desc: 'Returns the slope of the linear regression line through the given data points.',
    kinds: 'a',
    fn: ([ky, kx], ctx) => {
      const [y, x] = pairedNumbers(ky, kx, ctx)
      const mx = mean(x)
      const my = mean(y)
      const sxx = ksum(x.map((v) => (v - mx) ** 2))
      if (sxx === 0) throw ERR.DIV0
      return ksum(x.map((v, i) => (v - mx) * (y[i] - my))) / sxx
    }
  },
  {
    name: 'INTERCEPT',
    sig: "INTERCEPT(known_y's, known_x's)",
    desc: 'Calculates the point at which a line will intersect the y-axis by using a best-fit regression line plotted through the known x-values and y-values.',
    kinds: 'a',
    fn: ([ky, kx], ctx) => {
      const [y, x] = pairedNumbers(ky, kx, ctx)
      const mx = mean(x)
      const my = mean(y)
      const sxx = ksum(x.map((v) => (v - mx) ** 2))
      if (sxx === 0) throw ERR.DIV0
      const b = ksum(x.map((v, i) => (v - mx) * (y[i] - my))) / sxx
      return my - b * mx
    }
  },
  {
    name: 'RSQ',
    sig: "RSQ(known_y's, known_x's)",
    desc: "Returns the square of the Pearson product moment correlation coefficient through the given data points.",
    kinds: 'a',
    fn: ([ky, kx], ctx) => {
      const [y, x] = pairedNumbers(ky, kx, ctx)
      const mx = mean(x)
      const my = mean(y)
      let sxy = 0
      let sxx = 0
      let syy = 0
      for (let i = 0; i < x.length; i++) {
        sxy += (x[i] - mx) * (y[i] - my)
        sxx += (x[i] - mx) ** 2
        syy += (y[i] - my) ** 2
      }
      if (sxx === 0 || syy === 0) throw ERR.DIV0
      return (sxy * sxy) / (sxx * syy)
    }
  },
  {
    name: 'STEYX',
    sig: "STEYX(known_y's, known_x's)",
    desc: 'Returns the standard error of the predicted y-value for each x in a regression.',
    kinds: 'a',
    fn: ([ky, kx], ctx) => {
      const [y, x] = pairedNumbers(ky, kx, ctx)
      const n = x.length
      if (n < 3) throw ERR.DIV0
      const mx = mean(x)
      const my = mean(y)
      let sxy = 0
      let sxx = 0
      let syy = 0
      for (let i = 0; i < n; i++) {
        sxy += (x[i] - mx) * (y[i] - my)
        sxx += (x[i] - mx) ** 2
        syy += (y[i] - my) ** 2
      }
      if (sxx === 0) throw ERR.DIV0
      return Math.sqrt((syy - (sxy * sxy) / sxx) / (n - 2))
    }
  },
  {
    name: 'FORECAST.LINEAR',
    sig: "FORECAST.LINEAR(x, known_y's, known_x's)",
    desc: 'Calculates, or predicts, a future value along a linear trend by using existing values.',
    kinds: 'vaa',
    fn: ([xv, ky, kx], ctx) => {
      const x0 = num(xv)
      const [y, x] = pairedNumbers(ky, kx, ctx)
      const mx = mean(x)
      const my = mean(y)
      const sxx = ksum(x.map((v) => (v - mx) ** 2))
      if (sxx === 0) throw ERR.DIV0
      const b = ksum(x.map((v, i) => (v - mx) * (y[i] - my))) / sxx
      return my - b * mx + b * x0
    }
  },
  {
    name: 'TREND',
    sig: "TREND(known_y's, [known_x's], [new_x's], [const])",
    desc: 'Returns numbers in a linear trend matching known data points, using the least squares method.',
    kinds: 'b',
    fn: ([ky, kx, nx, cst], ctx) => {
      const d = regressionData(ky, kx, ctx)
      return predict(d, regress(d.ys, d.xs, flag(cst, true, ctx)), nx, ctx, (y) => y)
    }
  },
  {
    name: 'GROWTH',
    sig: "GROWTH(known_y's, [known_x's], [new_x's], [const])",
    desc: 'Returns numbers in an exponential growth trend matching known data points.',
    kinds: 'b',
    fn: ([ky, kx, nx, cst], ctx) => {
      const d = regressionData(ky, kx, ctx)
      if (d.ys.some((v) => v <= 0)) throw ERR.NUM
      return predict(d, regress(d.ys.map(Math.log), d.xs, flag(cst, true, ctx)), nx, ctx, Math.exp)
    }
  },
  {
    name: 'LINEST',
    sig: "LINEST(known_y's, [known_x's], [const], [stats])",
    desc: 'Returns statistics that describe a linear trend matching known data points, by fitting a straight line using the least squares method.',
    kinds: 'b',
    fn: ([ky, kx, cst, st], ctx) => {
      const d = regressionData(ky, kx, ctx)
      return linestResult(regress(d.ys, d.xs, flag(cst, true, ctx)), flag(st, false, ctx))
    }
  },
  {
    name: 'LOGEST',
    sig: "LOGEST(known_y's, [known_x's], [const], [stats])",
    desc: 'Returns statistics that describe an exponential curve matching known data points.',
    kinds: 'b',
    fn: ([ky, kx, cst, st], ctx) => {
      const d = regressionData(ky, kx, ctx)
      if (d.ys.some((v) => v <= 0)) throw ERR.NUM
      const reg = regress(d.ys.map(Math.log), d.xs, flag(cst, true, ctx))
      const m = linestResult(reg, flag(st, false, ctx))
      // first row: exp of coefficients
      return new Matrix(m.rows, m.cols, m.data.map((v, i) => (i < m.cols ? Math.exp(v as number) : v)))
    }
  },
  {
    name: 'AVEDEV',
    sig: 'AVEDEV(number1, [number2], ...)',
    desc: 'Returns the average of the absolute deviations of data points from their mean.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      if (!xs.length) throw ERR.NUM
      const m = mean(xs)
      return ksum(xs.map((x) => Math.abs(x - m))) / xs.length
    }
  },
  {
    name: 'DEVSQ',
    sig: 'DEVSQ(number1, [number2], ...)',
    desc: 'Returns the sum of squares of deviations of data points from their sample mean.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      if (!xs.length) throw ERR.NUM
      return devsq(xs)
    }
  },
  {
    name: 'GEOMEAN',
    sig: 'GEOMEAN(number1, [number2], ...)',
    desc: 'Returns the geometric mean of an array or range of positive numeric data.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      if (!xs.length || xs.some((x) => x <= 0)) throw ERR.NUM
      return Math.exp(ksum(xs.map(Math.log)) / xs.length)
    }
  },
  {
    name: 'HARMEAN',
    sig: 'HARMEAN(number1, [number2], ...)',
    desc: 'Returns the harmonic mean of a data set of positive numbers: the reciprocal of the arithmetic mean of reciprocals.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      if (!xs.length) throw ERR.NA
      if (xs.some((x) => x <= 0)) throw ERR.NUM
      return xs.length / ksum(xs.map((x) => 1 / x))
    }
  },
  {
    name: 'KURT',
    sig: 'KURT(number1, [number2], ...)',
    desc: 'Returns the kurtosis of a data set.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      const n = xs.length
      if (n < 4) throw ERR.DIV0
      const m = mean(xs)
      const s = Math.sqrt(variance(xs, true))
      if (s === 0) throw ERR.DIV0
      const k = ksum(xs.map((x) => ((x - m) / s) ** 4))
      return ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * k - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3))
    }
  },
  {
    name: 'SKEW',
    sig: 'SKEW(number1, [number2], ...)',
    desc: 'Returns the skewness of a distribution: a characterization of the degree of asymmetry of a distribution around its mean.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      const n = xs.length
      if (n < 3) throw ERR.DIV0
      const m = mean(xs)
      const s = Math.sqrt(variance(xs, true))
      if (s === 0) throw ERR.DIV0
      return (n / ((n - 1) * (n - 2))) * ksum(xs.map((x) => ((x - m) / s) ** 3))
    }
  },
  {
    name: 'SKEW.P',
    sig: 'SKEW.P(number1, [number2], ...)',
    desc: 'Returns the skewness of a distribution based on a population.',
    kinds: 'a',
    fn: (args, ctx) => {
      const xs = nums(args, ctx)
      const n = xs.length
      if (n < 3) throw ERR.DIV0
      const m = mean(xs)
      const s = Math.sqrt(variance(xs, false))
      if (s === 0) throw ERR.DIV0
      return ksum(xs.map((x) => ((x - m) / s) ** 3)) / n
    }
  },
  {
    name: 'STANDARDIZE',
    sig: 'STANDARDIZE(x, mean, standard_dev)',
    desc: 'Returns a normalized value from a distribution characterized by a mean and standard deviation.',
    fn: ([x, m, s]) => (num(x) - num(m)) / pos(num(s))
  },
  {
    name: 'TRIMMEAN',
    sig: 'TRIMMEAN(array, percent)',
    desc: 'Returns the mean of the interior portion of a set of data values.',
    kinds: 'av',
    fn: ([a, p], ctx) => {
      const xs = Array.from(S.sortedCopy(arrayNumbers(a, ctx)))
      const pct = num(p)
      if (pct < 0 || pct >= 1 || !xs.length) throw ERR.NUM
      const k = Math.floor((xs.length * pct) / 2)
      return mean(xs.slice(k, xs.length - k))
    }
  },
  {
    name: 'FREQUENCY',
    sig: 'FREQUENCY(data_array, bins_array)',
    desc: 'Calculates how often values occur within a range of values and then returns a vertical array of numbers having one more element than bins_array.',
    kinds: 'b',
    fn: ([d, b], ctx) => {
      if (d === undefined) throw ERR.VALUE
      const data = flatten(d, ctx).filter((v): v is number => {
        if (isErr(v)) throw v
        return typeof v === 'number'
      })
      if (isErr(b)) throw b
      if (b === undefined) throw ERR.VALUE
      const bins = flatten(b, ctx).filter((v): v is number => typeof v === 'number')
      if (!bins.length) bins.push(0)
      const order = bins.map((v, i) => [v, i]).sort((x, y) => x[0] - y[0])
      const counts = new Array(bins.length + 1).fill(0)
      for (const x of data) {
        let placed = false
        for (const [v, i] of order) {
          if (x <= v) {
            counts[i]++
            placed = true
            break
          }
        }
        if (!placed) counts[bins.length]++
      }
      return Matrix.col(counts)
    }
  },
  {
    name: 'PERMUT',
    sig: 'PERMUT(number, number_chosen)',
    desc: 'Returns the number of permutations for a given number of objects that can be selected from the total objects.',
    fn: ([a, b]) => {
      const n = Math.trunc(num(a))
      const k = Math.trunc(num(b))
      if (n < 0 || k < 0 || k > n) throw ERR.NUM
      let r = 1
      for (let i = 0; i < k; i++) r *= n - i
      return check(r)
    }
  },
  {
    name: 'PERMUTATIONA',
    sig: 'PERMUTATIONA(number, number_chosen)',
    desc: 'Returns the number of permutations for a given number of objects (with repetitions) that can be selected from the total objects.',
    fn: ([a, b]) => {
      const n = Math.trunc(num(a))
      const k = Math.trunc(num(b))
      if (n < 0 || k < 0) throw ERR.NUM
      return check(Math.pow(n, k))
    }
  },
  {
    name: 'FISHER',
    sig: 'FISHER(x)',
    desc: 'Returns the Fisher transformation.',
    fn: ([x]) => {
      const v = num(x)
      if (v <= -1 || v >= 1) throw ERR.NUM
      return 0.5 * Math.log((1 + v) / (1 - v))
    }
  },
  { name: 'FISHERINV', sig: 'FISHERINV(y)', desc: 'Returns the inverse of the Fisher transformation.', fn: ([y]) => Math.tanh(num(y)) },
  {
    name: 'GAMMA',
    sig: 'GAMMA(x)',
    desc: 'Returns the Gamma function value.',
    fn: ([x]) => {
      const v = num(x)
      if (v === 0 || (v < 0 && Number.isInteger(v))) throw ERR.NUM
      return check(gamma(v))
    }
  },
  {
    name: 'GAMMALN',
    sig: 'GAMMALN(x)',
    desc: 'Returns the natural logarithm of the gamma function.',
    fn: ([x]) => gammaln(pos(num(x)))
  },
  {
    name: 'GAMMALN.PRECISE',
    sig: 'GAMMALN.PRECISE(x)',
    desc: 'Returns the natural logarithm of the gamma function.',
    fn: ([x]) => gammaln(pos(num(x)))
  },
  {
    name: 'NORM.DIST',
    sig: 'NORM.DIST(x, mean, standard_dev, cumulative)',
    desc: 'Returns the normal distribution for the specified mean and standard deviation.',
    fn: ([x, m, s, c]) => {
      const sd = pos(num(s))
      const z = (num(x) - num(m)) / sd
      return bool(c) ? normCdf(z) : normPdf(z) / sd
    }
  },
  {
    name: 'NORM.INV',
    sig: 'NORM.INV(probability, mean, standard_dev)',
    desc: 'Returns the inverse of the normal cumulative distribution for the specified mean and standard deviation.',
    fn: ([p, m, s]) => num(m) + pos(num(s)) * normInv(prob(num(p)))
  },
  {
    name: 'NORM.S.DIST',
    sig: 'NORM.S.DIST(z, cumulative)',
    desc: 'Returns the standard normal distribution (has a mean of zero and a standard deviation of one).',
    fn: ([z, c]) => (bool(c) ? normCdf(num(z)) : normPdf(num(z)))
  },
  {
    name: 'NORM.S.INV',
    sig: 'NORM.S.INV(probability)',
    desc: 'Returns the inverse of the standard normal cumulative distribution (has a mean of zero and a standard deviation of one).',
    fn: ([p]) => normInv(prob(num(p)))
  },
  {
    name: 'NORMSDIST',
    sig: 'NORMSDIST(z)',
    desc: 'Returns the standard normal cumulative distribution.',
    fn: ([z]) => normCdf(num(z))
  },
  {
    name: 'LOGNORM.DIST',
    sig: 'LOGNORM.DIST(x, mean, standard_dev, cumulative)',
    desc: 'Returns the lognormal distribution of x, where ln(x) is normally distributed with parameters Mean and Standard_dev.',
    fn: ([x, m, s, c]) => {
      const v = pos(num(x))
      const sd = pos(num(s))
      const z = (Math.log(v) - num(m)) / sd
      return bool(c) ? normCdf(z) : normPdf(z) / (v * sd)
    }
  },
  {
    name: 'LOGNORM.INV',
    sig: 'LOGNORM.INV(probability, mean, standard_dev)',
    desc: 'Returns the inverse of the lognormal cumulative distribution function of x.',
    fn: ([p, m, s]) => check(Math.exp(num(m) + pos(num(s)) * normInv(prob(num(p)))))
  },
  {
    name: 'LOGNORMDIST',
    sig: 'LOGNORMDIST(x, mean, standard_dev)',
    desc: 'Returns the cumulative lognormal distribution of x.',
    fn: ([x, m, s]) => normCdf((Math.log(pos(num(x))) - num(m)) / pos(num(s)))
  },
  {
    name: 'BINOM.DIST',
    sig: 'BINOM.DIST(number_s, trials, probability_s, cumulative)',
    desc: 'Returns the individual term binomial distribution probability.',
    fn: ([k, n, p, c]) => {
      const kk = Math.trunc(num(k))
      const nn = Math.trunc(num(n))
      const pp = num(p)
      if (kk < 0 || kk > nn || pp < 0 || pp > 1) throw ERR.NUM
      return bool(c) ? binomCdf(kk, nn, pp) : binomPmf(kk, nn, pp)
    }
  },
  {
    name: 'BINOM.DIST.RANGE',
    sig: 'BINOM.DIST.RANGE(trials, probability_s, number_s, [number_s2])',
    desc: 'Returns the probability of a trial result using a binomial distribution.',
    kinds: 'vvvo',
    fn: ([n, p, s, s2]) => {
      const nn = Math.trunc(num(n))
      const pp = num(p)
      const a = Math.trunc(num(s))
      const b = s2 === undefined ? a : Math.trunc(num(s2))
      if (pp < 0 || pp > 1 || a < 0 || a > nn || b < a || b > nn) throw ERR.NUM
      let t = 0
      for (let i = a; i <= b; i++) t += binomPmf(i, nn, pp)
      return t
    }
  },
  {
    name: 'BINOM.INV',
    sig: 'BINOM.INV(trials, probability_s, alpha)',
    desc: 'Returns the smallest value for which the cumulative binomial distribution is greater than or equal to a criterion value.',
    fn: ([n, p, a]) => {
      const nn = Math.trunc(num(n))
      const pp = num(p)
      const al = num(a)
      if (nn < 0 || pp <= 0 || pp >= 1 || al <= 0 || al >= 1) throw ERR.NUM
      let cum = 0
      for (let k = 0; k <= nn; k++) {
        cum += binomPmf(k, nn, pp)
        if (cum >= al - 1e-12) return k
      }
      return nn
    }
  },
  {
    name: 'NEGBINOM.DIST',
    sig: 'NEGBINOM.DIST(number_f, number_s, probability_s, cumulative)',
    desc: 'Returns the negative binomial distribution, the probability that there will be Number_f failures before the Number_s-th success.',
    fn: ([f, s, p, c]) => {
      const ff = Math.trunc(num(f))
      const ss = Math.trunc(num(s))
      const pp = num(p)
      if (ff < 0 || ss < 1 || pp <= 0 || pp >= 1) throw ERR.NUM
      const pmf = (k: number) => Math.exp(lnComb(k + ss - 1, ss - 1) + ss * Math.log(pp) + k * Math.log(1 - pp))
      if (!bool(c)) return pmf(ff)
      return betaI(pp, ss, ff + 1)
    }
  },
  {
    name: 'NEGBINOMDIST',
    sig: 'NEGBINOMDIST(number_f, number_s, probability_s)',
    desc: 'Returns the negative binomial distribution.',
    fn: ([f, s, p]) => {
      const ff = Math.trunc(num(f))
      const ss = Math.trunc(num(s))
      const pp = num(p)
      if (ff < 0 || ss < 1 || pp <= 0 || pp >= 1) throw ERR.NUM
      return combin(ff + ss - 1, ss - 1) * Math.pow(pp, ss) * Math.pow(1 - pp, ff)
    }
  },
  {
    name: 'POISSON.DIST',
    sig: 'POISSON.DIST(x, mean, cumulative)',
    desc: 'Returns the Poisson distribution.',
    fn: ([x, m, c]) => {
      const k = Math.trunc(num(x))
      const mu = num(m)
      if (k < 0 || mu < 0) throw ERR.NUM
      const pmf = (i: number) => Math.exp(-mu + i * Math.log(mu) - gammaln(i + 1))
      if (mu === 0) return k === 0 || bool(c) ? 1 : 0
      if (!bool(c)) return pmf(k)
      return 1 - gammaP(k + 1, mu)
    }
  },
  {
    name: 'EXPON.DIST',
    sig: 'EXPON.DIST(x, lambda, cumulative)',
    desc: 'Returns the exponential distribution.',
    fn: ([x, l, c]) => {
      const v = num(x)
      const lam = num(l)
      if (v < 0 || lam <= 0) throw ERR.NUM
      return bool(c) ? 1 - Math.exp(-lam * v) : lam * Math.exp(-lam * v)
    }
  },
  {
    name: 'GAMMA.DIST',
    sig: 'GAMMA.DIST(x, alpha, beta, cumulative)',
    desc: 'Returns the gamma distribution.',
    fn: ([x, a, b, c]) => {
      const v = num(x)
      const al = pos(num(a))
      const be = pos(num(b))
      if (v < 0) throw ERR.NUM
      if (v === 0 && al <= 1 && !bool(c)) throw ERR.NUM
      return bool(c) ? gammaCdf(v, al, be) : gammaPdf(v, al, be)
    }
  },
  {
    name: 'GAMMA.INV',
    sig: 'GAMMA.INV(probability, alpha, beta)',
    desc: 'Returns the inverse of the gamma cumulative distribution.',
    fn: ([p, a, b]) => {
      const pp = num(p)
      const al = pos(num(a))
      const be = pos(num(b))
      if (pp < 0 || pp >= 1) throw ERR.NUM
      if (pp === 0) return 0
      return check(invert((x) => (x <= 0 ? 0 : gammaCdf(x, al, be)), pp, 0, Math.max(1, al * be * 10)))
    }
  },
  {
    name: 'BETA.DIST',
    sig: 'BETA.DIST(x, alpha, beta, cumulative, [A], [B])',
    desc: 'Returns the beta probability distribution function.',
    fn: ([x, a, b, c, lo, hi]) => {
      const A = numOr(lo, 0)
      const B = numOr(hi, 1)
      const v = num(x)
      const al = pos(num(a))
      const be = pos(num(b))
      if (v < A || v > B || A === B) throw ERR.NUM
      const t = (v - A) / (B - A)
      return bool(c) ? betaI(t, al, be) : betaPdf(t, al, be) / (B - A)
    }
  },
  {
    name: 'BETA.INV',
    sig: 'BETA.INV(probability, alpha, beta, [A], [B])',
    desc: 'Returns the inverse of the cumulative beta probability density function (BETA.DIST).',
    fn: ([p, a, b, lo, hi]) => {
      const pp = num(p)
      const al = pos(num(a))
      const be = pos(num(b))
      const A = numOr(lo, 0)
      const B = numOr(hi, 1)
      if (pp <= 0 || pp >= 1 || A >= B) throw ERR.NUM
      const t = invert((x) => betaI(Math.min(1, Math.max(0, x)), al, be), pp, 0, 1)
      return A + check(t) * (B - A)
    }
  },
  {
    name: 'CHISQ.DIST',
    sig: 'CHISQ.DIST(x, deg_freedom, cumulative)',
    desc: 'Returns the left-tailed probability of the chi-squared distribution.',
    fn: ([x, d, c]) => {
      const v = num(x)
      const df = Math.trunc(num(d))
      if (v < 0 || df < 1) throw ERR.NUM
      if (bool(c)) return chi2Cdf(v, df)
      if (v === 0 && df < 2) throw ERR.NUM
      return gammaPdf(v, df / 2, 2)
    }
  },
  {
    name: 'CHISQ.DIST.RT',
    sig: 'CHISQ.DIST.RT(x, deg_freedom)',
    desc: 'Returns the right-tailed probability of the chi-squared distribution.',
    fn: ([x, d]) => {
      const v = num(x)
      const df = Math.trunc(num(d))
      if (v < 0 || df < 1) throw ERR.NUM
      return 1 - chi2Cdf(v, df)
    }
  },
  {
    name: 'CHISQ.INV',
    sig: 'CHISQ.INV(probability, deg_freedom)',
    desc: 'Returns the inverse of the left-tailed probability of the chi-squared distribution.',
    fn: ([p, d]) => {
      const pp = num(p)
      const df = Math.trunc(num(d))
      if (pp < 0 || pp >= 1 || df < 1) throw ERR.NUM
      if (pp === 0) return 0
      return check(invert((x) => (x <= 0 ? 0 : chi2Cdf(x, df)), pp, 0, Math.max(10, df * 5)))
    }
  },
  {
    name: 'CHISQ.INV.RT',
    sig: 'CHISQ.INV.RT(probability, deg_freedom)',
    desc: 'Returns the inverse of the right-tailed probability of the chi-squared distribution.',
    fn: ([p, d]) => {
      const pp = num(p)
      const df = Math.trunc(num(d))
      if (pp <= 0 || pp > 1 || df < 1) throw ERR.NUM
      if (pp === 1) return 0
      return check(invert((x) => (x <= 0 ? 0 : chi2Cdf(x, df)), 1 - pp, 0, Math.max(10, df * 5)))
    }
  },
  {
    name: 'CHISQ.TEST',
    sig: 'CHISQ.TEST(actual_range, expected_range)',
    desc: 'Returns the test for independence: the value from the chi-squared distribution for the statistic and the appropriate degrees of freedom.',
    kinds: 'b',
    fn: ([a, e], ctx) => {
      const [xs, ys] = pairedNumbers(a, e, ctx)
      const ma = ctx.matrix(a)
      if (!xs.length || ys.includes(0)) throw ERR.DIV0
      if (ys.some((y) => y < 0)) throw ERR.NUM
      let chi = 0
      for (let i = 0; i < xs.length; i++) {
        chi += (xs[i] - ys[i]) ** 2 / ys[i]
      }
      const df = ma.rows > 1 && ma.cols > 1 ? (ma.rows - 1) * (ma.cols - 1) : ma.data.length - 1
      if (df < 1) throw ERR.NA
      return 1 - chi2Cdf(chi, df)
    }
  },
  {
    name: 'T.DIST',
    sig: 'T.DIST(x, deg_freedom, cumulative)',
    desc: "Returns the left-tailed Student's t-distribution.",
    fn: ([x, d, c]) => {
      const df = Math.trunc(num(d))
      if (df < 1) throw ERR.NUM
      return bool(c) ? tCdf(num(x), df) : tPdf(num(x), df)
    }
  },
  {
    name: 'T.DIST.2T',
    sig: 'T.DIST.2T(x, deg_freedom)',
    desc: "Returns the two-tailed Student's t-distribution.",
    fn: ([x, d]) => {
      const v = num(x)
      const df = Math.trunc(num(d))
      if (v < 0 || df < 1) throw ERR.NUM
      return 2 * (1 - tCdf(v, df))
    }
  },
  {
    name: 'T.DIST.RT',
    sig: 'T.DIST.RT(x, deg_freedom)',
    desc: "Returns the right-tailed Student's t-distribution.",
    fn: ([x, d]) => {
      const df = Math.trunc(num(d))
      if (df < 1) throw ERR.NUM
      return 1 - tCdf(num(x), df)
    }
  },
  {
    name: 'TDIST',
    sig: 'TDIST(x, deg_freedom, tails)',
    desc: "Returns the Student's t-distribution.",
    fn: ([x, d, t]) => {
      const v = num(x)
      const df = Math.trunc(num(d))
      const tails = Math.trunc(num(t))
      if (v < 0 || df < 1 || (tails !== 1 && tails !== 2)) throw ERR.NUM
      const p = 1 - tCdf(v, df)
      return tails === 2 ? 2 * p : p
    }
  },
  {
    name: 'T.INV',
    sig: 'T.INV(probability, deg_freedom)',
    desc: "Returns the left-tailed inverse of the Student's t-distribution.",
    fn: ([p, d]) => {
      const pp = prob(num(p))
      const df = Math.trunc(num(d))
      if (df < 1) throw ERR.NUM
      return check(invert((x) => tCdf(x, df), pp, -10, 10))
    }
  },
  {
    name: 'T.INV.2T',
    sig: 'T.INV.2T(probability, deg_freedom)',
    desc: "Returns the two-tailed inverse of the Student's t-distribution.",
    fn: ([p, d]) => {
      const pp = num(p)
      const df = Math.trunc(num(d))
      if (pp <= 0 || pp > 2 || df < 1) throw ERR.NUM
      return pp === 2 ? fail() : check(invert((x) => tCdf(x, df), 1 - pp / 2, -10, 10))
    }
  },
  {
    name: 'T.TEST',
    sig: 'T.TEST(array1, array2, tails, type)',
    desc: "Returns the probability associated with a Student's t-Test.",
    kinds: 'bbvv',
    fn: ([a, b, t, ty], ctx) => tTest(a, b, Math.trunc(num(t)), Math.trunc(num(ty)), ctx)
  },
  {
    name: 'F.DIST',
    sig: 'F.DIST(x, deg_freedom1, deg_freedom2, cumulative)',
    desc: 'Returns the (left-tailed) F probability distribution (degree of diversity) for two data sets.',
    fn: ([x, a, b, c]) => {
      const v = num(x)
      const d1 = Math.trunc(num(a))
      const d2 = Math.trunc(num(b))
      if (v < 0 || d1 < 1 || d2 < 1) throw ERR.NUM
      if (bool(c)) return fCdf(v, d1, d2)
      if (v === 0) {
        if (d1 < 2) throw ERR.NUM
        return d1 === 2 ? 1 : 0
      }
      return Math.exp(0.5 * (d1 * Math.log(d1 * v) + d2 * Math.log(d2) - (d1 + d2) * Math.log(d1 * v + d2)) - Math.log(v) - (gammaln(d1 / 2) + gammaln(d2 / 2) - gammaln((d1 + d2) / 2)))
    }
  },
  {
    name: 'F.DIST.RT',
    sig: 'F.DIST.RT(x, deg_freedom1, deg_freedom2)',
    desc: 'Returns the (right-tailed) F probability distribution (degree of diversity) for two data sets.',
    fn: ([x, a, b]) => {
      const v = num(x)
      const d1 = Math.trunc(num(a))
      const d2 = Math.trunc(num(b))
      if (v < 0 || d1 < 1 || d2 < 1) throw ERR.NUM
      return 1 - fCdf(v, d1, d2)
    }
  },
  {
    name: 'F.INV',
    sig: 'F.INV(probability, deg_freedom1, deg_freedom2)',
    desc: 'Returns the inverse of the (left-tailed) F probability distribution.',
    fn: ([p, a, b]) => {
      const pp = num(p)
      const d1 = Math.trunc(num(a))
      const d2 = Math.trunc(num(b))
      if (pp < 0 || pp >= 1 || d1 < 1 || d2 < 1) throw ERR.NUM
      if (pp === 0) return 0
      return check(invert((x) => fCdf(Math.max(0, x), d1, d2), pp, 0, 10))
    }
  },
  {
    name: 'F.INV.RT',
    sig: 'F.INV.RT(probability, deg_freedom1, deg_freedom2)',
    desc: 'Returns the inverse of the (right-tailed) F probability distribution.',
    fn: ([p, a, b]) => {
      const pp = num(p)
      const d1 = Math.trunc(num(a))
      const d2 = Math.trunc(num(b))
      if (pp <= 0 || pp > 1 || d1 < 1 || d2 < 1) throw ERR.NUM
      if (pp === 1) return 0
      return check(invert((x) => fCdf(Math.max(0, x), d1, d2), 1 - pp, 0, 10))
    }
  },
  {
    name: 'F.TEST',
    sig: 'F.TEST(array1, array2)',
    desc: 'Returns the result of an F-test, the two-tailed probability that the variances in Array1 and Array2 are not significantly different.',
    kinds: 'b',
    fn: ([a, b], ctx) => {
      const x = listNumbers(a, ctx)
      const y = listNumbers(b, ctx)
      if (x.length < 2 || y.length < 2) throw ERR.DIV0
      const v1 = variance(x, true)
      const v2 = variance(y, true)
      if (v1 === 0 || v2 === 0) throw ERR.DIV0
      const f = v1 / v2
      const p = fCdf(f, x.length - 1, y.length - 1)
      return 2 * Math.min(p, 1 - p)
    }
  },
  {
    name: 'WEIBULL.DIST',
    sig: 'WEIBULL.DIST(x, alpha, beta, cumulative)',
    desc: 'Returns the Weibull distribution.',
    fn: ([x, a, b, c]) => {
      const v = num(x)
      const al = pos(num(a))
      const be = pos(num(b))
      if (v < 0) throw ERR.NUM
      if (v === 0) return 0
      const t = Math.pow(v / be, al)
      return bool(c) ? 1 - Math.exp(-t) : (al / Math.pow(be, al)) * Math.pow(v, al - 1) * Math.exp(-t)
    }
  },
  {
    name: 'HYPGEOM.DIST',
    sig: 'HYPGEOM.DIST(sample_s, number_sample, population_s, number_pop, cumulative)',
    desc: 'Returns the hypergeometric distribution.',
    fn: ([s, ns, ps, np, c]) => {
      const k = Math.trunc(num(s))
      const n = Math.trunc(num(ns))
      const K = Math.trunc(num(ps))
      const N = Math.trunc(num(np))
      if (k < 0 || n < 0 || K < 0 || n > N || K > N) throw ERR.NUM
      if (!bool(c)) return hypgeomPmf(k, n, K, N)
      if (k >= Math.min(n, K)) return 1
      let t = 0
      for (let i = Math.max(0, n - (N - K)); i <= k; i++) t += hypgeomPmf(i, n, K, N)
      return t
    }
  },
  {
    name: 'HYPGEOMDIST',
    sig: 'HYPGEOMDIST(sample_s, number_sample, population_s, number_pop)',
    desc: 'Returns the hypergeometric distribution.',
    fn: ([s, ns, ps, np]) => {
      const k = Math.trunc(num(s))
      const n = Math.trunc(num(ns))
      const K = Math.trunc(num(ps))
      const N = Math.trunc(num(np))
      if (k < 0 || n < 0 || K < 0 || n > N || K > N) throw ERR.NUM
      return hypgeomPmf(k, n, K, N)
    }
  },
  {
    name: 'CONFIDENCE.NORM',
    sig: 'CONFIDENCE.NORM(alpha, standard_dev, size)',
    desc: 'Returns the confidence interval for a population mean, using a normal distribution.',
    fn: ([a, s, n]) => {
      const al = prob(num(a))
      const sd = pos(num(s))
      const size = Math.trunc(num(n))
      if (size < 1) throw ERR.NUM
      return (normInv(1 - al / 2) * sd) / Math.sqrt(size)
    }
  },
  {
    name: 'CONFIDENCE.T',
    sig: "CONFIDENCE.T(alpha, standard_dev, size)",
    desc: "Returns the confidence interval for a population mean, using a Student's T distribution.",
    fn: ([a, s, n]) => {
      const al = prob(num(a))
      const sd = pos(num(s))
      const size = Math.trunc(num(n))
      if (size < 2) throw size === 1 ? ERR.DIV0 : ERR.NUM
      const t = invert((x) => tCdf(x, size - 1), 1 - al / 2, -10, 10)
      return (t * sd) / Math.sqrt(size)
    }
  },
  {
    name: 'Z.TEST',
    sig: 'Z.TEST(array, x, [sigma])',
    desc: 'Returns the one-tailed P-value of a z-test.',
    kinds: 'avv',
    fn: ([a, x, s], ctx) => {
      const xs = arrayNumbers(a, ctx)
      if (!xs.length) throw ERR.NA
      const sigma = s === undefined ? Math.sqrt(variance(xs, true)) : pos(num(s))
      if (xs.length < 2 || sigma === 0) throw ERR.DIV0
      return 1 - normCdf((mean(xs) - num(x)) / (sigma / Math.sqrt(xs.length)))
    }
  },
  { name: 'PHI', sig: 'PHI(x)', desc: 'Returns the value of the density function for a standard normal distribution.', fn: ([x]) => normPdf(num(x)) },
  { name: 'GAUSS', sig: 'GAUSS(x)', desc: 'Returns 0.5 less than the standard normal cumulative distribution.', fn: ([x]) => normCdf(num(x)) - 0.5 },
  {
    name: 'PROB',
    sig: 'PROB(x_range, prob_range, lower_limit, [upper_limit])',
    desc: 'Returns the probability that values in a range are between two limits or equal to a lower limit.',
    kinds: 'bbvo',
    fn: ([xr, pr, lo, hi], ctx) => {
      const [xs, ps] = pairedNumbers(xr, pr, ctx)
      if (!xs.length) throw ERR.DIV0
      if (Math.abs(ksum(ps) - 1) > 1e-9) throw ERR.NUM
      const l = num(lo)
      const u = hi === undefined ? l : num(hi)
      let s = 0
      xs.forEach((x, i) => {
        if (x >= l && x <= u) s += ps[i]
      })
      return s
    }
  }
])

// Legacy compatibility names
alias('MODE', 'MODE.SNGL', 'Returns the most frequently occurring, or repetitive, value in an array or range of data.')
alias('STDEV', 'STDEV.S', 'Estimates standard deviation based on a sample (ignores logical values and text in the sample).')
alias('STDEVP', 'STDEV.P', 'Calculates standard deviation based on the entire population given as arguments.')
alias('VAR', 'VAR.S', 'Estimates variance based on a sample (ignores logical values and text in the sample).')
alias('VARP', 'VAR.P', 'Calculates variance based on the entire population.')
alias('RANK', 'RANK.EQ', 'Returns the rank of a number in a list of numbers.')
alias('PERCENTILE', 'PERCENTILE.INC', 'Returns the k-th percentile of values in a range.')
alias('QUARTILE', 'QUARTILE.INC', 'Returns the quartile of a data set.')
alias('PERCENTRANK', 'PERCENTRANK.INC', 'Returns the percentage rank of a value in a data set.')
alias('PEARSON', 'CORREL', 'Returns the Pearson product moment correlation coefficient.')
alias('COVAR', 'COVARIANCE.P', 'Returns covariance, the average of the products of deviations for each data point pair.')
alias('FORECAST', 'FORECAST.LINEAR', 'Calculates, or predicts, a future value along a linear trend by using existing values.')
alias('NORMDIST', 'NORM.DIST', 'Returns the normal cumulative distribution for the specified mean and standard deviation.')
alias('NORMINV', 'NORM.INV', 'Returns the inverse of the normal cumulative distribution.')
alias('NORMSINV', 'NORM.S.INV', 'Returns the inverse of the standard normal cumulative distribution.')
alias('LOGINV', 'LOGNORM.INV', 'Returns the inverse of the lognormal cumulative distribution function.')
alias('BINOMDIST', 'BINOM.DIST', 'Returns the individual term binomial distribution probability.')
alias('CRITBINOM', 'BINOM.INV', 'Returns the smallest value for which the cumulative binomial distribution is greater than or equal to a criterion value.')
alias('POISSON', 'POISSON.DIST', 'Returns the Poisson distribution.')
alias('EXPONDIST', 'EXPON.DIST', 'Returns the exponential distribution.')
alias('GAMMADIST', 'GAMMA.DIST', 'Returns the gamma distribution.')
alias('GAMMAINV', 'GAMMA.INV', 'Returns the inverse of the gamma cumulative distribution.')
alias('CHIDIST', 'CHISQ.DIST.RT', 'Returns the right-tailed probability of the chi-squared distribution.')
alias('CHIINV', 'CHISQ.INV.RT', 'Returns the inverse of the right-tailed probability of the chi-squared distribution.')
alias('CHITEST', 'CHISQ.TEST', 'Returns the test for independence.')
alias('TINV', 'T.INV.2T', "Returns the two-tailed inverse of the Student's t-distribution.")
alias('TTEST', 'T.TEST', "Returns the probability associated with a Student's t-Test.")
alias('FDIST', 'F.DIST.RT', 'Returns the (right-tailed) F probability distribution.')
alias('FINV', 'F.INV.RT', 'Returns the inverse of the (right-tailed) F probability distribution.')
alias('FTEST', 'F.TEST', 'Returns the result of an F-test.')
alias('WEIBULL', 'WEIBULL.DIST', 'Returns the Weibull distribution.')
alias('CONFIDENCE', 'CONFIDENCE.NORM', 'Returns the confidence interval for a population mean, using a normal distribution.')
alias('ZTEST', 'Z.TEST', 'Returns the one-tailed P-value of a z-test.')

define(C, [
  {
    name: 'BETADIST',
    sig: 'BETADIST(x, alpha, beta, [A], [B])',
    desc: 'Returns the cumulative beta probability density function.',
    fn: ([x, a, b, lo, hi]) => {
      const A = numOr(lo, 0)
      const B = numOr(hi, 1)
      const v = num(x)
      if (v < A || v > B || A === B) throw ERR.NUM
      return betaI((v - A) / (B - A), pos(num(a)), pos(num(b)))
    }
  },
  {
    name: 'BETAINV',
    sig: 'BETAINV(probability, alpha, beta, [A], [B])',
    desc: 'Returns the inverse of the cumulative beta probability density function.',
    fn: ([p, a, b, lo, hi]) => {
      const pp = num(p)
            const al = pos(num(a))
      const be = pos(num(b))
      const A = numOr(lo, 0)
      const B = numOr(hi, 1)
      if (pp <= 0 || pp >= 1 || A >= B) throw ERR.NUM
      return A + check(invert((x) => betaI(Math.min(1, Math.max(0, x)), al, be), pp, 0, 1)) * (B - A)
    }
  }
])

void RefValue

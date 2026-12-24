/** Math & Trig functions. */
import { rowIsFiltered } from '../../model/tables'
import type { Ctx } from '../evaluator'
import { power, roundHalfAway } from '../values'
import { define } from './registry'
import {
  ERR,
  isErr,
  Matrix,
  RefValue,
  addInNumbers,
  check,
  collectNumbers,
  compileCriteria,
  criteriaMemoKey,
  int,
  intOr,
  ksum,
  memoGrids,
  num,
  numOr,
  pairedNumbers,
  resizedGrid,
  scanCriteria,
  str,
  toGrid,
  type CollectOpts,
  type Scalar,
  type Value
} from './helpers'
import * as S from './stats'
import { combin, factorial, gammaln } from './special'

const C = 'Math & Trig'

/** Snap values within ~1e-12 of an integer to it (guards ceil/floor against binary residue). */
function snap(q: number): number {
  const r = Math.round(q)
  return Math.abs(q - r) < 1e-12 * Math.max(1, Math.abs(q)) ? r : q
}

function clean(x: number): number {
  return parseFloat(x.toPrecision(15))
}

export function roundDigits(x: number, d: number, mode: 'half' | 'up' | 'down'): number {
  d = Math.trunc(d)
  if (mode === 'half') return roundHalfAway(x, d)
  const sign = x < 0 ? -1 : 1
  const ax = Math.abs(x)
  if (d > 300) return x
  const f = Math.pow(10, Math.abs(d))
  const scaled = clean(d >= 0 ? ax * f : ax / f)
  const r = mode === 'up' ? Math.ceil(scaled) : Math.floor(scaled)
  return sign * (d >= 0 ? r / f : r * f)
}

function trig(name: string, desc: string, f: (x: number) => number, domain?: (x: number) => boolean) {
  return {
    name,
    sig: `${name}(number)`,
    desc,
    fn: ([x]: Scalar[]) => {
      const v = num(x)
      if (domain && !domain(v)) throw ERR.NUM
      return check(f(v))
    }
  }
}

function recip(name: string, desc: string, f: (x: number) => number) {
  return {
    name,
    sig: `${name}(number)`,
    desc,
    fn: ([x]: Scalar[]) => {
      const d = f(num(x))
      if (d === 0) throw ERR.DIV0
      return check(1 / d)
    }
  }
}

function gcd2(a: number, b: number): number {
  while (b) [a, b] = [b, a % b]
  return a
}

function sumifs(sumRange: Value, pairs: [Value, Scalar][], ctx: Ctx, strict = false): number {
  const grids = pairs.map(([r, c]) => [toGrid(r, ctx), compileCriteria(c)] as [ReturnType<typeof toGrid>, ReturnType<typeof compileCriteria>])
  const sg = strict ? toGrid(sumRange, ctx) : resizedGrid(sumRange, grids[0][0], ctx)
  const key = criteriaMemoKey(strict ? 'SUMIFS' : 'SUMIF', pairs.map((p) => p[1]))
  return memoGrids(ctx, [...grids.map((g) => g[0]), sg], key, () => {
    if (strict && (sg.rows !== grids[0][0].rows || sg.cols !== grids[0][0].cols)) throw ERR.VALUE
    const xs: number[] = []
    scanCriteria(
      grids,
      (r, c) => {
        const v = sg.get(r, c)
        if (typeof v === 'number') xs.push(v)
        else if (isErr(v)) throw v
      },
      ctx
    )
    return ksum(xs)
  })
}

const isCell = (r: RefValue): boolean => !!r.single && r.single.r1 === r.single.r2 && r.single.c1 === r.single.c2

/** Excel gives up on MOD when the quotient is this large. */
const MOD_LIMIT = 1125900000000

/** Angles beyond this are #NUM! */
const inRange = (x: number) => Math.abs(x) < 2 ** 27
const limited = (f: (x: number) => number) => (x: number) => {
  if (!inRange(x)) throw ERR.NUM
  return f(x)
}

/** SUBTOTAL/AGGREGATE dispatch. */
function aggregateBy(fnNum: number, values: number[], k?: number): number {
  switch (fnNum) {
    case 1:
      return S.average(values)
    case 2:
      return values.length
    case 4:
      return S.maxOf(values)
    case 5:
      return S.minOf(values)
    case 6:
      return S.product(values)
    case 7:
      return S.stdev(values, true)
    case 8:
      return S.stdev(values, false)
    case 9:
      return S.sum(values)
    case 10:
      return varianceOf(values, true)
    case 11:
      return varianceOf(values, false)
    case 12:
      return S.median(values)
    case 13:
      return S.modeSngl(values)
    case 14:
      return S.large(values, req(k))
    case 15:
      return S.small(values, req(k))
    case 16:
      return S.percentileInc(values, req(k))
    case 17:
      return S.quartileInc(values, req(k))
    case 18:
      return S.percentileExc(values, req(k))
    case 19:
      return S.quartileExc(values, req(k))
  }
  throw ERR.VALUE
}

function req(k: number | undefined): number {
  if (k === undefined) throw ERR.VALUE
  return k
}

function varianceOf(xs: number[], sample: boolean): number {
  const n = xs.length
  if (n === 0 || (sample && n < 2)) throw ERR.DIV0
  const m = ksum(xs) / n
  let s = 0
  for (const x of xs) s += (x - m) * (x - m)
  return s / (sample ? n - 1 : n)
}

/** Count non-empty values honoring SUBTOTAL options (COUNTA). */
function countA(args: Value[], ctx: Ctx, opts: CollectOpts): number {
  let n = 0
  for (const a of args) {
    if (a instanceof RefValue) {
      for (const area of a.areas) {
        const cl = ctx.clip(area)
        for (let r = cl.r1; r <= cl.r2; r++) {
          if (opts.skipRow && opts.skipRow(area.sheetId, r)) continue
          for (let c = cl.c1; c <= cl.c2; c++) {
            if (opts.skipSubtotals) {
              const f = ctx.host.getFormula(area.sheetId, r, c)
              if (f && /^\s*(_xlfn\.)?(SUBTOTAL|AGGREGATE)\s*\(/i.test(f)) continue
            }
            const v = ctx.host.readCell(area.sheetId, r, c)
            if (v === null) continue
            if (isErr(v) && opts.ignoreErrors) continue
            n++
          }
        }
      }
    } else ctx.forEach(a, (v) => (v !== null ? n++ : 0))
  }
  return n
}

function hiddenRow(ctx: Ctx) {
  return (sheetId: string, row: number) => ctx.host.isRowHidden(sheetId, row)
}

/** Rows hidden by an AutoFilter: hidden rows inside the data range of the sheet's or a table's filter. */
function filteredRow(ctx: Ctx) {
  return (sheetId: string, row: number) => {
    if (!ctx.host.isRowHidden(sheetId, row)) return false
    const props = ctx.host.workbook.getSheet(sheetId)?.props
    return !!props && rowIsFiltered(props, row)
  }
}

/** Roman numerals; the higher the form, the shorter (499: CDXCIX, LDVLIV, XDIX, VDIV, ID). */
function toRoman(n: number, form: number): string {
  const chars = 'MDCLXVI'
  const values = [1000, 500, 100, 50, 10, 5, 1]
  let out = ''
  for (let i = 0; i < values.length; i += 2) {
    const digit = Math.floor(n / values[i])
    if (digit % 5 === 4) {
      const above = digit === 4 ? i - 1 : i - 2
      let k = i
      for (let step = 0; step < form && k < values.length - 1 && values[above] - values[k + 1] <= n; step++) k++
      out += chars[k] + chars[above]
      n += values[k] - values[above]
    } else {
      out += (digit > 4 ? chars[i - 1] : '') + chars[i].repeat(digit % 5)
      n %= values[i]
    }
  }
  return out
}

function matrixNumbers(v: Value, ctx: Ctx): Matrix {
  const m = ctx.matrix(v)
  for (const x of m.data) {
    if (isErr(x)) throw x
    if (typeof x !== 'number') throw ERR.VALUE
  }
  return m
}

function det(a: number[][]): number {
  const n = a.length
  const m = a.map((r) => r.slice())
  let d = 1
  for (let i = 0; i < n; i++) {
    let p = i
    for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r
    if (m[p][i] === 0) return 0
    if (p !== i) {
      ;[m[p], m[i]] = [m[i], m[p]]
      d = -d
    }
    d *= m[i][i]
    for (let r = i + 1; r < n; r++) {
      const f = m[r][i] / m[i][i]
      for (let c = i; c < n; c++) m[r][c] -= f * m[i][c]
    }
  }
  return d
}

export function invertMatrix(a: number[][]): number[][] | null {
  const n = a.length
  const m = a.map((r, i) => [...r, ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))])
  for (let i = 0; i < n; i++) {
    let p = i
    for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r
    if (Math.abs(m[p][i]) < 1e-300) return null
    ;[m[p], m[i]] = [m[i], m[p]]
    const piv = m[i][i]
    for (let c = 0; c < 2 * n; c++) m[i][c] /= piv
    for (let r = 0; r < n; r++) {
      if (r === i) continue
      const f = m[r][i]
      if (f) for (let c = 0; c < 2 * n; c++) m[r][c] -= f * m[i][c]
    }
  }
  return m.map((r) => r.slice(n))
}

function ceilingMath(x: number, sig: number, mode: number): number {
  if (sig === 0) return 0
  const s = Math.abs(sig)
  if (x < 0 && mode !== 0) return -Math.ceil(snap(-x / s)) * s
  return Math.ceil(snap(x / s)) * s
}

function floorMath(x: number, sig: number, mode: number): number {
  if (sig === 0) return 0
  const s = Math.abs(sig)
  if (x < 0 && mode !== 0) return -Math.floor(snap(-x / s)) * s
  return Math.floor(snap(x / s)) * s
}

define(C, [
  {
    name: 'SUM',
    sig: 'SUM(number1, [number2], ...)',
    desc: 'Adds all the numbers in a range of cells.',
    kinds: 'a',
    fn: (args, ctx) => ksum(collectNumbers(args, ctx))
  },
  {
    name: 'PERCENTOF',
    sig: 'PERCENTOF(data_subset, data_all)',
    desc: 'Returns the percentage that a subset makes up of a given data set.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const sumOf = (v: Value) => {
        try {
          return ksum(collectNumbers([v], ctx))
        } catch (e) {
          if (isErr(e) && (v instanceof RefValue || v instanceof Matrix)) throw ERR.NUM
          throw e
        }
      }
      const total = sumOf(b)
      if (total === 0) throw ERR.DIV0
      return sumOf(a) / total
    }
  },
  {
    name: 'SUMIF',
    sig: 'SUMIF(range, criteria, [sum_range])',
    desc: 'Adds the cells specified by a given condition or criteria.',
    kinds: 'aea',
    fn: ([range, crit, sumRange], ctx) => sumifs(sumRange ?? range, [[range, crit]], ctx)
  },
  {
    name: 'SUMIFS',
    sig: 'SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)',
    desc: 'Adds the cells specified by a given set of conditions or criteria.',
    kinds: 'a(ae)',
    fn: (args, ctx) => {
      if (args.length % 2 === 0) throw ERR.VALUE
      const pairs: [Value, Scalar][] = []
      for (let i = 1; i < args.length; i += 2) pairs.push([args[i], args[i + 1]])
      return sumifs(args[0], pairs, ctx, true)
    }
  },
  {
    name: 'SUMPRODUCT',
    sig: 'SUMPRODUCT(array1, [array2], [array3], ...)',
    desc: 'Returns the sum of the products of corresponding ranges or arrays.',
    kinds: 'a',
    fn: (args, ctx) => {
      for (const a of args) if (isErr(a)) throw a
      const ms = args.map((a: Value) => ctx.matrix(a))
      for (const m of ms) for (const v of m.data) if (isErr(v)) throw v
      const R = ms[0].rows
      const Cc = ms[0].cols
      for (const m of ms) if (m.rows !== R || m.cols !== Cc) throw ERR.VALUE
      let s = 0
      for (let i = 0; i < R * Cc; i++) {
        let p = 1
        for (const m of ms) {
          const v = m.data[i]
          if (isErr(v)) throw v
          p *= typeof v === 'number' ? v : 0
        }
        s += p
      }
      return s
    }
  },
  {
    name: 'SUMSQ',
    sig: 'SUMSQ(number1, [number2], ...)',
    desc: 'Returns the sum of the squares of the arguments.',
    kinds: 'a',
    fn: (args, ctx) => ksum(collectNumbers(args, ctx).map((x) => x * x))
  },
  {
    name: 'SUMX2MY2',
    sig: 'SUMX2MY2(array_x, array_y)',
    desc: 'Returns the sum of the difference of squares of corresponding values in two arrays.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const [x, y] = pairedNumbers(a, b, ctx)
      return ksum(x.map((v, i) => v * v - y[i] * y[i]))
    }
  },
  {
    name: 'SUMX2PY2',
    sig: 'SUMX2PY2(array_x, array_y)',
    desc: 'Returns the sum total of the sums of squares of numbers in two arrays.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const [x, y] = pairedNumbers(a, b, ctx)
      return ksum(x.map((v, i) => v * v + y[i] * y[i]))
    }
  },
  {
    name: 'SUMXMY2',
    sig: 'SUMXMY2(array_x, array_y)',
    desc: 'Returns the sum of squares of differences of corresponding values in two arrays.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const [x, y] = pairedNumbers(a, b, ctx)
      return ksum(x.map((v, i) => (v - y[i]) ** 2))
    }
  },
  {
    name: 'PRODUCT',
    sig: 'PRODUCT(number1, [number2], ...)',
    desc: 'Multiplies all the numbers given as arguments.',
    kinds: 'b',
    fn: (args, ctx) => check(S.product(collectNumbers(args, ctx)))
  },
  { name: 'ABS', sig: 'ABS(number)', desc: 'Returns the absolute value of a number.', fn: ([x]) => Math.abs(num(x)) },
  {
    name: 'ROUND',
    sig: 'ROUND(number, num_digits)',
    desc: 'Rounds a number to a specified number of digits.',
    fn: ([x, d]) => roundDigits(num(x), num(d), 'half')
  },
  {
    name: 'ROUNDUP',
    sig: 'ROUNDUP(number, num_digits)',
    desc: 'Rounds a number up, away from zero.',
    fn: ([x, d]) => roundDigits(num(x), num(d), 'up')
  },
  {
    name: 'ROUNDDOWN',
    sig: 'ROUNDDOWN(number, num_digits)',
    desc: 'Rounds a number down, toward zero.',
    fn: ([x, d]) => roundDigits(num(x), num(d), 'down')
  },
  {
    name: 'INT',
    sig: 'INT(number)',
    desc: 'Rounds a number down to the nearest integer.',
    fn: ([x]) => Math.floor(clean(num(x)))
  },
  {
    name: 'TRUNC',
    sig: 'TRUNC(number, [num_digits])',
    desc: 'Truncates a number to an integer by removing the decimal, or fractional, part of the number.',
    fn: ([x, d]) => roundDigits(num(x), numOr(d, 0), 'down')
  },
  {
    name: 'MOD',
    sig: 'MOD(number, divisor)',
    desc: 'Returns the remainder after a number is divided by a divisor.',
    fn: ([a, b]) => {
      const n = num(a)
      const d = num(b)
      if (d === 0) throw ERR.DIV0
      if (Math.abs(n / d) >= MOD_LIMIT) throw ERR.NUM
      const r = n % d
      if (r === 0 || r < 0 === d < 0) return r || 0
      return r + d === d ? 0 : r + d
    }
  },
  {
    name: 'POWER',
    sig: 'POWER(number, power)',
    desc: 'Returns the result of a number raised to a power.',
    fn: ([a, b]) => {
      const x = num(a)
      const y = num(b)
      if (x === 0 && y === 0) throw ERR.NUM
      if (x === 0 && y < 0) throw ERR.DIV0
      return check(power(x, y))
    }
  },
  {
    name: 'SQRT',
    sig: 'SQRT(number)',
    desc: 'Returns a positive square root.',
    fn: ([x]) => {
      const v = num(x)
      if (v < 0) throw ERR.NUM
      return Math.sqrt(v)
    }
  },
  {
    name: 'SQRTPI',
    sig: 'SQRTPI(number)',
    kinds: 'x',
    desc: 'Returns the square root of (number * pi).',
    fn: ([x]) => {
      const v = num(x)
      if (v < 0) throw ERR.NUM
      return Math.sqrt(v * Math.PI)
    }
  },
  { name: 'EXP', sig: 'EXP(number)', desc: 'Returns e raised to the power of a given number.', fn: ([x]) => check(Math.exp(num(x))) },
  {
    name: 'LN',
    sig: 'LN(number)',
    desc: 'Returns the natural logarithm of a number.',
    fn: ([x]) => {
      const v = num(x)
      if (v <= 0) throw ERR.NUM
      return Math.log(v)
    }
  },
  {
    name: 'LOG',
    sig: 'LOG(number, [base])',
    desc: 'Returns the logarithm of a number to the base you specify.',
    fn: ([x, b]) => {
      const v = num(x)
      const base = numOr(b, 10)
      if (v <= 0 || base <= 0) throw ERR.NUM
      if (base === 1) throw ERR.DIV0
      return base === 10 ? Math.log10(v) : Math.log(v) / Math.log(base)
    }
  },
  {
    name: 'LOG10',
    sig: 'LOG10(number)',
    desc: 'Returns the base-10 logarithm of a number.',
    fn: ([x]) => {
      const v = num(x)
      if (v <= 0) throw ERR.NUM
      return Math.log10(v)
    }
  },
  { name: 'PI', sig: 'PI()', desc: 'Returns the value of Pi, 3.14159265358979, accurate to 15 digits.', fn: () => Math.PI },
  {
    name: 'RAND',
    sig: 'RAND()',
    desc: 'Returns a random number greater than or equal to 0 and less than 1, evenly distributed (changes on recalculation).',
    volatile: true,
    fn: (_a, ctx) => ctx.host.random()
  },
  {
    name: 'RANDBETWEEN',
    sig: 'RANDBETWEEN(bottom, top)',
    kinds: 'x',
    desc: 'Returns a random number between the numbers you specify.',
    volatile: true,
    fn: ([a, b], ctx) => {
      const lo = Math.ceil(num(a))
      const hi = Math.floor(num(b))
      if (lo > hi) throw ERR.NUM
      return lo + Math.floor(ctx.host.random() * (hi - lo + 1))
    }
  },
  {
    name: 'FACT',
    sig: 'FACT(number)',
    desc: 'Returns the factorial of a number, equal to 1*2*3*...* Number.',
    fn: ([x]) => {
      const n = Math.trunc(num(x))
      if (n < 0) throw ERR.NUM
      return check(factorial(n))
    }
  },
  {
    name: 'FACTDOUBLE',
    sig: 'FACTDOUBLE(number)',
    kinds: 'x',
    desc: 'Returns the double factorial of a number.',
    fn: ([x]) => {
      const n = Math.trunc(num(x))
      if (n < -1) throw ERR.NUM
      let r = 1
      for (let i = n; i > 1; i -= 2) r *= i
      return check(r)
    }
  },
  {
    name: 'COMBIN',
    sig: 'COMBIN(number, number_chosen)',
    desc: 'Returns the number of combinations for a given number of items.',
    fn: ([a, b]) => {
      const n = Math.trunc(num(a))
      const k = Math.trunc(num(b))
      if (n < 0 || k < 0 || k > n) throw ERR.NUM
      return check(combin(n, k))
    }
  },
  {
    name: 'COMBINA',
    sig: 'COMBINA(number, number_chosen)',
    desc: 'Returns the number of combinations with repetitions for a given number of items.',
    fn: ([a, b]) => {
      const n = Math.trunc(num(a))
      const k = Math.trunc(num(b))
      if (n < 0 || k < 0) throw ERR.NUM
      if (k === 0) return 1
      if (n === 0) throw ERR.NUM
      return check(combin(n + k - 1, k))
    }
  },
  {
    name: 'GCD',
    sig: 'GCD(number1, [number2], ...)',
    desc: 'Returns the greatest common divisor.',
    kinds: 'z',
    fn: (args, ctx) => {
      const xs = addInNumbers(args, ctx).map((x) => {
        if (x < 0) throw ERR.NUM
        return Math.trunc(x)
      })
      return xs.reduce((a, b) => gcd2(a, b), 0)
    }
  },
  {
    name: 'LCM',
    sig: 'LCM(number1, [number2], ...)',
    desc: 'Returns the least common multiple.',
    kinds: 'z',
    fn: (args, ctx) => {
      const xs = addInNumbers(args, ctx).map((x) => {
        if (x < 0) throw ERR.NUM
        return Math.trunc(x)
      })
      if (xs.some((x) => x === 0)) return 0
      return check(xs.reduce((a, b) => (a * b) / gcd2(a, b), 1))
    }
  },
  {
    name: 'CEILING',
    sig: 'CEILING(number, significance)',
    desc: 'Rounds a number up, to the nearest multiple of significance.',
    fn: ([a, b]) => {
      const x = num(a)
      const s = num(b)
      if (s === 0) return 0
      if (x > 0 && s < 0) throw ERR.NUM
      return clean(Math.ceil(snap(x / s)) * s)
    }
  },
  {
    name: 'CEILING.MATH',
    sig: 'CEILING.MATH(number, [significance], [mode])',
    kinds: 'vov',
    desc: 'Rounds a number up, to the nearest integer or to the nearest multiple of significance.',
    fn: ([a, b, m]) => clean(ceilingMath(num(a), numOr(b, 1), numOr(m, 0)))
  },
  {
    name: 'CEILING.PRECISE',
    sig: 'CEILING.PRECISE(number, [significance])',
    kinds: 'vo',
    desc: 'Rounds a number up to the nearest integer or to the nearest multiple of significance, regardless of sign.',
    fn: ([a, b]) => clean(ceilingMath(num(a), numOr(b, 1), 0))
  },
  {
    name: 'ISO.CEILING',
    sig: 'ISO.CEILING(number, [significance])',
    kinds: 'vo',
    desc: 'Rounds a number up, to the nearest integer or to the nearest multiple of significance.',
    fn: ([a, b]) => clean(ceilingMath(num(a), numOr(b, 1), 0))
  },
  {
    name: 'FLOOR',
    sig: 'FLOOR(number, significance)',
    desc: 'Rounds a number down, toward zero, to the nearest multiple of significance.',
    fn: ([a, b]) => {
      const x = num(a)
      const s = num(b)
      if (s === 0) return x === 0 ? 0 : (() => { throw ERR.DIV0 })()
      if (x > 0 && s < 0) throw ERR.NUM
      return clean(Math.floor(snap(x / s)) * s)
    }
  },
  {
    name: 'FLOOR.MATH',
    sig: 'FLOOR.MATH(number, [significance], [mode])',
    kinds: 'vov',
    desc: 'Rounds a number down, to the nearest integer or to the nearest multiple of significance.',
    fn: ([a, b, m]) => clean(floorMath(num(a), numOr(b, 1), numOr(m, 0)))
  },
  {
    name: 'FLOOR.PRECISE',
    sig: 'FLOOR.PRECISE(number, [significance])',
    kinds: 'vo',
    desc: 'Rounds a number down to the nearest integer or to the nearest multiple of significance, regardless of sign.',
    fn: ([a, b]) => clean(floorMath(num(a), numOr(b, 1), 0))
  },
  {
    name: 'MROUND',
    sig: 'MROUND(number, multiple)',
    kinds: 'x',
    desc: 'Returns a number rounded to the desired multiple.',
    fn: ([a, b]) => {
      const x = num(a)
      const m = num(b)
      if (m === 0) return 0
      if ((x > 0 && m < 0) || (x < 0 && m > 0)) throw ERR.NUM
      return Math.floor(x / m + 0.5) * m
    }
  },
  {
    name: 'EVEN',
    sig: 'EVEN(number)',
    desc: 'Rounds a number up to the nearest even integer.',
    fn: ([a]) => {
      const x = num(a)
      const r = Math.ceil(snap(Math.abs(x) / 2)) * 2
      return x < 0 ? -r : r
    }
  },
  {
    name: 'ODD',
    sig: 'ODD(number)',
    desc: 'Rounds a number up to the nearest odd integer.',
    fn: ([a]) => {
      const x = num(a)
      let r = Math.ceil(snap(Math.abs(x)))
      if (r % 2 === 0) r += 1
      return x < 0 ? -r : r
    }
  },
  { name: 'SIGN', sig: 'SIGN(number)', desc: 'Returns the sign of a number: 1 if positive, zero if zero, -1 if negative.', fn: ([x]) => Math.sign(num(x)) },
  {
    name: 'QUOTIENT',
    sig: 'QUOTIENT(numerator, denominator)',
    kinds: 'x',
    desc: 'Returns the integer portion of a division.',
    fn: ([a, b]) => {
      const d = num(b)
      if (d === 0) throw ERR.DIV0
      return Math.trunc(snap(num(a) / d))
    }
  },
  { name: 'DEGREES', sig: 'DEGREES(angle)', desc: 'Converts radians to degrees.', fn: ([x]) => (num(x) * 180) / Math.PI },
  { name: 'RADIANS', sig: 'RADIANS(angle)', desc: 'Converts degrees to radians.', fn: ([x]) => (num(x) * Math.PI) / 180 },
  trig('SIN', 'Returns the sine of an angle.', Math.sin, inRange),
  trig('COS', 'Returns the cosine of an angle.', Math.cos, inRange),
  trig('TAN', 'Returns the tangent of an angle.', Math.tan, inRange),
  trig('ASIN', 'Returns the arcsine of a number in radians, in the range -Pi/2 to Pi/2.', Math.asin, (x) => x >= -1 && x <= 1),
  trig('ACOS', 'Returns the arccosine of a number, in radians in the range 0 to Pi.', Math.acos, (x) => x >= -1 && x <= 1),
  trig('ATAN', 'Returns the arctangent of a number in radians, in the range -Pi/2 to Pi/2.', Math.atan),
  trig('SINH', 'Returns the hyperbolic sine of a number.', Math.sinh),
  trig('COSH', 'Returns the hyperbolic cosine of a number.', Math.cosh),
  trig('TANH', 'Returns the hyperbolic tangent of a number.', Math.tanh),
  trig('ASINH', 'Returns the inverse hyperbolic sine of a number.', Math.asinh),
  trig('ACOSH', 'Returns the inverse hyperbolic cosine of a number.', Math.acosh, (x) => x >= 1),
  trig('ATANH', 'Returns the inverse hyperbolic tangent of a number.', Math.atanh, (x) => x > -1 && x < 1),
  trig('ACOT', 'Returns the arccotangent of a number.', (x) => Math.PI / 2 - Math.atan(x)),
  trig('ACOTH', 'Returns the inverse hyperbolic cotangent of a number.', (x) => 0.5 * Math.log((x + 1) / (x - 1)), (x) => Math.abs(x) > 1),
  recip('COT', 'Returns the cotangent of an angle.', limited(Math.tan)),
  recip('COTH', 'Returns the hyperbolic cotangent of a number.', Math.tanh),
  recip('CSC', 'Returns the cosecant of an angle.', limited(Math.sin)),
  recip('CSCH', 'Returns the hyperbolic cosecant of an angle.', Math.sinh),
  recip('SEC', 'Returns the secant of an angle.', limited(Math.cos)),
  recip('SECH', 'Returns the hyperbolic secant of an angle.', Math.cosh),
  {
    name: 'ATAN2',
    sig: 'ATAN2(x_num, y_num)',
    desc: 'Returns the arctangent of the specified x- and y- coordinates, in radians between -Pi and Pi, excluding -Pi.',
    fn: ([a, b]) => {
      const x = num(a)
      const y = num(b)
      if (x === 0 && y === 0) throw ERR.DIV0
      return Math.atan2(y, x)
    }
  },
  {
    name: 'SUBTOTAL',
    sig: 'SUBTOTAL(function_num, ref1, [ref2], ...)',
    desc: 'Returns a subtotal in a list or database.',
    kinds: 'va',
    usesHidden: true,
    fn: ([f, ...refs], ctx) => {
      const fnNum = Math.trunc(num(f))
      const base = fnNum > 100 ? fnNum - 100 : fnNum
      if (base < 1 || base > 11) throw ERR.VALUE
      // 1-11 ignore rows hidden by a filter; 101-111 ignore all hidden rows
      const opts: CollectOpts = { skipSubtotals: true, skipRow: fnNum > 100 ? hiddenRow(ctx) : filteredRow(ctx) }
      if (base === 3) return countA(refs, ctx, opts)
      const xs = collectNumbers(refs, ctx, base === 2 ? { ...opts, ignoreErrors: true } : opts)
      return check(aggregateBy(base, xs))
    }
  },
  {
    name: 'AGGREGATE',
    sig: 'AGGREGATE(function_num, options, ref1, [ref2], ...)',
    desc: 'Returns an aggregate in a list or database, with options to ignore hidden rows and error values.',
    kinds: 'vvb',
    usesHidden: true,
    fn: ([f, o, ...refs], ctx): Value => {
      const fnNum = Math.trunc(num(f))
      const opt = o === null || o === undefined ? 0 : Math.trunc(num(o))
      if (fnNum < 1 || fnNum > 19 || opt < 0 || opt > 7) throw ERR.VALUE
      const opts: CollectOpts = {
        skipSubtotals: opt <= 3,
        skipRow: opt === 1 || opt === 3 || opt === 5 || opt === 7 ? hiddenRow(ctx) : undefined,
        ignoreErrors: opt === 2 || opt === 3 || opt === 6 || opt === 7
      }
      if (fnNum >= 14) {
        if (refs.length < 2) throw ERR.VALUE
        if (refs[0] === undefined || refs.length > 2) throw ERR.VALUE
        const list = refs[1] ?? null
        if (list instanceof RefValue ? !isCell(list) : false) throw ERR.VALUE
        if (isErr(refs[0])) throw refs[0]
        // One value of its own is no list
        const values = refs[0] instanceof RefValue || refs[0] instanceof Matrix ? collectNumbers([refs[0]], ctx, opts) : []
        const of = (v: Scalar): Scalar => {
          try {
            return check(aggregateBy(fnNum, values, num(v)))
          } catch (e) {
            if (isErr(e)) return e
            throw e
          }
        }
        if (list instanceof Matrix) return list.map(of)
        return of(ctx.scalar(list))
      }
      const wrong = refs.find((x) => !(x instanceof RefValue))
      if (refs.some((x) => !(x instanceof RefValue))) throw isErr(wrong) ? wrong : ERR.VALUE
      if (fnNum === 3) return countA(refs, ctx, opts)
      return check(aggregateBy(fnNum, collectNumbers(refs, ctx, fnNum === 2 ? { ...opts, ignoreErrors: true } : opts)))
    }
  },
  {
    name: 'MULTINOMIAL',
    sig: 'MULTINOMIAL(number1, [number2], ...)',
    desc: 'Returns the multinomial of a set of numbers.',
    kinds: 'z',
    fn: (args, ctx) => {
      const xs = addInNumbers(args, ctx).map((x) => {
        if (x < 0) throw ERR.NUM
        return Math.trunc(x)
      })
      const total = xs.reduce((a, b) => a + b, 0)
      if (total > 170) throw ERR.NUM
      let lg = gammaln(total + 1)
      for (const x of xs) lg -= gammaln(x + 1)
      return Math.round(Math.exp(lg))
    }
  },
  {
    name: 'SERIESSUM',
    sig: 'SERIESSUM(x, n, m, coefficients)',
    desc: 'Returns the sum of a power series based on the formula.',
    kinds: 'xxxz',
    fn: ([x, n, m, coefs], ctx) => {
      const xv = num(x)
      const nv = num(n)
      const mv = num(m)
      if (xv === 0) throw ERR.NUM
      const cs = ctx.matrix(coefs).data
      const wrong = cs.find(isErr)
      if (wrong) return wrong
      let s = 0
      cs.forEach((c, i) => {
        if (c === null) return
        if (typeof c !== 'number') throw ERR.VALUE
        s += c * Math.pow(xv, nv + i * mv)
      })
      return check(s)
    }
  },
  {
    name: 'ROMAN',
    sig: 'ROMAN(number, [form])',
    desc: 'Converts an arabic numeral to roman, as text.',
    fn: ([x, f]) => {
      const n = Math.trunc(num(x))
      const form = f === false ? 4 : f === true ? 0 : intOr(f, 0)
      if (n < 0 || n > 3999 || form < 0 || form > 4) throw ERR.VALUE
      return toRoman(n, form)
    }
  },
  {
    name: 'ARABIC',
    sig: 'ARABIC(text)',
    desc: 'Converts a Roman numeral to Arabic.',
    fn: ([t]) => {
      let s = str(t).trim().toUpperCase()
      let neg = false
      if (s.startsWith('-')) {
        neg = true
        s = s.slice(1)
      }
      const val: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 }
      let total = 0
      for (let i = 0; i < s.length; i++) {
        const v = val[s[i]]
        if (v === undefined) throw ERR.VALUE
        const nx = val[s[i + 1]] ?? 0
        total += v < nx ? -v : v
      }
      return neg ? -total : total
    }
  },
  {
    name: 'BASE',
    sig: 'BASE(number, radix, [min_length])',
    desc: 'Converts a number into a text representation with the given radix (base).',
    fn: ([x, r, l]) => {
      const n = Math.trunc(num(x))
      const radix = Math.trunc(num(r))
      const len = intOr(l, 0)
      if (n < 0 || n >= 2 ** 53 || radix < 2 || radix > 36 || len < 0 || len > 255) throw ERR.NUM
      return n.toString(radix).toUpperCase().padStart(len, '0')
    }
  },
  {
    name: 'DECIMAL',
    sig: 'DECIMAL(number, radix)',
    desc: 'Converts a text representation of a number in a given base into a decimal number.',
    fn: ([t, r]) => {
      const s = str(t).trim()
      const radix = Math.trunc(num(r))
      if (radix < 2 || radix > 36 || s.length > 255) throw ERR.NUM
      const digits = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ'.slice(0, radix)
      let v = 0
      for (const ch of s.toUpperCase()) {
        const d = digits.indexOf(ch)
        if (d < 0) throw ERR.NUM
        v = v * radix + d
      }
      return v
    }
  },
  {
    name: 'MMULT',
    sig: 'MMULT(array1, array2)',
    desc: 'Returns the matrix product of two arrays, an array with the same number of rows as array1 and columns as array2.',
    kinds: 'a',
    fn: ([a, b], ctx) => {
      const x = matrixNumbers(a, ctx)
      const y = matrixNumbers(b, ctx)
      if (x.cols !== y.rows) throw ERR.VALUE
      return Matrix.build(x.rows, y.cols, (r, c) => {
        let s = 0
        for (let k = 0; k < x.cols; k++) s += (x.get(r, k) as number) * (y.get(k, c) as number)
        return s
      })
    }
  },
  {
    name: 'MDETERM',
    sig: 'MDETERM(array)',
    desc: 'Returns the matrix determinant of an array.',
    kinds: 'a',
    fn: ([a], ctx) => {
      const m = matrixNumbers(a, ctx)
      if (m.rows !== m.cols) throw ERR.VALUE
      return det(m.toRows() as number[][])
    }
  },
  {
    name: 'MINVERSE',
    sig: 'MINVERSE(array)',
    desc: 'Returns the inverse matrix for the matrix stored in an array.',
    kinds: 'a',
    fn: ([a], ctx) => {
      const m = matrixNumbers(a, ctx)
      if (m.rows !== m.cols) throw ERR.VALUE
      const inv = invertMatrix(m.toRows() as number[][])
      if (!inv) throw ERR.NUM
      return Matrix.fromRows(inv)
    }
  },
  {
    name: 'MUNIT',
    sig: 'MUNIT(dimension)',
    desc: 'Returns the unit matrix for the specified dimension.',
    fn: ([d]) => {
      const n = int(d)
      if (n < 1) throw ERR.VALUE
      return Matrix.build(n, n, (r, c) => (r === c ? 1 : 0))
    }
  },
  {
    name: 'SEQUENCE',
    kinds: 'o',
    sig: 'SEQUENCE(rows, [columns], [start], [step])',
    desc: 'Generates a list of sequential numbers in an array, such as 1, 2, 3, 4.',
    fn: ([r, c, s, st]) => {
      const R = Math.trunc(numOr(r, 1))
      const Cc = Math.trunc(numOr(c, 1))
      const start = numOr(s, 1)
      const step = numOr(st, 1)
      if (R < 0 || Cc < 0) throw ERR.VALUE
      if (R === 0 || Cc === 0) throw ERR.CALC
      if (R * Cc > 1_048_576 * 16) throw ERR.NUM
      return Matrix.build(R, Cc, (i, j) => start + (i * Cc + j) * step)
    }
  },
  {
    name: 'RANDARRAY',
    sig: 'RANDARRAY([rows], [columns], [min], [max], [whole_number])',
    desc: 'Returns an array of random numbers.',
    volatile: true,
    fn: ([r, c, mn, mx, w], ctx) => {
      const R = Math.trunc(r === undefined || r === null ? 1 : num(r))
      const Cc = Math.trunc(c === undefined || c === null ? 1 : num(c))
      const lo = mn === undefined || mn === null ? 0 : num(mn)
      const hi = mx === undefined || mx === null ? 1 : num(mx)
      const whole = w === undefined || w === null ? false : !!num(w)
      if (R < 1 || Cc < 1) throw ERR.CALC
      if (lo > hi) throw ERR.VALUE
      return Matrix.build(R, Cc, () => {
        const u = ctx.host.random()
        if (whole) {
          const a = Math.ceil(lo)
          const b = Math.floor(hi)
          return a + Math.floor(u * (b - a + 1))
        }
        return lo + u * (hi - lo)
      })
    }
  }
])

export { aggregateBy }
void RefValue

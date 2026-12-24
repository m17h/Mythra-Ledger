/** Financial functions. */
import type { Ctx } from '../evaluator'
import { define } from './registry'
import { ERR, isErr, arrayNumbers, check, collectNumbers, flatten, num, numOr, type Scalar, type Value } from './helpers'
import { addMonths, daysInMonth, partsOf, yearFrac } from './datetime'
import { dateToSerial } from '../../model/dates'

const C = 'Financial'

// ---------------------------------------------------------------------------
// Time value of money
// ---------------------------------------------------------------------------

export function fvCalc(rate: number, nper: number, pmt: number, pv: number, type: number): number {
  if (rate === 0) return -(pv + pmt * nper)
  const f = Math.pow(1 + rate, nper)
  return -(pv * f + (pmt * (1 + rate * type) * (f - 1)) / rate)
}

export function pvCalc(rate: number, nper: number, pmt: number, fv: number, type: number): number {
  if (rate === 0) return -(fv + pmt * nper)
  if (rate === -1) throw ERR.DIV0
  const f = Math.pow(1 + rate, nper)
  return -(fv + (pmt * (1 + rate * type) * (f - 1)) / rate) / f
}

export function pmtCalc(rate: number, nper: number, pv: number, fv: number, type: number): number {
  if (nper === 0 || rate === -1) throw ERR.NUM
  if (rate === 0) return -(pv + fv) / nper
  const f = Math.pow(1 + rate, nper)
  if (f === Infinity) return (-pv * rate) / (1 + rate * type)
  return (-(pv * f + fv) * rate) / ((1 + rate * type) * (f - 1))
}

function ipmtCalc(rate: number, per: number, nper: number, pv: number, fv: number, type: number): number {
  const pmt = pmtCalc(rate, nper, pv, fv, type)
  if (per === 1) return type === 1 ? 0 : -pv * rate
  if (Math.pow(1 + rate, nper) > 1e12) {
    // From the payments left: the balance as the difference of two huge numbers would be noise.
    const v = Math.pow(1 + rate, -(nper - per + 1))
    return pmt * (1 - v) + (rate * fv * v) / (type === 1 ? 1 + rate : 1)
  }
  return (type === 1 ? fvCalc(rate, per - 2, pmt, pv + pmt, 0) : fvCalc(rate, per - 1, pmt, pv, 0)) * rate
}

/** The principal in a payment of a loan that is paid back to 0. */
function principal(rate: number, per: number, nper: number, pmt: number, type: number): number {
  if (type === 1 && per === 1) return pmt
  return pmt / Math.pow(1 + rate, nper - per + 1)
}

function typeArg(t: Scalar | undefined): number {
  return numOr(t, 0) !== 0 ? 1 : 0
}

/**
 * Newton's method on the future value, as in Excel: where it leaves the possible rates there is no
 * answer, even if a rate exists.
 */
function rateSolve(nper: number, pmt: number, pv: number, fv: number, type: number, guess: number): number {
  if (guess <= -1) throw ERR.VALUE
  const f = (r: number) => {
    if (Math.abs(r) < 1e-11) return pv + pmt * nper + fv
    const g = Math.pow(1 + r, nper)
    return pv * g + (pmt * (1 + r * type) * (g - 1)) / r + fv
  }
  let r = guess
  for (let i = 0; i < 100; i++) {
    const h = Math.max(1e-7, Math.abs(r) * 1e-6)
    const next = r - f(r) / ((f(r + h) - f(r - h)) / (2 * h))
    if (!isFinite(next) || next < -1 + 1e-9) break
    if (Math.abs(next - r) < 1e-7) return next
    r = next
  }
  throw ERR.NUM
}

function npv(rate: number, values: number[]): number {
  let s = 0
  for (let i = 0; i < values.length; i++) s += values[i] / Math.pow(1 + rate, i + 1)
  return s
}

function irrSolve(values: number[], guess: number): number {
  if (guess <= -1) throw ERR.VALUE
  if (!values.some((v) => v > 0) || !values.some((v) => v < 0)) throw ERR.NUM
  const f = (r: number) => values.reduce((s, v, i) => s + v / Math.pow(1 + r, i), 0)
  const df = (r: number) => values.reduce((s, v, i) => s - (i * v) / Math.pow(1 + r, i + 1), 0)
  let r = guess
  for (let i = 0; i < 100; i++) {
    const y = f(r)
    const d = df(r)
    if (!isFinite(d) || d === 0) break
    const next = r - y / d
    if (!isFinite(next) || next <= -1) break
    if (Math.abs(next - r) < 1e-12) return next
    r = next
  }
  let lo = -0.9999999
  let hi = 100
  let flo = f(lo)
  if (flo * f(hi) > 0) throw ERR.NUM
  for (let i = 0; i < 500; i++) {
    const mid = (lo + hi) / 2
    const fm = f(mid)
    if (Math.abs(fm) < 1e-12 || hi - lo < 1e-15) return mid
    if (fm * flo < 0) hi = mid
    else {
      lo = mid
      flo = fm
    }
  }
  throw ERR.NUM
}

function xnpv(rate: number, values: number[], dates: number[]): number {
  const d0 = dates[0]
  let s = 0
  for (let i = 0; i < values.length; i++) s += values[i] / Math.pow(1 + rate, (dates[i] - d0) / 365)
  return s
}

function cashflowsWithDates(v: Value, d: Value, ctx: Ctx): { values: number[]; dates: number[] } {
  for (const x of [v, d]) {
    if (isErr(x)) throw x
    if (typeof x === 'string') throw ERR.VALUE
  }
  const vs = flatten(v, ctx)
  const ds = flatten(d, ctx)
  if (vs.length !== ds.length) throw ERR.NUM
  const values: number[] = []
  const dates: number[] = []
  for (let i = 0; i < vs.length; i++) {
    const a = vs[i]
    const b = ds[i]
    if (isErr(a)) throw a
    if (isErr(b)) throw b
    if (typeof a !== 'number') throw ERR.VALUE
    const dd = Math.floor(num(b))
    values.push(a)
    dates.push(dd)
  }
  if (dates.some((x) => x < dates[0])) throw ERR.NUM
  return { values, dates }
}

// ---------------------------------------------------------------------------
// Depreciation
// ---------------------------------------------------------------------------

function ddbPeriod(cost: number, salvage: number, life: number, period: number, factor: number): number {
  const rate = factor / life
  if (rate >= 1) return period <= 1 ? Math.max(0, cost - salvage) : 0
  const value = cost * Math.pow(1 - rate, period - 1)
  return Math.max(0, Math.min(value * rate, value - salvage))
}

/**
 * Depreciation between two moments. As in Excel the periods are counted from the start: a start within a
 * period first takes the part of that period off the value, and what follows is a schedule of its own.
 */
function vdb(cost: number, salvage: number, life: number, start: number, end: number, factor: number, noSwitch: boolean): number {
  if (salvage > cost && noSwitch) return 0
  if (salvage > cost) return start < 1 ? (cost - salvage) * Math.min(1, end) : 0
  const rate = factor / life
  let value = cost
  let sum = 0
  const run = (from: number, to: number) => {
    let line = false
    let amount = 0
    sum = 0
    for (let t = from; t < to; t++) {
      const step = Math.min(1, to - t)
      const left = Math.max(0, value - salvage)
      let dep = Math.min(value * rate, left)
      if (line) dep = amount
      else if (!noSwitch && left / (life - t) > dep) {
        line = true
        dep = amount = left / (life - t)
      }
      dep = Math.min(dep * step, left)
      sum += dep
      value -= dep
    }
  }
  if (start > 0) run(0, start)
  run(start, end)
  return sum
}

// ---------------------------------------------------------------------------
// Securities / coupons
// ---------------------------------------------------------------------------

function freqArg(f: Scalar | undefined): number {
  const v = Math.trunc(num(f))
  if (v !== 1 && v !== 2 && v !== 4) throw ERR.NUM
  return v
}

function basisArg(b: Scalar | undefined): number {
  const v = Math.trunc(numOr(b, 0))
  if (v < 0 || v > 4) throw ERR.NUM
  return v
}

function settleMature(s: Scalar | undefined, m: Scalar | undefined): [number, number] {
  const a = Math.floor(num(s))
  const b = Math.floor(num(m))
  if (a >= b || a < 0) throw ERR.NUM
  return [a, b]
}

/** Settlement and maturity of a Treasury bill, a year apart at most. */
function billDates(s: Scalar | undefined, m: Scalar | undefined): [number, number] {
  const [a, b] = settleMature(s, m)
  if (b > addMonths(a, 12, false)) throw ERR.NUM
  return [a, b]
}

function positive(n: number): number {
  if (n <= 0) throw ERR.NUM
  return n
}

/** A date in the past of a security: not negative. */
function dateArg(d: Scalar | undefined): number {
  const v = Math.floor(num(d))
  if (v < 0) throw ERR.NUM
  return v
}

/** Previous and next coupon dates around settlement. */
function couponDates(settle: number, maturity: number, freq: number): { pcd: number; ncd: number; n: number } {
  const months = 12 / freq
  const mp = partsOf(maturity)
  const eom = mp.day === daysInMonth(mp.year, mp.month)
  let k = 0
  let ncd = maturity
  let pcd = maturity
  for (;;) {
    k++
    const d = eom ? addMonths(maturity, -months * k, true) : couponShift(maturity, -months * k)
    if (d <= settle) {
      pcd = d
      break
    }
    ncd = d
    if (k > 4000) throw ERR.NUM
  }
  return { pcd: Math.max(0, pcd), ncd, n: k }
}

function couponShift(serial: number, months: number): number {
  const p = partsOf(serial)
  const total = p.year * 12 + (p.month - 1) + months
  const y = Math.floor(total / 12)
  const m = (total % 12) + 1
  return dateToSerial(y, m, Math.min(p.day, daysInMonth(y, m)))
}

function days360(a: number, b: number, european: boolean): number {
  const pa = partsOf(a)
  const pb = partsOf(b)
  let d1 = pa.day
  let d2 = pb.day
  if (european) {
    d1 = Math.min(d1, 30)
    d2 = Math.min(d2, 30)
  } else {
    if (d1 === 31 || (pa.month === 2 && d1 === daysInMonth(pa.year, 2))) d1 = 30
    if (d2 === 31 && d1 >= 30) d2 = 30
  }
  return (pb.year - pa.year) * 360 + (pb.month - pa.month) * 30 + (d2 - d1)
}

function coupDays(settle: number, maturity: number, freq: number, basis: number): number {
  if (basis === 1) {
    const { pcd, ncd } = couponDates(settle, maturity, freq)
    return ncd - pcd
  }
  return (basis === 3 ? 365 : 360) / freq
}

function coupDayBS(settle: number, maturity: number, freq: number, basis: number): number {
  const { pcd } = couponDates(settle, maturity, freq)
  if (basis === 0) return days360(pcd, settle, false)
  if (basis === 4) return days360(pcd, settle, true)
  return settle - pcd
}

function coupDaysNC(settle: number, maturity: number, freq: number, basis: number): number {
  const { ncd } = couponDates(settle, maturity, freq)
  if (basis === 0 || basis === 4) return coupDays(settle, maturity, freq, basis) - coupDayBS(settle, maturity, freq, basis)
  return ncd - settle
}

/** Number of coupons; refused when the period began before 1900. */
function coupons(settle: number, maturity: number, freq: number): number {
  const { pcd, n } = couponDates(settle, maturity, freq)
  if (pcd <= 0) throw ERR.NUM
  return n
}

function priceCalc(settle: number, maturity: number, rate: number, yld: number, redemption: number, freq: number, basis: number): number {
  const N = coupons(settle, maturity, freq)
  const E = coupDays(settle, maturity, freq, basis)
  const A = coupDayBS(settle, maturity, freq, basis)
  // (the rest of the period, not COUPDAYSNC, which counts real days for the bases 2 and 3)
  const DSC = E - A
  const coupon = (100 * rate) / freq
  if (N === 1) return (redemption + coupon) / (1 + ((DSC / E) * yld) / freq) - (coupon * A) / E
  let p = redemption / Math.pow(1 + yld / freq, N - 1 + DSC / E)
  for (let k = 1; k <= N; k++) p += coupon / Math.pow(1 + yld / freq, k - 1 + DSC / E)
  return p - (coupon * A) / E
}

function durationCalc(settle: number, maturity: number, coupon: number, yld: number, freq: number, basis: number): number {
  if (settle < 1) throw ERR.NUM
  const N = couponDates(settle, maturity, freq).n
  const E = coupDays(settle, maturity, freq, basis)
  const DSC = E - coupDayBS(settle, maturity, freq, basis)
  const c = (100 * coupon) / freq
  let num1 = 0
  let den = 0
  for (let k = 1; k <= N; k++) {
    const t = k - 1 + DSC / E
    const cf = c + (k === N ? 100 : 0)
    const disc = cf / Math.pow(1 + yld / freq, t)
    num1 += t * disc
    den += disc
  }
  return num1 / den / freq
}

/** The yield (above -freq) at which a price, which falls with it, is `pr`. */
function yieldFor(price: (y: number) => number, pr: number, freq: number): number {
  let lo = -freq * 0.999999
  let hi = 1
  while (price(hi) > pr) {
    hi *= 2
    if (hi > 1e6) throw ERR.NUM
  }
  for (let i = 0; i < 200 && hi - lo > 1e-15 * Math.max(1, Math.abs(lo)); i++) {
    const mid = (lo + hi) / 2
    if (price(mid) > pr) lo = mid
    else hi = mid
  }
  return (lo + hi) / 2
}

interface Period {
  start: number
  end: number
  days: number
}

function daysFor(basis: number, a: number, b: number): number {
  return basis === 0 ? days360(a, b, false) : basis === 4 ? days360(a, b, true) : b - a
}

/**
 * The coupon periods from `from` back to an odd last coupon, or on from it. Excel steps from one date to
 * the next (31 December, 30 June, 30 December) and takes the real length of a period for each basis
 * with real days, also for actual/360 and actual/365.
 */
function periodsAfter(last: number, to: number, freq: number, basis: number): Period[] {
  const real = basis >= 1 && basis <= 3
  const out: Period[] = []
  for (let start = last; start < to; ) {
    const end = couponShift(start, 12 / freq)
    out.push({ start, end, days: real ? end - start : 360 / freq })
    start = end
    if (out.length > 4000) throw ERR.NUM
  }
  return out
}

/** The coupon periods before a first coupon date, back to the one with the issue date. Coupons at the end of a month stay there. */
function periodsBefore(first: number, issue: number, freq: number, basis: number): Period[] {
  const months = 12 / freq
  const p = partsOf(first)
  const eom = p.day === daysInMonth(p.year, p.month)
  const out: Period[] = []
  for (let k = 1, end = first; end > issue; k++) {
    const start = eom ? addMonths(first, -months * k, true) : couponShift(first, -months * k)
    out.unshift({ start, end, days: basis === 1 ? end - start : (basis === 3 ? 365 : 360) / freq })
    end = start
    if (k > 4000) throw ERR.NUM
  }
  return out
}

/** The part of coupon periods that lies between two dates, in periods. */
function partOf(periods: Period[], from: number, to: number, basis: number): number {
  let s = 0
  for (const p of periods) {
    if (p.start >= from && p.end <= to) s += 1
    else if (p.start < to && p.end > from) s += daysFor(basis, Math.max(from, p.start), Math.min(to, p.end)) / p.days
  }
  return s
}

/** Price of a security whose first coupon period is short or long. */
function oddFirst(settle: number, maturity: number, issue: number, first: number, rate: number, yld: number, red: number, freq: number, basis: number): number {
  const c = (100 * rate) / freq
  const v = 1 / (1 + yld / freq)
  const N = couponDates(first, maturity, freq).n + 1
  const q = periodsBefore(first, issue, freq, basis)
  // Periods from settlement to the first coupon.
  const t = partOf(q, settle, first, basis)
  let p = red * Math.pow(v, N - 1 + t) + c * partOf(q, issue, first, basis) * Math.pow(v, t)
  for (let k = 1; k < N; k++) p += c * Math.pow(v, k + t)
  return p - c * partOf(q, issue, settle, basis)
}

/**
 * The interest of ACCRINT, in coupon periods. Excel counts the part before the first interest date
 * and the part after it differently for each basis, and without `calc_method` only one whole period
 * before the first interest date (its answers, checked with 150 cases).
 */
function accrued(issue: number, first: number, settle: number, freq: number, basis: number, all: boolean): number {
  const months = 12 / freq
  const p = partsOf(first)
  const eom = p.day === daysInMonth(p.year, p.month)
  const at = (k: number) => (eom ? addMonths(first, months * k, true) : couponShift(first, months * k))
  const lengthOf = (a: number, b: number) => (basis === 1 ? b - a : (basis === 3 ? 365 : 360) / freq)
  let k = 0
  while (at(-(k + 1)) >= issue) k++
  const start = at(-k)
  if (at(-(k + 1)) < 0 && start > issue) throw ERR.NUM
  const head = daysFor(basis, issue, start) / lengthOf(eom ? at(-(k + 1)) : couponShift(start, -months), start)
  const length = lengthOf(at(-1), first)
  const real = basis === 2 || basis === 3
  const early = settle < first

  if (first <= issue) {
    const upTo = (d: number) => {
      let j = 0
      while (at(j + 1) <= d) j++
      return j + daysFor(basis, at(j), d) / length
    }
    return upTo(settle) - upTo(issue)
  }

  let whole = k
  if (real && (!all || early)) whole = !all && k > 1 ? (first - at(-1)) / length : basis === 2 && all && k > 1 ? k : (first - start) / length
  else if (!all && k > 1) whole = 1

  let rest: number
  if (early) {
    if (basis === 1 || basis === 3 || (basis === 2 && !all)) rest = (settle - first) / length
    else {
      let j = 0
      while (at(-(j + 1)) > settle) j++
      rest = -(j + daysFor(basis, settle, at(-j)) / length)
    }
  } else if (!all && basis >= 1 && basis <= 3) rest = (settle - first) / length
  else {
    let j = 0
    while (at(j + 1) <= settle) j++
    rest = j + daysFor(basis, at(j), settle) / length
  }
  return head + whole + rest
}

/** Coupon periods of a security whose last period is odd: all, up to settlement and from there, in periods. */
function oddLast(settle: number, maturity: number, last: number, freq: number, basis: number): { all: number; before: number; after: number } {
  const q = periodsAfter(last, maturity, freq, basis)
  return { all: partOf(q, last, maturity, basis), before: partOf(q, last, settle, basis), after: partOf(q, settle, maturity, basis) }
}

define(C, [
  {
    name: 'PMT',
    sig: 'PMT(rate, nper, pv, [fv], [type])',
    desc: 'Calculates the payment for a loan based on constant payments and a constant interest rate.',
    fn: ([r, n, p, f, t]) => check(pmtCalc(num(r), num(n), num(p), numOr(f, 0), typeArg(t)))
  },
  {
    name: 'PV',
    sig: 'PV(rate, nper, pmt, [fv], [type])',
    desc: 'Returns the present value of an investment: the total amount that a series of future payments is worth now.',
    fn: ([r, n, p, f, t]) => check(pvCalc(num(r), num(n), num(p), numOr(f, 0), typeArg(t)))
  },
  {
    name: 'FV',
    sig: 'FV(rate, nper, pmt, [pv], [type])',
    desc: 'Returns the future value of an investment based on periodic, constant payments and a constant interest rate.',
    fn: ([r, n, p, v, t]) => check(fvCalc(num(r), num(n), num(p), numOr(v, 0), typeArg(t)))
  },
  {
    name: 'NPER',
    sig: 'NPER(rate, pmt, pv, [fv], [type])',
    desc: 'Returns the number of periods for an investment based on periodic, constant payments and a constant interest rate.',
    fn: ([r, p, v, f, t]) => {
      const rate = num(r)
      const pmt = num(p)
      const pv = num(v)
      const fv = numOr(f, 0)
      const type = typeArg(t)
      if (rate === 0) {
        if (pmt === 0) throw ERR.NUM
        return -(pv + fv) / pmt
      }
      if (rate <= -1) throw ERR.NUM
      const a = pmt * (1 + rate * type) - fv * rate
      const b = pmt * (1 + rate * type) + pv * rate
      if (a / b <= 0) throw ERR.NUM
      return check(Math.log(a / b) / Math.log(1 + rate))
    }
  },
  {
    name: 'RATE',
    sig: 'RATE(nper, pmt, pv, [fv], [type], [guess])',
    desc: 'Returns the interest rate per period of a loan or an investment.',
    fn: ([n, p, v, f, t, g]) => rateSolve(num(n), num(p), num(v), numOr(f, 0), typeArg(t), numOr(g, 0.1))
  },
  {
    name: 'IPMT',
    sig: 'IPMT(rate, per, nper, pv, [fv], [type])',
    desc: 'Returns the interest payment for a given period for an investment, based on periodic, constant payments and a constant interest rate.',
    fn: ([r, pe, n, v, f, t]) => {
      const per = num(pe)
      const nper = num(n)
      if (per < 1 || per > nper) throw ERR.NUM
      return check(ipmtCalc(num(r), per, nper, num(v), numOr(f, 0), typeArg(t)))
    }
  },
  {
    name: 'PPMT',
    sig: 'PPMT(rate, per, nper, pv, [fv], [type])',
    desc: 'Returns the payment on the principal for a given investment based on periodic, constant payments and a constant interest rate.',
    fn: ([r, pe, n, v, f, t]) => {
      const rate = num(r)
      const per = num(pe)
      const nper = num(n)
      const pv = num(v)
      const fv = numOr(f, 0)
      const type = typeArg(t)
      if (per < 1 || per > nper) throw ERR.NUM
      return check(pmtCalc(rate, nper, pv, fv, type) - ipmtCalc(rate, per, nper, pv, fv, type))
    }
  },
  {
    name: 'CUMIPMT',
    sig: 'CUMIPMT(rate, nper, pv, start_period, end_period, type)',
    kinds: 'x',
    desc: 'Returns the cumulative interest paid between two periods.',
    fn: ([r, n, v, s, e, t]) => {
      const rate = num(r)
      const nper = num(n)
      const pv = num(v)
      const start = Math.ceil(num(s))
      const end = Math.trunc(num(e))
      const type = num(t)
      if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start || end > nper || (type !== 0 && type !== 1)) throw ERR.NUM
      const pmt = pmtCalc(rate, nper, pv, 0, type)
      let sum = 0
      for (let p = start; p <= end; p++) sum += pmt - principal(rate, p, nper, pmt, type)
      return sum
    }
  },
  {
    name: 'CUMPRINC',
    sig: 'CUMPRINC(rate, nper, pv, start_period, end_period, type)',
    kinds: 'x',
    desc: 'Returns the cumulative principal paid on a loan between two periods.',
    fn: ([r, n, v, s, e, t]) => {
      const rate = num(r)
      const nper = num(n)
      const pv = num(v)
      const start = Math.ceil(num(s))
      const end = Math.trunc(num(e))
      const type = num(t)
      if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start || end > nper || (type !== 0 && type !== 1)) throw ERR.NUM
      const pmt = pmtCalc(rate, nper, pv, 0, type)
      let sum = 0
      for (let p = start; p <= end; p++) sum += principal(rate, p, nper, pmt, type)
      return sum
    }
  },
  {
    name: 'NPV',
    sig: 'NPV(rate, value1, [value2], ...)',
    desc: 'Returns the net present value of an investment based on a discount rate and a series of future payments (negative values) and income (positive values).',
    kinds: 'va',
    fn: ([r, ...vals], ctx) => {
      const rate = num(r)
      if (rate === -1) throw ERR.DIV0
      return check(npv(rate, collectNumbers(vals, ctx)))
    }
  },
  {
    name: 'XNPV',
    sig: 'XNPV(rate, values, dates)',
    desc: 'Returns the net present value for a schedule of cash flows.',
    kinds: 'xz',
    fn: ([r, v, d], ctx) => {
      const { values, dates } = cashflowsWithDates(v, d, ctx)
      const rate = num(r)
      if (rate <= 0) throw ERR.NUM
      return check(xnpv(rate, values, dates))
    }
  },
  {
    name: 'IRR',
    sig: 'IRR(values, [guess])',
    desc: 'Returns the internal rate of return for a series of cash flows.',
    kinds: 'av',
    fn: ([v, g], ctx) => {
      if (typeof v === 'string') throw ERR.NUM
      if (v === null || v === undefined) throw ERR.VALUE
      if (!isErr(v) && flatten(v, ctx).some(isErr)) throw ERR.VALUE
      return irrSolve(arrayNumbers(v, ctx), numOr(g, 0.1))
    }
  },
  {
    name: 'XIRR',
    sig: 'XIRR(values, dates, [guess])',
    desc: 'Returns the internal rate of return for a schedule of cash flows.',
    kinds: 'zzy',
    fn: ([v, d, g], ctx) => {
      const { values, dates } = cashflowsWithDates(v, d, ctx)
      if (!values.some((x) => x > 0) || !values.some((x) => x < 0)) throw ERR.NUM
      const f = (r: number) => xnpv(r, values, dates)
      let r = numOr(g, 0.1)
      if (r <= -1) throw ERR.NUM
      for (let i = 0; i < 100; i++) {
        const y = f(r)
        const h = 1e-7
        const dd = (f(r + h) - f(r - h)) / (2 * h)
        if (!isFinite(dd) || dd === 0) break
        const next = r - y / dd
        if (!isFinite(next) || next <= -1) break
        if (Math.abs(next - r) < 1e-12) return next
        r = next
      }
      let lo = -0.9999999
      let hi = 100
      let flo = f(lo)
      if (flo * f(hi) > 0) throw ERR.NUM
      for (let i = 0; i < 500; i++) {
        const mid = (lo + hi) / 2
        const fm = f(mid)
        if (Math.abs(fm) < 1e-10 || hi - lo < 1e-15) return mid
        if (fm * flo < 0) hi = mid
        else {
          lo = mid
          flo = fm
        }
      }
      throw ERR.NUM
    }
  },
  {
    name: 'MIRR',
    sig: 'MIRR(values, finance_rate, reinvest_rate)',
    desc: 'Returns the internal rate of return for a series of periodic cash flows, considering both cost of investment and interest on reinvestment of cash.',
    kinds: 'avv',
    fn: ([v, fr, rr], ctx) => {
      if (typeof v === 'string') throw ERR.DIV0
      if (v === null || v === undefined) throw ERR.VALUE
      const values = arrayNumbers(v, ctx)
      const frate = num(fr)
      const rrate = num(rr)
      const n = values.length
      if (rrate === -1) throw ERR.DIV0
      const pos = values.map((x) => (x > 0 ? x : 0))
      const npvNeg = values.reduce((sum, x, i) => (x < 0 ? sum + x / Math.pow(1 + frate, i) : sum), 0)
      const fvPos = npv(rrate, pos) * Math.pow(1 + rrate, n)
      if (npvNeg === 0 || fvPos === 0) throw ERR.DIV0
      return check(Math.pow(-fvPos / npvNeg, 1 / (n - 1)) - 1)
    }
  },
  {
    name: 'SLN',
    sig: 'SLN(cost, salvage, life)',
    desc: 'Returns the straight-line depreciation of an asset for one period.',
    fn: ([c, s, l]) => {
      const life = num(l)
      if (life === 0) throw ERR.DIV0
      return (num(c) - num(s)) / life
    }
  },
  {
    name: 'SYD',
    sig: 'SYD(cost, salvage, life, per)',
    desc: "Returns the sum-of-years' digits depreciation of an asset for a specified period.",
    fn: ([c, s, l, p]) => {
      const life = num(l)
      const per = num(p)
      if (life <= 0 || per <= 0 || per > life || num(s) < 0) throw ERR.NUM
      return ((num(c) - num(s)) * (life - per + 1) * 2) / (life * (life + 1))
    }
  },
  {
    name: 'DB',
    sig: 'DB(cost, salvage, life, period, [month])',
    desc: 'Returns the depreciation of an asset for a specified period using the fixed-declining balance method.',
    fn: ([c, s, l, p, m]) => {
      const cost = num(c)
      const salvage = num(s)
      const life = num(l)
      const period = Math.trunc(num(p))
      const month = Math.trunc(numOr(m, 12))
      if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || month < 1 || month > 12 || period > life + (month < 12 ? 1 : 0)) throw ERR.NUM
      if (cost === 0) return 0
      const rate = Math.round((1 - Math.pow(salvage / cost, 1 / life)) * 1000) / 1000
      let total = 0
      let dep = 0
      for (let k = 1; k <= period; k++) {
        if (k === 1) dep = (cost * rate * month) / 12
        else if (k === Math.trunc(life) + 1) dep = ((cost - total) * rate * (12 - month)) / 12
        else dep = (cost - total) * rate
        total += dep
      }
      return dep
    }
  },
  {
    name: 'DDB',
    sig: 'DDB(cost, salvage, life, period, [factor])',
    desc: 'Returns the depreciation of an asset for a specified period using the double-declining balance method or some other method you specify.',
    fn: ([c, s, l, p, f]) => {
      const cost = num(c)
      const salvage = num(s)
      const life = num(l)
      const period = num(p)
      const factor = numOr(f, 2)
      if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0) throw ERR.NUM
      return ddbPeriod(cost, salvage, life, Math.max(1, period), factor)
    }
  },
  {
    name: 'VDB',
    sig: 'VDB(cost, salvage, life, start_period, end_period, [factor], [no_switch])',
    desc: 'Returns the depreciation of an asset for any period you specify, including partial periods, using the double-declining balance method or some other method you specify.',
    fn: ([c, s, l, st, en, f, ns]) => {
      const cost = num(c)
      const salvage = num(s)
      const life = num(l)
      const start = num(st)
      const end = num(en)
      const factor = f === undefined ? 2 : num(f)
      if (typeof ns === 'string') throw ERR.VALUE
      if (cost < 0 || salvage < 0 || life <= 0 || start < 0 || end < start || end > life || factor < 0) throw ERR.NUM
      return vdb(cost, salvage, life, start, end, factor, ns !== undefined && ns !== null && !!num(ns))
    }
  },
  {
    name: 'EFFECT',
    sig: 'EFFECT(nominal_rate, npery)',
    kinds: 'x',
    desc: 'Returns the effective annual interest rate.',
    fn: ([n, p]) => {
      const r = num(n)
      const k = Math.trunc(num(p))
      if (r <= 0 || k < 1) throw ERR.NUM
      return Math.pow(1 + r / k, k) - 1
    }
  },
  {
    name: 'NOMINAL',
    sig: 'NOMINAL(effect_rate, npery)',
    kinds: 'x',
    desc: 'Returns the annual nominal interest rate.',
    fn: ([e, p]) => {
      const r = num(e)
      const k = Math.trunc(num(p))
      if (r <= 0 || k < 1) throw ERR.NUM
      return k * (Math.pow(1 + r, 1 / k) - 1)
    }
  },
  {
    name: 'FVSCHEDULE',
    sig: 'FVSCHEDULE(principal, schedule)',
    desc: 'Returns the future value of an initial principal after applying a series of compound interest rates.',
    kinds: 'xz',
    fn: ([p, s], ctx) => {
      let v = num(p)
      for (const r of flatten(s, ctx)) {
        if (isErr(r)) throw r
        v *= 1 + (r === null ? 0 : num(r))
      }
      return v
    }
  },
  {
    name: 'PDURATION',
    sig: 'PDURATION(rate, pv, fv)',
    desc: 'Returns the number of periods required by an investment to reach a specified value.',
    fn: ([r, p, f]) => {
      const rate = num(r)
      const pv = num(p)
      const fv = num(f)
      if (rate <= 0 || pv <= 0 || fv <= 0) throw ERR.NUM
      return (Math.log(fv) - Math.log(pv)) / Math.log(1 + rate)
    }
  },
  {
    name: 'RRI',
    sig: 'RRI(nper, pv, fv)',
    desc: 'Returns an equivalent interest rate for the growth of an investment.',
    fn: ([n, p, f]) => {
      const nper = num(n)
      const pv = num(p)
      if (nper <= 0 || pv === 0) throw ERR.NUM
      return check(Math.pow(num(f) / pv, 1 / nper) - 1)
    }
  },
  {
    name: 'ISPMT',
    sig: 'ISPMT(rate, per, nper, pv)',
    desc: 'Returns the interest paid during a specific period of an investment.',
    fn: ([r, p, n, v]) => {
      const nper = num(n)
      if (nper === 0) throw ERR.DIV0
      return num(v) * num(r) * (num(p) / nper - 1)
    }
  },
  {
    name: 'DOLLARDE',
    sig: 'DOLLARDE(fractional_dollar, fraction)',
    kinds: 'x',
    desc: 'Converts a dollar price, expressed as a fraction, into a dollar price, expressed as a decimal number.',
    fn: ([d, f]) => {
      const x = num(d)
      const fr = Math.trunc(num(f))
      if (fr < 0) throw ERR.NUM
      if (fr === 0) throw ERR.DIV0
      const ip = Math.trunc(x)
      const digits = Math.ceil(Math.log10(fr))
      return ip + ((x - ip) * Math.pow(10, digits)) / fr
    }
  },
  {
    name: 'DOLLARFR',
    sig: 'DOLLARFR(decimal_dollar, fraction)',
    kinds: 'x',
    desc: 'Converts a dollar price, expressed as a decimal number, into a dollar price, expressed as a fraction.',
    fn: ([d, f]) => {
      const x = num(d)
      const fr = Math.trunc(num(f))
      if (fr < 0) throw ERR.NUM
      if (fr === 0) throw ERR.DIV0
      const ip = Math.trunc(x)
      const digits = Math.ceil(Math.log10(fr))
      return ip + ((x - ip) * fr) / Math.pow(10, digits)
    }
  },
  {
    name: 'TBILLPRICE',
    sig: 'TBILLPRICE(settlement, maturity, discount)',
    kinds: 'x',
    desc: 'Returns the price per $100 face value for a Treasury bill.',
    fn: ([s, m, d]) => {
      const [a, b] = billDates(s, m)
      const disc = num(d)
      if (disc <= 0) throw ERR.NUM
      return positive(100 * (1 - (disc * (b - a)) / 360))
    }
  },
  {
    name: 'TBILLYIELD',
    sig: 'TBILLYIELD(settlement, maturity, pr)',
    kinds: 'x',
    desc: 'Returns the yield for a Treasury bill.',
    fn: ([s, m, p]) => {
      const [a, b] = billDates(s, m)
      const pr = num(p)
      if (pr <= 0) throw ERR.NUM
      return ((100 - pr) / pr) * (360 / (b - a))
    }
  },
  {
    name: 'TBILLEQ',
    sig: 'TBILLEQ(settlement, maturity, discount)',
    kinds: 'x',
    desc: 'Returns the bond-equivalent yield for a Treasury bill.',
    fn: ([s, m, d]) => {
      const [a, b] = billDates(s, m)
      const disc = num(d)
      const dsm = b - a
      if (disc <= 0) throw ERR.NUM
      if (dsm <= 182) return positive((365 * disc) / (360 - disc * dsm))
      const price = 100 * (1 - (disc * dsm) / 360)
      const term = dsm / Math.max(365, dsm)
      return (-2 * term + 2 * Math.sqrt(term * term - (2 * term - 1) * (1 - 100 / price))) / (2 * term - 1)
    }
  },
  {
    name: 'DISC',
    sig: 'DISC(settlement, maturity, pr, redemption, [basis])',
    kinds: 'xxxxy',
    desc: 'Returns the discount rate for a security.',
    fn: ([s, m, p, r, b]) => {
      const [a, c] = settleMature(s, m)
      const pr = num(p)
      const red = num(r)
      if (pr <= 0 || red <= 0) throw ERR.NUM
      return (red - pr) / red / yearFrac(a, c, basisArg(b))
    }
  },
  {
    name: 'INTRATE',
    sig: 'INTRATE(settlement, maturity, investment, redemption, [basis])',
    kinds: 'xxxxy',
    desc: 'Returns the interest rate for a fully invested security.',
    fn: ([s, m, i, r, b]) => {
      const [a, c] = settleMature(s, m)
      const inv = num(i)
      const red = num(r)
      if (inv <= 0 || red <= 0) throw ERR.NUM
      return (red - inv) / inv / yearFrac(a, c, basisArg(b))
    }
  },
  {
    name: 'RECEIVED',
    sig: 'RECEIVED(settlement, maturity, investment, discount, [basis])',
    kinds: 'xxxxy',
    desc: 'Returns the amount received at maturity for a fully invested security.',
    fn: ([s, m, i, d, b]) => {
      const [a, c] = settleMature(s, m)
      const inv = num(i)
      const disc = num(d)
      if (inv <= 0 || disc <= 0) throw ERR.NUM
      const den = 1 - disc * yearFrac(a, c, basisArg(b))
      if (den <= 0) throw ERR.NUM
      return inv / den
    }
  },
  {
    name: 'PRICEDISC',
    sig: 'PRICEDISC(settlement, maturity, discount, redemption, [basis])',
    kinds: 'xxxxy',
    desc: 'Returns the price per $100 face value of a discounted security.',
    fn: ([s, m, d, r, b]) => {
      const [a, c] = settleMature(s, m)
      const disc = num(d)
      const red = num(r)
      if (disc <= 0 || red <= 0) throw ERR.NUM
      return red - disc * red * yearFrac(a, c, basisArg(b))
    }
  },
  {
    name: 'YIELDDISC',
    sig: 'YIELDDISC(settlement, maturity, pr, redemption, [basis])',
    kinds: 'xxxxy',
    desc: 'Returns the annual yield for a discounted security. For example, a treasury bill.',
    fn: ([s, m, p, r, b]) => {
      const [a, c] = settleMature(s, m)
      const pr = num(p)
      const red = num(r)
      if (pr <= 0 || red <= 0) throw ERR.NUM
      return (red - pr) / pr / yearFrac(a, c, basisArg(b))
    }
  },
  {
    name: 'ACCRINTM',
    sig: 'ACCRINTM(issue, settlement, rate, [par], [basis])',
    kinds: 'xxxy',
    desc: 'Returns the accrued interest for a security that pays interest at maturity.',
    fn: ([i, s, r, p, b]) => {
      const a = dateArg(i)
      const c = dateArg(s)
      if (a > c) throw ERR.NUM
      const rate = num(r)
      const par = numOr(p, 1000)
      if (rate <= 0 || par <= 0) throw ERR.NUM
      return par * rate * yearFrac(a, c, basisArg(b))
    }
  },
  {
    name: 'ACCRINT',
    sig: 'ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method])',
    kinds: 'xxxxyxyv',
    desc: 'Returns the accrued interest for a security that pays periodic interest.',
    fn: ([i, fi, s, r, p, f, b, m]) => {
      const [a, c] = settleMature(i, s)
      const first = dateArg(fi)
      const rate = num(r)
      const par = numOr(p, 1000)
      const freq = freqArg(f)
      const basis = basisArg(b)
      if (typeof m === 'string') throw ERR.VALUE
      const all = m === undefined || m === null || num(m) !== 0
      if (rate <= 0 || par <= 0 || a < 1 || first < 1) throw ERR.NUM
      return ((par * rate) / freq) * accrued(a, first, c, freq, basis, all)
    }
  },
  {
    name: 'PRICEMAT',
    sig: 'PRICEMAT(settlement, maturity, issue, rate, yld, [basis])',
    kinds: 'xxxxxy',
    desc: 'Returns the price per $100 face value of a security that pays interest at maturity.',
    fn: ([s, m, i, r, y, b]) => {
      const [a, c] = settleMature(s, m)
      const issue = dateArg(i)
      if (issue >= a) throw ERR.NUM
      const rate = num(r)
      const yld = num(y)
      const basis = basisArg(b)
      if (rate < 0 || yld < 0) throw ERR.NUM
      const dim = yearFrac(issue, c, basis)
      const dsm = yearFrac(a, c, basis)
      const dis = yearFrac(issue, a, basis)
      return (100 + dim * rate * 100) / (1 + dsm * yld) - dis * rate * 100
    }
  },
  {
    name: 'YIELDMAT',
    sig: 'YIELDMAT(settlement, maturity, issue, rate, pr, [basis])',
    kinds: 'xxxxxy',
    desc: 'Returns the annual yield of a security that pays interest at maturity.',
    fn: ([s, m, i, r, p, b]) => {
      const [a, c] = settleMature(s, m)
      const issue = dateArg(i)
      if (issue >= a) throw ERR.NUM
      const rate = num(r)
      const pr = num(p)
      const basis = basisArg(b)
      if (rate < 0 || pr <= 0) throw ERR.NUM
      const dim = yearFrac(issue, c, basis)
      const dsm = yearFrac(a, c, basis)
      const dis = yearFrac(issue, a, basis)
      return ((1 + dim * rate) / (pr / 100 + dis * rate) - 1) / dsm
    }
  },
  {
    name: 'COUPDAYS',
    sig: 'COUPDAYS(settlement, maturity, frequency, [basis])',
    kinds: 'xxxy',
    desc: 'Returns the number of days in the coupon period that contains the settlement date.',
    fn: ([s, m, f, b]) => {
      const [a, c] = settleMature(s, m)
      return coupDays(a, c, freqArg(f), basisArg(b))
    }
  },
  {
    name: 'COUPDAYBS',
    sig: 'COUPDAYBS(settlement, maturity, frequency, [basis])',
    kinds: 'xxxy',
    desc: 'Returns the number of days from the beginning of the coupon period to the settlement date.',
    fn: ([s, m, f, b]) => {
      const [a, c] = settleMature(s, m)
      return coupDayBS(a, c, freqArg(f), basisArg(b))
    }
  },
  {
    name: 'COUPDAYSNC',
    sig: 'COUPDAYSNC(settlement, maturity, frequency, [basis])',
    kinds: 'xxxy',
    desc: 'Returns the number of days from the settlement date to the next coupon date.',
    fn: ([s, m, f, b]) => {
      const [a, c] = settleMature(s, m)
      return coupDaysNC(a, c, freqArg(f), basisArg(b))
    }
  },
  {
    name: 'COUPNCD',
    sig: 'COUPNCD(settlement, maturity, frequency, [basis])',
    kinds: 'xxxy',
    desc: 'Returns the next coupon date after the settlement date.',
    fn: ([s, m, f, b]) => {
      const [a, c] = settleMature(s, m)
      basisArg(b)
      return couponDates(a, c, freqArg(f)).ncd
    }
  },
  {
    name: 'COUPPCD',
    sig: 'COUPPCD(settlement, maturity, frequency, [basis])',
    kinds: 'xxxy',
    desc: 'Returns the previous coupon date before the settlement date.',
    fn: ([s, m, f, b]) => {
      const [a, c] = settleMature(s, m)
      basisArg(b)
      return couponDates(a, c, freqArg(f)).pcd
    }
  },
  {
    name: 'COUPNUM',
    sig: 'COUPNUM(settlement, maturity, frequency, [basis])',
    kinds: 'xxxy',
    desc: 'Returns the number of coupons payable between the settlement date and maturity date.',
    fn: ([s, m, f, b]) => {
      const [a, c] = settleMature(s, m)
      basisArg(b)
      return coupons(a, c, freqArg(f))
    }
  },
  {
    name: 'PRICE',
    sig: 'PRICE(settlement, maturity, rate, yld, redemption, frequency, [basis])',
    kinds: 'xxxxxxy',
    desc: 'Returns the price per $100 face value of a security that pays periodic interest.',
    fn: ([s, m, r, y, rd, f, b]) => {
      const [a, c] = settleMature(s, m)
      const rate = num(r)
      const yld = num(y)
      const red = num(rd)
      if (rate < 0 || yld < 0 || red <= 0) throw ERR.NUM
      return priceCalc(a, c, rate, yld, red, freqArg(f), basisArg(b))
    }
  },
  {
    name: 'YIELD',
    sig: 'YIELD(settlement, maturity, rate, pr, redemption, frequency, [basis])',
    kinds: 'xxxxxxy',
    desc: 'Returns the yield on a security that pays periodic interest.',
    fn: ([s, m, r, p, rd, f, b]) => {
      const [a, c] = settleMature(s, m)
      const rate = num(r)
      const pr = num(p)
      const red = num(rd)
      const freq = freqArg(f)
      const basis = basisArg(b)
      if (rate < 0 || pr <= 0 || red <= 0) throw ERR.NUM
      const { pcd, ncd, n } = couponDates(a, c, freq)
      if (n === 1) {
        // The last period: solved directly, with its real length for each basis with real days.
        const E = basis >= 1 && basis <= 3 ? ncd - pcd : 360 / freq
        const A = daysFor(basis, pcd, a)
        const coupon = (100 * rate) / freq
        return (((red + coupon) / (pr + (coupon * A) / E) - 1) * freq * E) / (E - A)
      }
      return yieldFor((y) => priceCalc(a, c, rate, y, red, freq, basis), pr, freq)
    }
  },
  {
    name: 'DURATION',
    sig: 'DURATION(settlement, maturity, coupon, yld, frequency, [basis])',
    kinds: 'xxxxxy',
    desc: 'Returns the annual duration of a security with periodic interest payments.',
    fn: ([s, m, cp, y, f, b]) => {
      const [a, c] = settleMature(s, m)
      const coupon = num(cp)
      const yld = num(y)
      if (coupon < 0 || yld < 0) throw ERR.NUM
      return durationCalc(a, c, coupon, yld, freqArg(f), basisArg(b))
    }
  },
  {
    name: 'MDURATION',
    sig: 'MDURATION(settlement, maturity, coupon, yld, frequency, [basis])',
    kinds: 'xxxxxy',
    desc: 'Returns the Macauley modified duration for a security with an assumed par value of $100.',
    fn: ([s, m, cp, y, f, b]) => {
      const [a, c] = settleMature(s, m)
      const coupon = num(cp)
      const yld = num(y)
      const freq = freqArg(f)
      if (coupon < 0 || yld < 0) throw ERR.NUM
      return durationCalc(a, c, coupon, yld, freq, basisArg(b)) / (1 + yld / freq)
    }
  },
  {
    name: 'ODDFPRICE',
    sig: 'ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis])',
    kinds: 'xxxxxxxxy',
    desc: 'Returns the price per $100 face value of a security with an odd first period.',
    fn: ([s, m, i, fc, r, y, rd, f, b]) => {
      const [settle, maturity, issue, first] = oddDates(s, m, i, fc)
      const rate = num(r)
      const yld = num(y)
      const red = num(rd)
      const freq = freqArg(f)
      const basis = basisArg(b)
      if (rate < 0 || yld < 0 || red <= 0) throw ERR.NUM
      onCoupon(issue, first, maturity, freq)
      return check(oddFirst(settle, maturity, issue, first, rate, yld, red, freq, basis))
    }
  },
  {
    name: 'ODDFYIELD',
    sig: 'ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis])',
    kinds: 'xxxxxxxxy',
    desc: 'Returns the yield of a security with an odd first period.',
    fn: ([s, m, i, fc, r, p, rd, f, b]) => {
      const [settle, maturity, issue, first] = oddDates(s, m, i, fc)
      const rate = num(r)
      const pr = num(p)
      const red = num(rd)
      const freq = freqArg(f)
      const basis = basisArg(b)
      if (rate < 0 || pr <= 0 || red <= 0) throw ERR.NUM
      onCoupon(issue, first, maturity, freq)
      return yieldFor((y) => oddFirst(settle, maturity, issue, first, rate, y, red, freq, basis), pr, freq)
    }
  },
  {
    name: 'ODDLPRICE',
    sig: 'ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis])',
    kinds: 'xxxxxxxy',
    desc: 'Returns the price per $100 face value of a security with an odd last period.',
    fn: ([s, m, l, r, y, rd, f, b]) => {
      const [settle, maturity] = settleMature(s, m)
      const last = dateArg(l)
      const rate = num(r)
      const yld = num(y)
      const red = num(rd)
      const freq = freqArg(f)
      const basis = basisArg(b)
      if (rate < 0 || yld < 0 || red <= 0 || last >= settle || last < 366) throw ERR.NUM
      const { all, before, after } = oddLast(settle, maturity, last, freq, basis)
      const c = (100 * rate) / freq
      return (red + all * c) / ((after * yld) / freq + 1) - before * c
    }
  },
  {
    name: 'ODDLYIELD',
    sig: 'ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis])',
    kinds: 'xxxxxxxy',
    desc: 'Returns the yield of a security with an odd last period.',
    fn: ([s, m, l, r, p, rd, f, b]) => {
      const [settle, maturity] = settleMature(s, m)
      const last = dateArg(l)
      const rate = num(r)
      const pr = num(p)
      const red = num(rd)
      const freq = freqArg(f)
      const basis = basisArg(b)
      if (rate < 0 || pr <= 0 || red <= 0 || last >= settle || last < 366) throw ERR.NUM
      const { all, before, after } = oddLast(settle, maturity, last, freq, basis)
      const c = (100 * rate) / freq
      const paid = pr + before * c
      return ((red + all * c - paid) / paid) * (freq / after)
    }
  },
  {
    name: 'AMORLINC',
    sig: 'AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis])',
    kinds: 'xxxxxxy',
    desc: 'Returns the prorated linear depreciation of an asset for each accounting period.',
    fn: (args) => {
      const { cost, salvage, period, rate, share } = amorArgs(args)
      const first = cost * rate * share
      if (period === 0) return Math.min(first, cost - salvage)
      const rest = cost - salvage - first - cost * rate * (period - 1)
      return Math.max(0, Math.min(cost * rate, rest))
    }
  },
  {
    name: 'AMORDEGRC',
    sig: 'AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis])',
    kinds: 'xxxxxxy',
    desc: 'Returns the prorated linear depreciation of an asset for each accounting period, with a coefficient that depends on its life.',
    fn: (args) => {
      const { cost, salvage, period, rate, share } = amorArgs(args)
      const life = 1 / rate
      if (life <= 2) throw ERR.NUM
      const r = rate * (life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5)
      const first = Math.min(whole(cost * r * share), cost - salvage)
      if (period === 0 || cost === salvage) return first
      // The last two periods share what is left; nothing more once the value is below the salvage value.
      const periods = Math.ceil(life)
      const full = Math.min(period - 1, periods - 3)
      const left = (cost - first) * Math.pow(1 - r, Math.max(0, full))
      if (period >= periods) return 0
      if (period < periods - 2) return left < salvage ? 0 : whole(left * r)
      const half = left / 2
      return (period === periods - 2 ? left : half) < salvage ? 0 : whole(half)
    }
  }
])

/** Rounded; a half that a calculation missed by a hair counts as a half. */
function whole(n: number): number {
  return Math.round(n * (1 + 1e-14))
}

function amorArgs([c, d, f, s, p, r, b]: Scalar[]): { cost: number; salvage: number; period: number; rate: number; share: number } {
  const cost = num(c)
  const bought = dateArg(d)
  const first = dateArg(f)
  const salvage = num(s)
  const period = Math.trunc(num(p))
  const rate = num(r)
  const basis = basisArg(b)
  if (cost <= 0 || salvage < 0 || salvage > cost || bought > first || period < 0 || rate <= 0 || basis === 2) throw ERR.NUM
  // (a purchase on the last day of the first period counts as a whole period)
  return { cost, salvage, period, rate, share: bought === first ? 1 : basis === 1 ? (first - bought) / (daysInMonth(partsOf(bought).year, 2) === 29 ? 366 : 365) : yearFrac(bought, first, basis) }
}

/** issue < settlement < first coupon < maturity */
function oddDates(s: Scalar, m: Scalar, i: Scalar, fc: Scalar): [number, number, number, number] {
  const d: [number, number, number, number] = [dateArg(s), dateArg(m), dateArg(i), dateArg(fc)]
  if (d[2] < 366) throw ERR.NUM
  if (!(d[1] > d[3] && d[3] > d[0] && d[0] > d[2])) throw ERR.NUM
  return d
}

/** The first coupon has to be one of the dates that lead to maturity. */
function onCoupon(issue: number, first: number, maturity: number, freq: number): void {
  if (couponDates(first, maturity, freq).pcd !== first) throw ERR.NUM
  // (a first period of the usual length is not odd)
  if (periodsBefore(first, issue, freq, 0)[0].start === issue && couponDates(issue, first, freq).n === 1) throw ERR.NUM
}

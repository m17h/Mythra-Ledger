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
  const f = Math.pow(1 + rate, nper)
  return -(fv + (pmt * (1 + rate * type) * (f - 1)) / rate) / f
}

export function pmtCalc(rate: number, nper: number, pv: number, fv: number, type: number): number {
  if (nper === 0) throw ERR.NUM
  if (rate === 0) return -(pv + fv) / nper
  const f = Math.pow(1 + rate, nper)
  return (-(pv * f + fv) * rate) / ((1 + rate * type) * (f - 1))
}

function ipmtCalc(rate: number, per: number, nper: number, pv: number, fv: number, type: number): number {
  const pmt = pmtCalc(rate, nper, pv, fv, type)
  let interest: number
  if (per === 1) interest = type === 1 ? 0 : -pv
  else if (type === 1) interest = fvCalc(rate, per - 2, pmt, pv, 1) - pmt
  else interest = fvCalc(rate, per - 1, pmt, pv, 0)
  return interest * rate
}

function typeArg(t: Scalar | undefined): number {
  return numOr(t, 0) !== 0 ? 1 : 0
}

function rateSolve(nper: number, pmt: number, pv: number, fv: number, type: number, guess: number): number {
  const f = (r: number) => {
    if (Math.abs(r) < 1e-12) return pv + pmt * nper + fv
    const g = Math.pow(1 + r, nper)
    return pv * g + (pmt * (1 + r * type) * (g - 1)) / r + fv
  }
  let r = guess
  for (let i = 0; i < 100; i++) {
    const y = f(r)
    const h = Math.max(1e-7, Math.abs(r) * 1e-7)
    const d = (f(r + h) - f(r - h)) / (2 * h)
    if (!isFinite(d) || d === 0) break
    const next = r - y / d
    if (!isFinite(next) || next <= -1) break
    if (Math.abs(next - r) < 1e-12) return next
    r = next
  }
  // fallback: bisection over a broad bracket
  let lo = -0.9999
  let hi = 10
  let flo = f(lo)
  if (flo * f(hi) > 0) throw ERR.NUM
  for (let i = 0; i < 300; i++) {
    const mid = (lo + hi) / 2
    const fm = f(mid)
    if (Math.abs(fm) < 1e-10 || hi - lo < 1e-14) return mid
    if (fm * flo < 0) hi = mid
    else {
      lo = mid
      flo = fm
    }
  }
  throw ERR.NUM
}

function npv(rate: number, values: number[]): number {
  let s = 0
  for (let i = 0; i < values.length; i++) s += values[i] / Math.pow(1 + rate, i + 1)
  return s
}

function irrSolve(values: number[], guess: number): number {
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
  let total = 0
  let dep = 0
  for (let p = 1; p <= period; p++) {
    dep = Math.min((cost - total) * (factor / life), Math.max(0, cost - salvage - total))
    total += dep
  }
  return dep
}

function vdb(cost: number, salvage: number, life: number, start: number, end: number, factor: number, noSwitch: boolean): number {
  // integrate per-period depreciation with fractional start/end (LibreOffice-compatible algorithm)
  const ddbRate = factor / life
  let value = cost
  let total = 0
  let result = 0
  const periods = Math.ceil(end)
  let switched = false
  let slnAmount = 0
  for (let p = 1; p <= periods; p++) {
    let dep: number
    if (!switched) {
      dep = Math.min(value * ddbRate, Math.max(0, value - salvage))
      const remaining = life - (p - 1)
      const sln = remaining > 0 ? (value - salvage) / remaining : 0
      if (!noSwitch && sln > dep) {
        switched = true
        slnAmount = sln
        dep = sln
      }
    } else dep = slnAmount
    dep = Math.max(0, Math.min(dep, value - salvage))
    // overlap of period [p-1, p] with [start, end]
    const lo = Math.max(start, p - 1)
    const hi = Math.min(end, p)
    if (hi > lo) result += dep * (hi - lo)
    value -= dep
    total += dep
  }
  void total
  return result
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
  if (a >= b) throw ERR.NUM
  return [a, b]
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
  return { pcd, ncd, n: k }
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

function priceCalc(settle: number, maturity: number, rate: number, yld: number, redemption: number, freq: number, basis: number): number {
  const N = couponDates(settle, maturity, freq).n
  const E = coupDays(settle, maturity, freq, basis)
  const A = coupDayBS(settle, maturity, freq, basis)
  const DSC = coupDaysNC(settle, maturity, freq, basis)
  const coupon = (100 * rate) / freq
  if (N === 1) return (redemption + coupon) / (1 + ((DSC / E) * yld) / freq) - (coupon * A) / E
  let p = redemption / Math.pow(1 + yld / freq, N - 1 + DSC / E)
  for (let k = 1; k <= N; k++) p += coupon / Math.pow(1 + yld / freq, k - 1 + DSC / E)
  return p - (coupon * A) / E
}

function durationCalc(settle: number, maturity: number, coupon: number, yld: number, freq: number, basis: number): number {
  const N = couponDates(settle, maturity, freq).n
  const E = coupDays(settle, maturity, freq, basis)
  const DSC = coupDaysNC(settle, maturity, freq, basis)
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
      const nper = Math.trunc(num(n))
      const pv = num(v)
      const start = Math.trunc(num(s))
      const end = Math.trunc(num(e))
      const type = Math.trunc(num(t))
      if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start || end > nper || (type !== 0 && type !== 1)) throw ERR.NUM
      let sum = 0
      for (let p = start; p <= end; p++) sum += ipmtCalc(rate, p, nper, pv, 0, type)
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
      const nper = Math.trunc(num(n))
      const pv = num(v)
      const start = Math.trunc(num(s))
      const end = Math.trunc(num(e))
      const type = Math.trunc(num(t))
      if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start || end > nper || (type !== 0 && type !== 1)) throw ERR.NUM
      const pmt = pmtCalc(rate, nper, pv, 0, type)
      let sum = 0
      for (let p = start; p <= end; p++) sum += pmt - ipmtCalc(rate, p, nper, pv, 0, type)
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
      return check(xnpv(num(r), values, dates))
    }
  },
  {
    name: 'IRR',
    sig: 'IRR(values, [guess])',
    desc: 'Returns the internal rate of return for a series of cash flows.',
    kinds: 'av',
    fn: ([v, g], ctx) => irrSolve(arrayNumbers(v, ctx), numOr(g, 0.1))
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
      const values = arrayNumbers(v, ctx)
      const frate = num(fr)
      const rrate = num(rr)
      const n = values.length
      const pos = values.map((x) => (x > 0 ? x : 0))
      const neg = values.map((x) => (x < 0 ? x : 0))
      const npvNeg = npv(frate, neg) * (1 + frate)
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
      if (life <= 0 || per <= 0 || per > life) throw ERR.NUM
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
      if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || month < 1 || month > 12 || period > life + 1) throw ERR.NUM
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
      return ddbPeriod(cost, salvage, life, Math.ceil(period), factor)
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
      const factor = numOr(f, 2)
      if (cost < 0 || salvage < 0 || life <= 0 || start < 0 || end < start || end > life || factor <= 0) throw ERR.NUM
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
      const [a, b] = settleMature(s, m)
      const disc = num(d)
      if (disc <= 0 || b - a > 365) throw ERR.NUM
      return 100 * (1 - (disc * (b - a)) / 360)
    }
  },
  {
    name: 'TBILLYIELD',
    sig: 'TBILLYIELD(settlement, maturity, pr)',
    kinds: 'x',
    desc: 'Returns the yield for a Treasury bill.',
    fn: ([s, m, p]) => {
      const [a, b] = settleMature(s, m)
      const pr = num(p)
      if (pr <= 0 || b - a > 365) throw ERR.NUM
      return ((100 - pr) / pr) * (360 / (b - a))
    }
  },
  {
    name: 'TBILLEQ',
    sig: 'TBILLEQ(settlement, maturity, discount)',
    kinds: 'x',
    desc: 'Returns the bond-equivalent yield for a Treasury bill.',
    fn: ([s, m, d]) => {
      const [a, b] = settleMature(s, m)
      const disc = num(d)
      const dsm = b - a
      if (disc <= 0 || dsm > 365) throw ERR.NUM
      if (dsm <= 182) return (365 * disc) / (360 - disc * dsm)
      const price = 100 * (1 - (disc * dsm) / 360)
      const term = dsm / 365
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
      const [a, c] = settleMature(i, s)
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
    fn: ([i, _fi, s, r, p, f, b]) => {
      const [a, c] = settleMature(i, s)
      const rate = num(r)
      const par = numOr(p, 1000)
      freqArg(f)
      if (rate <= 0 || par <= 0) throw ERR.NUM
      return par * rate * yearFrac(a, c, basisArg(b))
    }
  },
  {
    name: 'PRICEMAT',
    sig: 'PRICEMAT(settlement, maturity, issue, rate, yld, [basis])',
    kinds: 'xxxxxy',
    desc: 'Returns the price per $100 face value of a security that pays interest at maturity.',
    fn: ([s, m, i, r, y, b]) => {
      const [a, c] = settleMature(s, m)
      const issue = Math.floor(num(i))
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
      const issue = Math.floor(num(i))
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
      return couponDates(a, c, freqArg(f)).n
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
      const N = couponDates(a, c, freq).n
      if (N === 1) {
        const E = coupDays(a, c, freq, basis)
        const A = coupDayBS(a, c, freq, basis)
        const DSR = E - A
        const coupon = (100 * rate) / freq
        return ((red / 100 + coupon / 100 - (pr / 100 + (A / E) * (coupon / 100))) / (pr / 100 + (A / E) * (coupon / 100))) * ((freq * E) / DSR)
      }
      let lo = 0
      let hi = 1
      while (priceCalc(a, c, rate, hi, red, freq, basis) > pr && hi < 1e6) hi *= 2
      for (let i = 0; i < 200; i++) {
        const mid = (lo + hi) / 2
        const pm = priceCalc(a, c, rate, mid, red, freq, basis)
        if (Math.abs(pm - pr) < 1e-10) return mid
        if (pm > pr) lo = mid
        else hi = mid
      }
      return (lo + hi) / 2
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
  }
])

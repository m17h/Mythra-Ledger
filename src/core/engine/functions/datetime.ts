/** Date & Time functions (1900 date system, including the 1900-02-29 quirk). */
import { parseDateTimeText, parseInput } from '../../commands/input'
import { userRegion } from '../../locale/region'
import { dateToSerial, serialToParts } from '../../model/dates'
import type { Ctx } from '../evaluator'
import { define } from './registry'
import { ERR, isErr, Matrix, RefValue, flatten, num, numOr, str, type Scalar, type Value } from './helpers'

const C = 'Date & Time'
const MAX_SERIAL = 2958465 // 9999-12-31

function serialArg(v: Scalar | undefined): number {
  const n = num(v)
  if (n < 0 || n > MAX_SERIAL + 0.999999) throw ERR.NUM
  return n
}

function dayArg(v: Scalar | undefined): number {
  return Math.floor(serialArg(v))
}

function partsOf(serial: number) {
  return serialToParts(Math.floor(serial))
}

/** YEAR/MONTH/DAY view: Excel shows serial 0 (e.g. a blank cell) as the fictitious 0-Jan-1900. */
function displayParts(serial: number) {
  return Math.floor(serial) === 0 ? { year: 1900, month: 1, day: 0 } : partsOf(serial)
}

/** Time parts rounded to the nearest second. */
function timeParts(serial: number) {
  const secs = Math.round((serial - Math.floor(serial)) * 86400)
  const s = secs >= 86400 ? 0 : secs
  return { hour: Math.floor(s / 3600), minute: Math.floor((s % 3600) / 60), second: s % 60 }
}

function isLeap(y: number): boolean {
  return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0
}

function daysInMonth(y: number, m: number): number {
  return new Date(Date.UTC(y, m, 0)).getUTCDate()
}

function makeDate(y: number, m: number, d: number): number {
  const s = dateToSerial(y, m, d)
  if (s < 0 || s > MAX_SERIAL) throw ERR.NUM
  return s
}

function addMonths(serial: number, months: number, endOfMonth: boolean): number {
  const p = partsOf(serial)
  const total = p.year * 12 + (p.month - 1) + Math.trunc(months)
  const y = Math.floor(total / 12)
  const m = (total % 12) + 1
  if (endOfMonth) return makeDate(y, m, daysInMonth(y, m)) || fail()
  return makeDate(y, m, Math.min(p.day, daysInMonth(y, m)))
}

/** Weekday 0=Sunday for a serial (honours the fictitious 1900-02-29 being a Wednesday). */
function weekday0(serial: number): number {
  return (Math.floor(serial) + 6) % 7
}

function fail(): never {
  throw ERR.NUM
}

function weekendMask(w: Scalar | undefined): boolean[] {
  // index 0 = Monday ... 6 = Sunday
  if (w === undefined) return [false, false, false, false, false, true, true]
  if (typeof w === 'string') {
    if (!/^[01]{7}$/.test(w)) throw ERR.VALUE
    return w.split('').map((c) => c === '1')
  }
  const code = Math.trunc(num(w))
  const pairs: Record<number, [number, number]> = { 1: [5, 6], 2: [6, 0], 3: [0, 1], 4: [1, 2], 5: [2, 3], 6: [3, 4], 7: [4, 5] }
  const mask = [false, false, false, false, false, false, false]
  if (pairs[code]) {
    mask[pairs[code][0]] = true
    mask[pairs[code][1]] = true
    return mask
  }
  if (code >= 11 && code <= 17) {
    mask[(code - 11 + 6) % 7] = true
    return mask
  }
  throw ERR.NUM
}

function isWeekend(serial: number, mask: boolean[]): boolean {
  const wd = weekday0(serial) // 0=Sun
  return mask[(wd + 6) % 7]
}

function holidaySet(h: Value | undefined, ctx: Ctx): Set<number> {
  const out = new Set<number>()
  if (h === undefined || h === null) return out
  for (const v of flatten(h, ctx)) {
    if (v === null) continue
    if (isErr(v)) throw v
    out.add(Math.floor(num(v)))
  }
  return out
}

function networkDays(start: number, end: number, mask: boolean[], hol: Set<number>): number {
  const sign = end >= start ? 1 : -1
  const a = Math.min(start, end)
  const b = Math.max(start, end)
  let n = 0
  for (let d = a; d <= b; d++) if (!isWeekend(d, mask) && !hol.has(d)) n++
  return n * sign
}

function workday(start: number, days: number, mask: boolean[], hol: Set<number>): number {
  let d = start
  if (mask.every((x) => x)) throw ERR.VALUE
  const step = days >= 0 ? 1 : -1
  let left = Math.abs(Math.floor(days))
  let guard = 0
  while (left > 0) {
    d += step
    if (d < 0 || d > MAX_SERIAL) throw ERR.NUM
    if (!isWeekend(d, mask) && !hol.has(d)) left--
    if (++guard > 10_000_000) throw ERR.NUM
  }
  return d
}

function isLastDayOfFeb(p: { year: number; month: number; day: number }): boolean {
  return p.month === 2 && p.day === daysInMonth(p.year, 2)
}

export function yearFrac(s: number, e: number, basis: number): number {
  if (s > e) [s, e] = [e, s]
  const a = partsOf(s)
  const b = partsOf(e)
  switch (basis) {
    case 0: {
      let d1 = a.day
      let d2 = b.day
      if (isLastDayOfFeb(a) && isLastDayOfFeb(b)) d2 = 30
      if (isLastDayOfFeb(a)) d1 = 30
      if (d2 === 31 && d1 >= 30) d2 = 30
      if (d1 === 31) d1 = 30
      return ((b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)) / 360
    }
    case 1: {
      const days = e - s
      const within =
        a.year === b.year || (b.year === a.year + 1 && (b.month < a.month || (b.month === a.month && b.day <= a.day)))
      let denom: number
      if (a.year === b.year) denom = isLeap(a.year) ? 366 : 365
      else if (within) {
        const feb29a = isLeap(a.year) && (a.month < 2 || (a.month === 2 && a.day <= 29))
        const feb29b = isLeap(b.year) && (b.month > 2 || (b.month === 2 && b.day === 29))
        denom = feb29a || feb29b ? 366 : 365
      } else {
        let total = 0
        for (let y = a.year; y <= b.year; y++) total += isLeap(y) ? 366 : 365
        denom = total / (b.year - a.year + 1)
      }
      return days / denom
    }
    case 2:
      return (e - s) / 360
    case 3:
      return (e - s) / 365
    case 4: {
      const d1 = Math.min(a.day, 30)
      const d2 = Math.min(b.day, 30)
      return ((b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)) / 360
    }
  }
  throw ERR.NUM
}

function parseDateText(t: string): number {
  const p = parseInput(t.trim(), undefined, userRegion())
  if (typeof p.value !== 'number' || p.formula !== undefined) throw ERR.VALUE
  return p.value
}

/** Date or time in a text; a plain number is neither. */
function dateTimeText(t: Scalar | undefined): number {
  const p = typeof t === 'string' ? parseDateTimeText(t.trim(), userRegion()) : null
  if (!p) throw ERR.VALUE
  return p.value
}

define(C, [
  {
    name: 'DATE',
    sig: 'DATE(year, month, day)',
    desc: 'Returns the number that represents the date in Microsoft Excel date-time code.',
    fn: ([y, m, d]) => {
      let year = Math.trunc(num(y))
      const month = Math.trunc(num(m))
      const day = Math.trunc(num(d))
      if (year < 0 || year >= 10000) throw ERR.NUM
      if (year < 1900) year += 1900
      return makeDate(year, month, day)
    }
  },
  {
    name: 'TIME',
    sig: 'TIME(hour, minute, second)',
    desc: 'Converts hours, minutes, and seconds given as numbers to an Excel serial number, formatted with a time format.',
    fn: ([h, m, s]) => {
      const parts = [h, m, s].map((v) => Math.trunc(num(v)))
      const total = parts[0] * 3600 + parts[1] * 60 + parts[2]
      if (total < 0 || parts.some((v) => v > 32767)) throw ERR.NUM
      const days = total / 86400
      return days - Math.floor(days)
    }
  },
  { name: 'YEAR', sig: 'YEAR(serial_number)', desc: 'Returns the year of a date, an integer in the range 1900-9999.', fn: ([v]) => displayParts(serialArg(v)).year },
  { name: 'MONTH', sig: 'MONTH(serial_number)', desc: 'Returns the month, a number from 1 (January) to 12 (December).', fn: ([v]) => displayParts(serialArg(v)).month },
  { name: 'DAY', sig: 'DAY(serial_number)', desc: 'Returns the day of the month, a number from 1 to 31.', fn: ([v]) => displayParts(serialArg(v)).day },
  { name: 'HOUR', sig: 'HOUR(serial_number)', desc: 'Returns the hour as a number from 0 (12:00 A.M.) to 23 (11:00 P.M.).', fn: ([v]) => timeParts(serialArg(v)).hour },
  { name: 'MINUTE', sig: 'MINUTE(serial_number)', desc: 'Returns the minute, a number from 0 to 59.', fn: ([v]) => timeParts(serialArg(v)).minute },
  { name: 'SECOND', sig: 'SECOND(serial_number)', desc: 'Returns the second, a number from 0 to 59.', fn: ([v]) => timeParts(serialArg(v)).second },
  {
    name: 'NOW',
    sig: 'NOW()',
    desc: 'Returns the current date and time formatted as a date and time.',
    volatile: true,
    fn: (_a, ctx) => ctx.host.now()
  },
  {
    name: 'TODAY',
    sig: 'TODAY()',
    desc: 'Returns the current date formatted as a date.',
    volatile: true,
    fn: (_a, ctx) => Math.floor(ctx.host.now())
  },
  {
    name: 'WEEKDAY',
    sig: 'WEEKDAY(serial_number, [return_type])',
    desc: 'Returns a number from 1 to 7 identifying the day of the week of a date.',
    fn: ([v, t]) => {
      const wd = weekday0(dayArg(v)) // 0 = Sunday
      const type = Math.trunc(numOr(t, 1))
      switch (type) {
        case 1:
        case 17:
          return wd + 1
        case 2:
        case 11:
          return ((wd + 6) % 7) + 1
        case 3:
          return (wd + 6) % 7
        case 12:
          return ((wd + 5) % 7) + 1
        case 13:
          return ((wd + 4) % 7) + 1
        case 14:
          return ((wd + 3) % 7) + 1
        case 15:
          return ((wd + 2) % 7) + 1
        case 16:
          return ((wd + 1) % 7) + 1
      }
      throw ERR.NUM
    }
  },
  {
    name: 'WEEKNUM',
    sig: 'WEEKNUM(serial_number, [return_type])',
    kinds: 'xy',
    desc: 'Returns the week number in the year.',
    fn: ([v, t]) => {
      const serial = dayArg(v)
      const type = Math.trunc(numOr(t, 1))
      if (type === 21) return isoWeek(serial)
      const startDay: Record<number, number> = { 1: 0, 17: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6 }
      const sd = startDay[type]
      if (sd === undefined) throw ERR.NUM
      const p = partsOf(serial)
      const jan1 = dateToSerial(p.year, 1, 1)
      const offset = (weekday0(jan1) - sd + 7) % 7
      return Math.floor((serial - jan1 + offset) / 7) + 1
    }
  },
  {
    name: 'ISOWEEKNUM',
    sig: 'ISOWEEKNUM(date)',
    desc: 'Returns the ISO week number in the year for a given date.',
    fn: ([v]) => isoWeek(dayArg(v))
  },
  {
    name: 'EDATE',
    sig: 'EDATE(start_date, months)',
    kinds: 'x',
    desc: 'Returns the serial number of the date that is the indicated number of months before or after the start date.',
    fn: ([s, m]) => addMonths(dayArg(s), num(m), false)
  },
  {
    name: 'EOMONTH',
    sig: 'EOMONTH(start_date, months)',
    kinds: 'x',
    desc: 'Returns the serial number of the last day of the month before or after a specified number of months.',
    fn: ([s, m]) => addMonths(dayArg(s), num(m), true)
  },
  {
    name: 'DATEDIF',
    sig: 'DATEDIF(start_date, end_date, unit)',
    desc: 'Calculates the number of days, months, or years between two dates.',
    fn: ([s, e, u]) => {
      const a = dayArg(s)
      const b = dayArg(e)
      if (a > b) throw ERR.NUM
      const pa = partsOf(a)
      const pb = partsOf(b)
      const unit = str(u).toUpperCase()
      let months = (pb.year - pa.year) * 12 + (pb.month - pa.month)
      if (pb.day < pa.day) months--
      switch (unit) {
        case 'D':
          return b - a
        case 'M':
          return months
        case 'Y':
          return Math.floor(months / 12)
        case 'YM':
          return months % 12
        case 'MD': {
          let d = pb.day - pa.day
          if (d < 0) {
            const pm = pb.month === 1 ? 12 : pb.month - 1
            const py = pb.month === 1 ? pb.year - 1 : pb.year
            d += daysInMonth(py, pm)
          }
          return d
        }
        case 'YD': {
          // 29 February is 1 March in other years
          let start = dateToSerial(pb.year, pa.month, pa.day)
          if (start > b) start = dateToSerial(pb.year - 1, pa.month, pa.day)
          return b - start
        }
      }
      throw ERR.NUM
    }
  },
  {
    name: 'DATEVALUE',
    sig: 'DATEVALUE(date_text)',
    desc: 'Converts a date in the form of text to a number that represents the date in Microsoft Excel date-time code.',
    fn: ([t]) => {
      return Math.floor(dateTimeText(t))
    }
  },
  {
    name: 'TIMEVALUE',
    sig: 'TIMEVALUE(time_text)',
    desc: 'Converts a text time to an Excel serial number for a time, a number from 0 (12:00:00 AM) to 0.999988426 (11:59:59 PM).',
    fn: ([t]) => {
      const v = dateTimeText(t)
      return v - Math.floor(v)
    }
  },
  {
    name: 'NETWORKDAYS',
    sig: 'NETWORKDAYS(start_date, end_date, [holidays])',
    desc: 'Returns the number of whole workdays between two dates.',
    kinds: 'xxz',
    fn: ([s, e, h], ctx) => networkDays(dayArg(s), dayArg(e), weekendMask(undefined), holidaySet(h, ctx))
  },
  {
    name: 'NETWORKDAYS.INTL',
    sig: 'NETWORKDAYS.INTL(start_date, end_date, [weekend], [holidays])',
    desc: 'Returns the number of whole workdays between two dates with custom weekend parameters.',
    kinds: 'xxoz',
    fn: ([s, e, w, h], ctx) => {
      if (isErr(w)) throw ERR.VALUE
      return networkDays(dayArg(s), dayArg(e), weekendMask(w), holidaySet(h, ctx))
    }
  },
  {
    name: 'WORKDAY',
    sig: 'WORKDAY(start_date, days, [holidays])',
    desc: 'Returns the serial number of the date before or after a specified number of workdays.',
    kinds: 'xxz',
    fn: ([s, d, h], ctx) => workday(dayArg(s), num(d), weekendMask(undefined), holidaySet(h, ctx))
  },
  {
    name: 'WORKDAY.INTL',
    sig: 'WORKDAY.INTL(start_date, days, [weekend], [holidays])',
    desc: 'Returns the serial number of the date before or after a specified number of workdays with custom weekend parameters.',
    kinds: 'xxoz',
    fn: ([s, d, w, h], ctx) => {
      if (isErr(w)) throw ERR.NUM
      return workday(dayArg(s), num(d), weekendMask(w), holidaySet(h, ctx))
    }
  },
  {
    name: 'DAYS',
    sig: 'DAYS(end_date, start_date)',
    desc: 'Returns the number of days between the two dates.',
    fn: ([e, s]) => {
      const toDay = (v: Scalar) => (typeof v === 'string' ? Math.floor(parseDateText(v)) : dayArg(v))
      return toDay(e) - toDay(s)
    }
  },
  {
    name: 'DAYS360',
    sig: 'DAYS360(start_date, end_date, [method])',
    desc: 'Returns the number of days between two dates based on a 360-day year (twelve 30-day months).',
    fn: ([s, e, m]) => {
      const a = partsOf(dayArg(s))
      const b = partsOf(dayArg(e))
      if (typeof m === 'string') throw ERR.VALUE
      const european = !!numOr(m, 0)
      let d1 = a.day
      let d2 = b.day
      let m2 = b.month
      let y2 = b.year
      if (european) {
        d1 = Math.min(d1, 30)
        d2 = Math.min(d2, 30)
      } else {
        if (d1 === 31 || isLastDayOfFeb(a)) d1 = 30
        if (d2 === 31) {
          if (d1 < 30) {
            d2 = 1
            m2++
            if (m2 > 12) {
              m2 = 1
              y2++
            }
          } else d2 = 30
        }
      }
      return (y2 - a.year) * 360 + (m2 - a.month) * 30 + (d2 - d1)
    }
  },
  {
    name: 'YEARFRAC',
    sig: 'YEARFRAC(start_date, end_date, [basis])',
    kinds: 'xxy',
    desc: 'Returns the year fraction representing the number of whole days between start_date and end_date.',
    fn: ([s, e, b]) => {
      const basis = Math.trunc(numOr(b, 0))
      if (basis < 0 || basis > 4) throw ERR.NUM
      return yearFrac(dayArg(s), dayArg(e), basis)
    }
  }
])

function isoWeek(serial: number): number {
  // Week days as Excel counts them, also before the fictitious 29 February 1900.
  const thursday = serial - ((weekday0(serial) + 6) % 7) + 3
  if (thursday < 1) return 52
  return 1 + Math.floor((thursday - dateToSerial(partsOf(thursday).year, 1, 1)) / 7)
}

export { daysInMonth, isLeap, partsOf, makeDate, addMonths }
void Matrix
void RefValue

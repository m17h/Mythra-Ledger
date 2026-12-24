/**
 * Excel 1900 date system helpers. Serial 1 = 1900-01-01. Serial 60 is the
 * fictitious 1900-02-29 (Lotus bug) that Excel preserves; serial 61 = 1900-03-01.
 * Times are fractional days. All conversions use UTC to avoid DST issues.
 */

const MS_PER_DAY = 86_400_000
/** Date.UTC(1899, 11, 30): serial 0 for dates on/after 1900-03-01. */
const EPOCH = Date.UTC(1899, 11, 30)

export function dateToSerial(year: number, month: number, day: number): number {
  // month is 1-based. Date.UTC normalizes overflow (month 13, day 0, ...), like Excel's DATE.
  const ms = Date.UTC(year, month - 1, day)
  let serial = Math.round((ms - EPOCH) / MS_PER_DAY)
  if (serial <= 60) serial -= 1 // before 1900-03-01: shift for the phantom Feb 29
  if (year === 1900 && ((month === 2 && day === 29) || (month === 3 && day === 0))) return 60
  return serial
}

export function timeToSerial(h: number, m: number, s: number): number {
  return (h * 3600 + m * 60 + s) / 86400
}

export interface DateParts {
  year: number
  month: number
  day: number
  hour: number
  minute: number
  second: number
  /** milliseconds */
  ms: number
  /** 0 = Sunday */
  weekday: number
}

export function serialToParts(serial: number): DateParts {
  let whole = Math.floor(serial)
  let frac = serial - whole
  // round to nearest millisecond to avoid 23:59:59.999 artefacts
  let totalMs = Math.round(frac * MS_PER_DAY)
  if (totalMs >= MS_PER_DAY) {
    whole += 1
    totalMs -= MS_PER_DAY
  }
  frac = totalMs
  let year: number, month: number, day: number, weekday: number
  if (whole === 0) {
    // Excel shows serial 0 as the fictitious "1/0/1900" (a Saturday: WEEKDAY(0) = 7).
    year = 1900
    month = 1
    day = 0
    weekday = 6
  } else if (whole === 60) {
    year = 1900
    month = 2
    day = 29
    weekday = 3
  } else {
    const adj = whole < 60 ? whole + 1 : whole
    const d = new Date(EPOCH + adj * MS_PER_DAY)
    year = d.getUTCFullYear()
    month = d.getUTCMonth() + 1
    day = d.getUTCDate()
    weekday = d.getUTCDay()
  }
  const hour = Math.floor(frac / 3_600_000)
  const minute = Math.floor((frac % 3_600_000) / 60_000)
  const second = Math.floor((frac % 60_000) / 1000)
  const ms = frac % 1000
  // Excel weekdays follow the serial (WEEKDAY(1) = Sunday even though 1900-01-01 was a Monday),
  // which also matches the real calendar from 1900-03-01 on.
  if (whole >= 0) weekday = (whole + 6) % 7
  return { year, month, day, hour, minute, second, ms, weekday }
}

/** Current local date/time as a serial (for NOW/TODAY). */
export function nowSerial(): number {
  const d = new Date()
  return (
    dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()) +
    timeToSerial(d.getHours(), d.getMinutes(), d.getSeconds() + d.getMilliseconds() / 1000)
  )
}

export function todaySerial(): number {
  const d = new Date()
  return dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate())
}

export function jsDateToSerial(d: Date): number {
  return (
    dateToSerial(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()) +
    timeToSerial(d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds() + d.getUTCMilliseconds() / 1000)
  )
}

export function serialToJsDate(serial: number): Date {
  const p = serialToParts(serial)
  return new Date(Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second, p.ms))
}

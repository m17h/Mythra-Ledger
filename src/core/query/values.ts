/** Values of a query: types, reading text written in a language's way, comparing. */
import { dateToSerial, serialToParts } from '../model/dates'
import { isError, type CellValue, type ErrorCode } from '../model/types'
import type { QueryType } from './types'

export const err = (code: ErrorCode = '#VALUE!'): CellValue => ({ type: 'error', code })
export { isError }

interface LocaleInfo { decimal: string; group: string; order: ('day' | 'month' | 'year')[]; months: Map<string, number>; short: Intl.DateTimeFormat; am: string; pm: string }
const locales = new Map<string, LocaleInfo>()
const key = (s: string): string => s.toLowerCase().replace(/\./g, '')

export function localeInfo(locale = 'en-US'): LocaleInfo {
  let l = locales.get(locale)
  if (l) return l
  let tag = locale
  try { Intl.getCanonicalLocales(tag) } catch { tag = 'en-US' }
  const n = new Intl.NumberFormat(tag, { useGrouping: true, numberingSystem: 'latn' }).formatToParts(1234567.5)
  const opts = { timeZone: 'UTC', calendar: 'gregory', numberingSystem: 'latn' } as const
  const short = new Intl.DateTimeFormat(tag, { ...opts, year: 'numeric', month: 'numeric', day: 'numeric' })
  const months = new Map<string, number>()
  for (const style of ['long', 'short'] as const) for (let m = 0; m < 12; m++) for (const extra of [{}, { day: 'numeric' as const }]) for (const t of [tag, 'en-US']) {
    const name = new Intl.DateTimeFormat(t, { ...opts, month: style, ...extra }).formatToParts(Date.UTC(2003, m, 5)).find((p) => p.type === 'month')?.value
    if (name && !months.has(key(name))) months.set(key(name), m + 1)
  }
  const half = (h: number) => key(new Intl.DateTimeFormat(tag, { ...opts, hour: 'numeric', hour12: true }).formatToParts(Date.UTC(2003, 1, 1, h)).find((p) => p.type === 'dayPeriod')?.value ?? '')
  l = {
    decimal: n.find((p) => p.type === 'decimal')?.value ?? '.', group: n.find((p) => p.type === 'group')?.value ?? ',',
    order: short.formatToParts(Date.UTC(2003, 10, 22)).flatMap((p) => (p.type === 'day' || p.type === 'month' || p.type === 'year' ? [p.type] : [])), months, short, am: half(9), pm: half(15)
  }
  locales.set(locale, l)
  return l
}

/** A number as people write it: 1,234.5  (12)  5%  $3  1.5e3, in the way of a locale. Undefined when it is none. */
export function readNumber(text: string, locale?: string): number | undefined {
  const { decimal, group } = localeInfo(locale)
  let t = text.trim().replace(/[\u00a0\u202f\u2009]/g, ' ')
  let sign = 1, percent = 0
  if (/^\(.*\)$/.test(t)) { sign = -1; t = t.slice(1, -1).trim() }
  while (/%$/.test(t)) { percent++; t = t.slice(0, -1).trim() }
  t = t.replace(/^([+\-\u2212]?)\s*\p{Sc}\s*/u, '$1').replace(/\s*\p{Sc}$/u, '').replace(/^\u2212/, '-').replace(/^([+-]?\d.*)-$/, '-$1')
  const g = /\s/.test(group) ? ' ' : group
  const m = /^([+-]?)(.*?)(?:[eE]([+-]?\d+))?$/.exec(t)!
  const [whole, part, ...rest] = m[2].split(decimal)
  if (rest.length || (part !== undefined && !/^\d*$/.test(part))) return undefined
  const digits = g ? whole.split(g).join('') : whole
  if (!/^\d*$/.test(digits) || !(digits || part)) return undefined
  // "1,5" in English is no number; "1,234" is.
  if (g && whole.includes(g) && !new RegExp(`^\\d{1,3}(?:${g === ' ' ? ' ' : `\\${g}`}\\d{2,3})+$`).test(whole)) return undefined
  const v = Number(`${digits || '0'}.${part || '0'}${m[3] ? `e${m[3]}` : ''}`)
  return Number.isFinite(v) ? (sign * (m[1] === '-' ? -v : v)) / 100 ** percent : undefined
}

function readTime(text: string, locale?: string): number | undefined {
  const { am, pm } = localeInfo(locale)
  const m = /^(\d{1,2})(?::(\d{2}))?(?::(\d{2})(?:[.,](\d{1,9}))?)?\s*(\D*)$/.exec(text.trim())
  if (!m) return undefined
  const half = key(m[5].trim())
  let h = Number(m[1])
  if (!m[2] && !half) return undefined
  if (half) {
    if (h < 1 || h > 12) return undefined
    if (half === 'pm' || half === 'p' || (pm && half === pm)) h = (h % 12) + 12
    else if (half === 'am' || half === 'a' || (am && half === am)) h %= 12
    else return undefined
  }
  const min = Number(m[2] ?? 0), s = Number(m[3] ?? 0)
  if (h > 24 || min > 59 || s > 59) return undefined
  return (h * 3600 + min * 60 + s + (m[4] ? Number(`0.${m[4]}`) : 0)) / 86400
}

const fullYear = (y: string): number => (y.length <= 2 ? Number(y) + (Number(y) < 50 ? 2000 : 1900) : Number(y))
function serial(y: number, m: number, d: number): number | undefined {
  if (y < 1900 || y > 9999 || m < 1 || m > 12 || d < 1 || d > new Date(Date.UTC(y, m, 0)).getUTCDate()) return undefined
  return dateToSerial(y, m, d)
}

/** A date, a time or both, as a serial number. */
export function readDate(text: string, locale?: string): number | undefined {
  const t = text.trim().replace(/[\u200e\u200f]/g, '').replace(/[\u00a0\u202f]/g, ' ')
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)\s*(Z|[+-]\d{2}:?\d{2})?)?$/i.exec(t)
  if (iso) {
    const day = serial(Number(iso[1]), Number(iso[2]), Number(iso[3])), time = iso[4] ? readTime(iso[4]) : 0
    return day === undefined || time === undefined ? undefined : day + time
  }
  const compact = /^(\d{4})(\d{2})(\d{2})$/.exec(t)
  if (compact) return serial(Number(compact[1]), Number(compact[2]), Number(compact[3]))
  // The time is behind the date, if there is one.
  const time = /(?:^|[\s,]+)(\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d+)?)?(?:\s*[^\d\s:]+(?:\s*[mM]\.?)?)?|\d{1,2}\s*[ap]\.?m\.?)$/i.exec(t)
  const clock = time ? readTime(time[1], locale) : 0
  if (clock === undefined) return undefined
  const day = time ? t.slice(0, time.index).trim() : t
  if (!day) return time ? clock : undefined
  const { order, months } = localeInfo(locale)
  const parts = day.split(/[\s,./\-年月日]+/).filter(Boolean)
  let y: number | undefined, m: number | undefined, d: number | undefined
  const named = parts.findIndex((p) => months.has(key(p)))
  if (named >= 0) {
    m = months.get(key(parts[named]))
    const rest = parts.filter((p, i) => i !== named && /^\d+(?:st|nd|rd|th)?$/i.test(p)).map((p) => p.replace(/\D/g, ''))
    if (rest.length === 2) { const first = rest[0].length === 4; y = fullYear(rest[first ? 0 : 1]); d = Number(rest[first ? 1 : 0]) }
    else if (rest.length === 1 && rest[0].length === 4) { y = Number(rest[0]); d = 1 }
    else return undefined
  } else {
    if (parts.length !== 3 || !parts.every((p) => /^\d{1,4}$/.test(p)) || parts.slice(1).some((p) => p.length === 3)) return undefined
    const by = parts[0].length === 4 ? ['year', 'month', 'day'] : order
    y = fullYear(parts[by.indexOf('year')]); m = Number(parts[by.indexOf('month')]); d = Number(parts[by.indexOf('day')])
  }
  const at = serial(y, m!, d!)
  return at === undefined ? undefined : at + clock
}

const pad = (n: number): string => String(n).padStart(2, '0')
/** To the second, against noise in the fraction. */
export function clockOf(v: number): { h: number; m: number; s: number } {
  const secs = Math.round((v - Math.floor(v)) * 86400) % 86400
  return { h: Math.floor(secs / 3600), m: Math.floor(secs / 60) % 60, s: secs % 60 }
}
function clockText(v: number, locale?: string): string {
  const { h, m, s } = clockOf(v)
  return /^en-US$/i.test(locale ?? 'en-US') ? `${h % 12 || 12}:${pad(m)}:${pad(s)} ${h < 12 ? 'AM' : 'PM'}` : `${pad(h)}:${pad(m)}:${pad(s)}`
}

/** A value as text, dates and numbers in the way of the locale. */
export function toText(v: CellValue, type: QueryType = 'any', locale?: string): string {
  if (v === null) return ''
  if (typeof v === 'boolean') return v ? 'true' : 'false'
  if (typeof v === 'string') return v
  if (typeof v !== 'number') return v.code
  if (type === 'time') return clockText(v, locale)
  if ((type === 'date' || type === 'datetime') && v >= 0 && v < 2958466) {
    const p = serialToParts(Math.floor(v)), day = localeInfo(locale).short.format(Date.UTC(p.year, p.month - 1, p.day))
    return type === 'date' ? day : `${day} ${clockText(v, locale)}`
  }
  const s = String(v), { decimal } = localeInfo(locale)
  return decimal === '.' ? s : s.replace('.', decimal)
}

const halfEven = (n: number): number => { const f = Math.floor(n), d = n - f; return d === 0.5 ? (f % 2 === 0 ? f : f + 1) : Math.round(n) }

/** Change Type of one value. Text that does not fit becomes an error; empty text is blank. */
export function toType(v: CellValue, type: QueryType, from: QueryType = 'any', locale?: string): CellValue {
  if (v === null || isError(v)) return v
  if (type === 'any') return v
  if (type === 'text') return toText(v, from, locale)
  if (typeof v === 'string' && v.trim() === '') return null
  switch (type) {
    case 'logical': {
      if (typeof v === 'boolean') return v
      if (typeof v === 'number') return v !== 0
      const t = v.trim().toLowerCase()
      return t === 'true' ? true : t === 'false' ? false : err()
    }
    case 'date': case 'time': case 'datetime': {
      if (typeof v === 'boolean') return err()
      const n = typeof v === 'number' ? v : readDate(v, locale) ?? readNumber(v, locale)
      if (n === undefined || n < 0 || n >= 2958466) return err()
      return type === 'date' ? Math.floor(n) : type === 'time' ? n - Math.floor(n) : n
    }
    default: {
      const n = typeof v === 'number' ? v : typeof v === 'boolean' ? Number(v) : readNumber(v, locale)
      if (n === undefined) return err()
      return type === 'integer' ? halfEven(n) : type === 'currency' ? halfEven(n * 1e4) / 1e4 : n
    }
  }
}

const rank = (v: CellValue): number => (v === null ? 0 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 4)
/** Order of values as in Excel's query editor: blanks first, text by character code, so capitals before small letters. */
export function compare(a: CellValue, b: CellValue): number {
  const x = rank(a), y = rank(b)
  if (x !== y) return x - y
  if (x === 0 || x === 4) return 0
  return (a as number) < (b as number) ? -1 : (a as number) > (b as number) ? 1 : 0
}
/** Same value, for grouping and joining: text with its capitals. */
export const identity = (v: CellValue): string => (v === null ? '_' : typeof v === 'number' ? `n${v}` : typeof v === 'string' ? `s${v}` : typeof v === 'boolean' ? `b${v}` : `e${v.code}`)

/** The number format a loaded column gets. */
export const FORMATS: Partial<Record<QueryType, string>> = { date: 'm/d/yyyy', datetime: 'm/d/yyyy h:mm', time: 'h:mm:ss AM/PM', currency: '$#,##0.00_);($#,##0.00)', percent: '0.00%', text: '@' }

/** What type the values of a column have in common, for text that comes without types. */
export function guessType(values: Iterable<CellValue>, locale?: string): QueryType {
  let seen: QueryType | undefined
  for (const v of values) {
    if (v === null || v === '') continue
    let t: QueryType
    if (typeof v === 'number') t = Number.isInteger(v) ? 'integer' : 'number'
    else if (typeof v === 'boolean') t = 'logical'
    else if (typeof v !== 'string') continue
    else if (/^(?:true|false)$/i.test(v.trim())) t = 'logical'
    else {
      const n = readNumber(v, locale)
      // 007 and long card numbers are text: turned into numbers they would lose digits.
      if (n !== undefined) t = /^\s*0\d/.test(v) || v.replace(/\D/g, '').length > 15 ? 'text' : /%\s*$/.test(v) ? 'percent' : Number.isInteger(n) && !/\p{Sc}/u.test(v) ? 'integer' : 'number'
      else { const d = readDate(v, locale); t = d === undefined ? 'text' : /:/.test(v) || /\d\s*[ap]\.?m\b/i.test(v) ? (d < 1 ? 'time' : 'datetime') : 'date' }
    }
    if (t === 'text') return 'text'
    if (seen === undefined || seen === t) seen = t
    else if ((seen === 'integer' && t === 'number') || (seen === 'number' && t === 'integer')) seen = 'number'
    else if ((seen === 'date' && t === 'datetime') || (seen === 'datetime' && t === 'date')) seen = 'datetime'
    else return 'text'
  }
  return seen ?? 'any'
}

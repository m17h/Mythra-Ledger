/**
 * The user's region: how numbers, dates and currency are typed and shown, and which signs formulas are written with.
 * Workbooks and files never depend on it; they hold plain values, format codes and formulas in the invariant (US) form.
 *
 * Every thread of the app has its own copy of this module; the region is set there with `setUserRegion`. Two readings:
 * `region()` is what texts are typed and shown in, `userRegion()` what the calculation converts texts with. They
 * differ only inside `inInvariant`, which Claude's tools run in: they read and write the invariant form, while
 * formulas keep giving what the user sees.
 */
import { tagOfLcid } from './lcid'

export type DateOrder = 'mdy' | 'dmy' | 'ymd'

export interface DateNames { months: string[]; monthsShort: string[]; days: string[]; daysShort: string[]; /** Before and after noon. */ am: string; pm: string }

export interface Region extends DateNames {
  tag: string
  decimal: string
  thousands: string
  /** Digits stand in groups of two before the last three: 12,34,567. */
  indian: boolean
  /** Between the arguments of a function, and between the fields of a CSV file. */
  list: string
  /** Between the columns of an array constant; rows are separated by ";" everywhere. */
  arrayColumn: string
  order: DateOrder
  dateSep: string
  timeSep: string
  /** Format codes, with their separators as literal characters. */
  shortDate: string
  longDate: string
  longTime: string
  currency: { symbol: string; before: boolean; space: boolean; digits: number }
  /** 0 = Sunday. */
  firstDay: number
}

export const US: Region = Object.freeze({
  tag: 'en-US', decimal: '.', thousands: ',', indian: false, list: ',', arrayColumn: ',', order: 'mdy', dateSep: '/', timeSep: ':',
  shortDate: 'm/d/yyyy', longDate: 'dddd, mmmm d, yyyy', longTime: 'h:mm:ss AM/PM',
  currency: { symbol: '$', before: true, space: false, digits: 2 }, firstDay: 0,
  months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  monthsShort: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  daysShort: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], am: 'AM', pm: 'PM'
}) as Region

let user: Region = US
let shown: Region = US
let depth = 0
const watchers: (() => void)[] = []

/** For module-wide caches of what texts mean. */
export const onRegionChange = (fn: () => void): void => void watchers.push(fn)

export const region = (): Region => shown
export const userRegion = (): Region => user

/** Sets the region of this thread. False when it is the one that was set already. */
export function setUserRegion(r: Region): boolean {
  if (r === user || JSON.stringify(r) === JSON.stringify(user)) return false
  // The US form is one object, so that comparing with it is enough to skip every conversion.
  user = JSON.stringify(r) === JSON.stringify(US) ? US : r
  if (!depth) shown = user
  for (const w of watchers) w()
  return true
}

/** Runs `fn` with texts read and written in the invariant form (Claude's tools). `fn` must not be asynchronous. */
export function inInvariant<T>(fn: () => T): T {
  return inRegion(US, fn)
}
/** The same for texts with the signs of another region: those of cells an action was recorded with. */
export function inRegion<T>(r: Region, fn: () => T): T {
  const was = shown
  depth++
  shown = r
  try {
    return fn()
  } finally {
    shown = --depth ? was : user
  }
}

// ---------------------------------------------------------------------------
// Names of months and days
// ---------------------------------------------------------------------------

/** What Windows (and so Excel) calls them where the tables of the browser differ. */
const OWN: Record<string, Partial<DateNames>> = {
  el: { months: ['Ιανουάριος', 'Φεβρουάριος', 'Μάρτιος', 'Απρίλιος', 'Μάιος', 'Ιούνιος', 'Ιούλιος', 'Αύγουστος', 'Σεπτέμβριος', 'Οκτώβριος', 'Νοέμβριος', 'Δεκέμβριος'] },
  es: { monthsShort: ['ene.', 'feb.', 'mar.', 'abr.', 'may.', 'jun.', 'jul.', 'ago.', 'sep.', 'oct.', 'nov.', 'dic.'], daysShort: ['do.', 'lu.', 'ma.', 'mi.', 'ju.', 'vi.', 'sá.'] }
}
const DOTTED = new Set(['fr', 'hu'])
const EN: DateNames = { months: US.months, monthsShort: US.monthsShort, days: US.days, daysShort: US.daysShort, am: 'AM', pm: 'PM' }
const names = new Map<string, DateNames>()

/** The names in the language of a tag, as Excel shows them: the plain form of the month, also beside a day. */
export function dateNames(tag: string): DateNames {
  const language = tag.split('-')[0].toLowerCase()
  if (language === 'en') return EN
  let n = names.get(tag)
  if (n) return n
  const list = (o: Intl.DateTimeFormatOptions, count: number, at: (i: number) => number) => {
    const f = new Intl.DateTimeFormat(tag, { timeZone: 'UTC', calendar: 'gregory', numberingSystem: 'latn', ...o })
    return Array.from({ length: count }, (_, i) => f.format(at(i)))
  }
  const month = (i: number) => Date.UTC(2003, i, 5)
  const day = (i: number) => Date.UTC(2003, 1, 2 + i)
  const half = new Intl.DateTimeFormat(tag, { timeZone: 'UTC', numberingSystem: 'latn', hour: 'numeric', hourCycle: 'h12' })
  const noon = (hour: number, us: string) => half.formatToParts(Date.UTC(2003, 0, 5, hour)).find((p) => p.type === 'dayPeriod')?.value.replace(/\s/g, ' ') || us
  const short = (t: string) => (DOTTED.has(language) ? t : t.replace(/\.$/, ''))
  n = {
    months: list({ month: 'long' }, 12, month), monthsShort: list({ month: 'short' }, 12, month).map(short),
    days: list({ weekday: 'long' }, 7, day), daysShort: list({ weekday: 'short' }, 7, day).map(short), am: noon(9, 'AM'), pm: noon(21, 'PM')
  }
  if (language === 'de') n.monthsShort[2] = 'Mrz'
  if (language === 'ru') n.months = n.months.map((m) => m[0].toUpperCase() + m.slice(1))
  Object.assign(n, OWN[language])
  names.set(tag, n)
  return n
}

/** The names a format code asks for with its language ([$-407]); undefined when it names none we know. */
export function namesOfCode(lcid: string): DateNames | undefined {
  const tag = tagOfLcid(lcid)
  return tag ? dateNames(tag) : undefined
}

// ---------------------------------------------------------------------------
// Regions
// ---------------------------------------------------------------------------

const EURO = 'AT BE BG CY DE EE ES FI FR GR HR IE IT LT LU LV MC MT NL PT SI SK SM VA'
const MONEY: Record<string, string> = {
  US: 'USD', GB: 'GBP', CH: 'CHF', LI: 'CHF', SE: 'SEK', NO: 'NOK', DK: 'DKK', IS: 'ISK', PL: 'PLN', CZ: 'CZK', HU: 'HUF', RO: 'RON', RS: 'RSD', UA: 'UAH', RU: 'RUB', TR: 'TRY',
  JP: 'JPY', CN: 'CNY', TW: 'TWD', HK: 'HKD', KR: 'KRW', IN: 'INR', SG: 'SGD', MY: 'MYR', ID: 'IDR', PH: 'PHP', TH: 'THB', VN: 'VND', AU: 'AUD', NZ: 'NZD', CA: 'CAD', MX: 'MXN', BR: 'BRL',
  AR: 'ARS', CL: 'CLP', CO: 'COP', PE: 'PEN', ZA: 'ZAR', IL: 'ILS', AE: 'AED', SA: 'SAR', EG: 'EGP'
}
for (const c of EURO.split(' ')) MONEY[c] = 'EUR'
const SUNDAY = new Set('US CA MX BR AR CO PE CL JP KR TW HK IN IL ZA SA TH PH ID SG'.split(' '))
const SATURDAY = new Set(['EG', 'AE'])

/** Signs a region can be given by hand (Options), or by the settings of Windows. */
export interface RegionOverrides {
  decimal?: string
  thousands?: string
  indian?: boolean
  am?: string
  pm?: string
  list?: string
  /** Format codes. */
  shortDate?: string
  longDate?: string
  longTime?: string
  timeSep?: string
  firstDay?: number
  currency?: Partial<Region['currency']>
}

export const validTag = (tag: string): boolean => {
  try { return Intl.DateTimeFormat.supportedLocalesOf(tag).length > 0 } catch { return false }
}

/** Text as it stands in a format code: signs that mean nothing there stay, everything else is escaped or quoted. */
const literal = (s: string): string => (/^[ ,-]*$/.test(s) ? s : s.length === 1 ? `\\${s}` : `"${s.replace(/"/g, '')}"`)

/** What the parts of a date or time written by the browser look like as a format code. */
function codeOf(f: Intl.DateTimeFormat, month: string): string {
  const half = f.resolvedOptions().hour12
  return f.formatToParts(Date.UTC(2003, 2, 5, 9, 7, 8)).map((p) => {
    const two = p.value.length > 1
    switch (p.type) {
      case 'year': return 'yyyy'
      case 'month': return /^\d+$/.test(p.value) ? (two ? 'mm' : 'm') : month
      case 'day': return two ? 'dd' : 'd'
      case 'weekday': return 'dddd'
      case 'hour': return two && !half ? 'hh' : 'h'
      case 'minute': return 'mm'
      case 'second': return 'ss'
      case 'dayPeriod': return 'AM/PM'
      case 'literal': return p.value === ':' ? ':' : literal(p.value.replace(/[\u200e\u200f]/g, '').replace(/[\u00a0\u202f]/g, ' '))
      default: return ''
    }
  }).join('').trim()
}

export const orderOf = (code: string): DateOrder => {
  const at = (c: string) => code.toLowerCase().indexOf(c)
  return at('y') < at('d') && at('y') < at('m') ? 'ymd' : at('d') < at('m') ? 'dmy' : 'mdy'
}

/** The first sign between two parts of a date code. */
const sepOf = (code: string): string => {
  const s = code.replace(/["\\\s]/g, '').replace(/^[dmy]+/i, '')[0] ?? '/'
  return /[dmy]/i.test(s) ? '/' : s
}

/** The region of a language tag ("de-DE"), with what the user set differently. An unknown tag gives the US form. */
export function regionOf(tag: string, own: RegionOverrides = {}): Region {
  const known = validTag(tag)
  const loc = known ? new Intl.Locale(tag).maximize() : new Intl.Locale('en-US')
  const country = loc.region ?? 'US'
  const us = !known || (loc.language === 'en' && country === 'US')
  const options = { timeZone: 'UTC', calendar: 'gregory', numberingSystem: 'latn' } as const
  let base: Region
  if (us) base = { ...US }
  else {
    const n = new Intl.NumberFormat(tag, { useGrouping: true, numberingSystem: 'latn' }).formatToParts(1234567.5)
    const decimal = n.find((p) => p.type === 'decimal')?.value ?? '.'
    const code = MONEY[country] ?? 'USD'
    const money = new Intl.NumberFormat(tag, { style: 'currency', currency: code, currencyDisplay: 'narrowSymbol', numberingSystem: 'latn' })
    const parts = money.formatToParts(1.5)
    const at = parts.findIndex((p) => p.type === 'currency')
    const before = at < parts.findIndex((p) => p.type === 'integer')
    // The short style has the zeros people write there, but often a year of two digits.
    const shortDate = codeOf(new Intl.DateTimeFormat(tag, { ...options, dateStyle: 'short' }), 'mm').replace(/^\\?[.\s]+|(\\[.]|[\s.]|".*")+$/g, '')
    base = {
      tag, ...dateNames(tag), decimal, thousands: n.find((p) => p.type === 'group')?.value ?? (decimal === ',' ? '.' : ','),
      indian: n.filter((p) => p.type === 'integer')[1]?.value.length === 2,
      list: decimal === ',' || loc.language !== 'en' && country === 'CH' ? ';' : ',', arrayColumn: ',',
      order: 'dmy', dateSep: '/', timeSep: ':', shortDate,
      longDate: codeOf(new Intl.DateTimeFormat(tag, { ...options, dateStyle: 'full' }), 'mmmm'),
      longTime: 'hh:mm:ss',
      currency: { symbol: (parts[at]?.value ?? code).replace(/[\u200e\u200f]/g, ''), before, space: parts.some((p, i) => Math.abs(i - at) === 1 && p.type === 'literal' && /\s/.test(p.value)), digits: money.resolvedOptions().maximumFractionDigits ?? 2 },
      firstDay: SUNDAY.has(country) ? 0 : SATURDAY.has(country) ? 6 : 1
    }
    const time = new Intl.DateTimeFormat(tag, { ...options, timeStyle: 'medium' })
    base.timeSep = time.formatToParts(0).find((p) => p.type === 'literal' && /^[:.]$/.test(p.value))?.value ?? ':'
    base.longTime = codeOf(time, 'm').replace(/\\\./g, ':')
    // "9 h 07 min 08 s" and the like: Windows shows the digits with colons.
    if (!/^(AM\/PM\s*)?h+:mm:ss(\s*AM\/PM)?$/.test(base.longTime)) base.longTime = 'hh:mm:ss'
  }
  const { currency, ...rest } = own
  const r: Region = { ...base, ...Object.fromEntries(Object.entries(rest).filter(([, v]) => v !== undefined && v !== '')), currency: { ...base.currency, ...currency } }
  if (r.thousands === r.decimal) r.thousands = r.decimal === ',' ? '.' : ','
  // One sign cannot be both; Excel takes the semicolon then.
  if (r.list === r.decimal || r.list.length !== 1) r.list = ';'
  r.arrayColumn = r.decimal !== ',' ? ',' : /^(de|fr)/.test(r.tag) ? '.' : '\\'
  if (r.shortDate !== US.shortDate) { r.order = orderOf(r.shortDate); r.dateSep = sepOf(r.shortDate) }
  return JSON.stringify(r) === JSON.stringify(US) ? US : r
}

// ---------------------------------------------------------------------------
// Settings of Windows
// ---------------------------------------------------------------------------

/** A date or time picture of Windows ("dd.MM.yyyy", "h:mm:ss tt") as a format code. */
export function codeOfPicture(picture: string, time = false): string {
  let out = ''
  for (const m of picture.matchAll(/'((?:[^']|'')*)'|(d+|M+|y+|g+|H+|h+|m+|s+|t+)|([^])/g)) {
    if (m[1] !== undefined) out += literal(m[1].replace(/''/g, "'"))
    else if (m[2]) out += m[2][0] === 't' ? 'AM/PM' : m[2][0] === 'g' ? '' : m[2][0] === 'y' ? (m[2].length < 3 ? 'yy' : 'yyyy') : m[2].toLowerCase()
    else out += time && /[:.]/.test(m[3]) ? ':' : m[3] === '/' ? '\\/' : literal(m[3])
  }
  return out.trim()
}

/** The region of `HKCU\Control Panel\International`, whose values are given by name. */
export function regionOfWindows(v: Record<string, string>, fallback: string): Region {
  const tag = v.LocaleName && validTag(v.LocaleName) ? v.LocaleName : fallback
  const day = parseInt(v.iFirstDayOfWeek ?? '', 10)
  const place = parseInt(v.iCurrency ?? '', 10)
  const digits = parseInt(v.iCurrDigits ?? '', 10)
  const plain = (c: string | undefined) => c && c.replace(/^\\\//, '/')
  const short = v.sShortDate && codeOfPicture(v.sShortDate)
  return regionOf(tag, {
    decimal: v.sDecimal, thousands: v.sThousand, list: v.sList, timeSep: v.sTime, indian: v.sGrouping ? /^3;2/.test(v.sGrouping) : undefined,
    // Where the clock has 24 hours Windows has no words for the halves of the day, and Excel shows the English ones.
    ...(v.s1159 !== undefined || v.s2359 !== undefined ? { am: v.s1159 || 'AM', pm: v.s2359 || 'PM' } : {}),
    // The US date is written with plain slashes in the code of the built-in format.
    shortDate: short === 'm\\/d\\/yyyy' ? 'm/d/yyyy' : plain(short), longDate: v.sLongDate && codeOfPicture(v.sLongDate), longTime: v.sTimeFormat && codeOfPicture(v.sTimeFormat, true),
    firstDay: day >= 0 && day <= 6 ? (day + 1) % 7 : undefined,
    currency: { ...(v.sCurrency ? { symbol: v.sCurrency } : {}), ...(place >= 0 && place <= 3 ? { before: place % 2 === 0, space: place > 1 } : {}), ...(digits >= 0 && digits <= 9 ? { digits } : {}) }
  })
}

// ---------------------------------------------------------------------------
// Settings of macOS
// ---------------------------------------------------------------------------

/** What the user changed in System Settings > Language & Region: the keys of the global preferences (main/region.ts reads them). */
export interface MacSettings {
  /** AppleICUNumberSymbols; its keys are the numbers ICU has for the signs. */
  decimal?: string
  thousands?: string
  /** AppleICUDateFormatStrings of the short and the full date, as ICU patterns. */
  shortDate?: string
  longDate?: string
  /** AppleICUForce24HourTime and AppleICUForce12HourTime. */
  hours?: 12 | 24
  /** AppleFirstWeekday, 1 = Sunday. */
  firstDay?: number
}

/** A date pattern of ICU ("dd.MM.y", "EEEE, d. MMMM y") as a format code; undefined when it has parts Excel has no letter for. */
export function codeOfIcu(pattern: string): string | undefined {
  let out = ''
  for (const m of pattern.matchAll(/'((?:[^']|'')*)'|([A-Za-z])\2*|([^])/g)) {
    const c = m[2], n = m[0].length
    if (m[1] !== undefined) out += literal(m[1].replace(/''/g, "'") || "'")
    else if (c === undefined) out += m[3] === '/' ? '\\/' : literal(m[3])
    else if (c === 'y' || c === 'u') out += n === 2 ? 'yy' : 'yyyy'
    else if (c === 'M' || c === 'L') out += 'm'.repeat(Math.min(n, 5))
    else if (c === 'd') out += 'd'.repeat(Math.min(n, 2))
    else if (c === 'E' || c === 'c') out += n > 3 ? 'dddd' : 'ddd'
    else if (c !== 'G') return undefined
  }
  out = out.trim()
  return /y/.test(out) && /m/.test(out) && /d/.test(out) ? out : undefined
}

export function regionOfMac(tag: string, m: MacSettings, own: RegionOverrides = {}): Region {
  const base = regionOf(tag, own), short = m.shortDate && codeOfIcu(m.shortDate), half = /AM\/PM/.test(base.longTime)
  return regionOf(tag, {
    decimal: m.decimal, thousands: m.thousands, shortDate: short === 'm\\/d\\/yyyy' ? 'm/d/yyyy' : short || undefined, longDate: (m.longDate && codeOfIcu(m.longDate)) || undefined,
    ...(m.hours === 24 && half ? { longTime: 'hh:mm:ss' } : m.hours === 12 && !half ? { longTime: 'h:mm:ss AM/PM' } : {}),
    ...(m.firstDay && m.firstDay >= 1 && m.firstDay <= 7 ? { firstDay: m.firstDay - 1 } : {}),
    ...Object.fromEntries(Object.entries(own).filter(([, v]) => v !== undefined))
  })
}

// ---------------------------------------------------------------------------
// Format codes of a region
// ---------------------------------------------------------------------------

const symbolCode = (c: Region['currency']): string => `"${c.symbol.replace(/"/g, '')}"`
const places = (n: number): string => (n > 0 ? '.' + '0'.repeat(n) : '')

/** The currency format of the region: "$"#,##0.00 or #,##0.00 "€". */
export function currencyCode(digits?: number, r: Region = region()): string {
  const c = r.currency
  const number = `#,##0${places(digits ?? c.digits)}`
  const gap = c.space ? ' ' : ''
  return c.before ? `${symbolCode(c)}${gap}${number}` : `${number}${gap}${symbolCode(c)}`
}

/** The accounting format, with the signs of the currency below each other. */
export function accountingCode(digits?: number, r: Region = region()): string {
  const c = r.currency
  const n = digits ?? c.digits
  const s = symbolCode(c)
  const dash = `"-"${'?'.repeat(n)}`
  if (c.before) return `_(${s}* #,##0${places(n)}_);_(${s}* (#,##0${places(n)});_(${s}* ${dash}_);_(@_)`
  return `_-* #,##0${places(n)} ${s}_-;\\-* #,##0${places(n)} ${s}_-;_-* ${dash} ${s}_-;_-@_-`
}

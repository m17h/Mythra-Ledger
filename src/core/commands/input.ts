import { dateToSerial, timeToSerial } from '../model/dates'
import type { CellValue, ErrorCode } from '../model/types'
import { tryParse, type Node as FormulaNode } from '../engine/parser'

export interface ParsedInput {
  /** Formula text without "=": input beginning with "=", or a "+"/"-" expression that parses as a formula. */
  formula?: string
  value: CellValue
  /** Number format implied by the input, e.g. "0%" for "12%", "m/d/yyyy" for "3/4/2025". */
  impliedFormat?: string
}

const ERRORS: ErrorCode[] = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#CONNECT!', '#BLOCKED!', '#BUSY!']

export interface ParseInputOptions {
  /**
   * True when `name` is a defined name or table the formula may refer to. Used to decide whether
   * input like "-Total" is a formula (=-Total) or plain text. Without it, bare names are text.
   */
  isName?: (name: string) => boolean
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/**
 * Interpret raw text typed into a cell the way Excel does (en-US locale).
 * - "=..." -> formula
 * - "+..." / "-..." that is not a number/date but parses as a formula -> formula (Excel: "+3+3" is =+3+3)
 * - "'..." -> forced text (apostrophe stripped)
 * - numbers: "1,234.5", "-3", "(42)", "1e5", "$1,200", "12%"
 * - booleans: TRUE / FALSE (any case)
 * - errors: "#N/A" etc.
 * - dates: "3/14/2025", "2025-03-14", "14-Mar-2025", "Mar 14, 2025", "3/14"
 * - times: "13:45", "1:45 PM", "13:45:10", and "3/14/2025 13:45"
 */
export function parseInput(raw: string, opts?: ParseInputOptions): ParsedInput {
  if (raw === '') return { value: null }
  if (raw.startsWith("'")) return { value: raw.slice(1) }
  if (raw.length > 1 && raw.startsWith('=')) return { formula: raw.slice(1), value: null }

  const t = raw.trim()
  const upper = t.toUpperCase()
  if (upper === 'TRUE') return { value: true }
  if (upper === 'FALSE') return { value: false }
  if ((ERRORS as string[]).includes(upper)) return { value: { type: 'error', code: upper as ErrorCode } }

  const num = parseNumberText(t)
  if (num) return num

  const dt = parseDateTimeText(t)
  if (dt) return dt

  if (raw.length > 1 && (raw[0] === '+' || raw[0] === '-') && isSignFormula(raw, opts)) return { formula: raw, value: null }

  return { value: raw }
}

/**
 * Excel turns input that starts with "+" or "-" into a formula when it is one ("+A1", "-3+3",
 * "-SUM(A:A)"). Text such as "- note", "-abc" or "+1 (555) 123" stays text: it must parse, every
 * bare name must be a known defined name/table (or a LET/LAMBDA parameter), and the space
 * (intersection) operator may only join references.
 */
function isSignFormula(raw: string, opts?: ParseInputOptions): boolean {
  const { ast } = tryParse(raw)
  if (!ast) return false
  const bound = new Set<string>()
  let ok = true
  const literal = (n: FormulaNode) => n.type === 'num' || n.type === 'str' || n.type === 'bool' || n.type === 'array' || n.type === 'err'
  const visit = (n: FormulaNode): void => {
    if (!ok) return
    switch (n.type) {
      case 'name':
        if (!bound.has(n.upper) && !(opts?.isName?.(n.name) ?? false)) ok = false
        return
      case 'struct':
        if (!n.spec.table || !(opts?.isName?.(n.spec.table) ?? false)) ok = false
        return
      case 'func':
        if (n.name === 'LET' || n.name === 'LAMBDA') {
          n.args.forEach((a, i) => {
            const param = n.name === 'LET' ? i % 2 === 0 && i < n.args.length - 1 : i < n.args.length - 1
            if (param && a.type === 'name') bound.add(a.upper)
          })
        }
        n.args.forEach((a, i) => {
          // LET/LAMBDA parameter declarations are not references
          if (a.type === 'name' && bound.has(a.upper) && (n.name === 'LET' || n.name === 'LAMBDA') && i < n.args.length - 1) return
          visit(a)
        })
        return
      case 'call':
        visit(n.callee)
        n.args.forEach(visit)
        return
      case 'unary':
      case 'postfix':
      case 'spill':
        visit(n.arg)
        return
      case 'bin':
        if (n.op === ' ' && (literal(n.left) || literal(n.right))) ok = false
        visit(n.left)
        visit(n.right)
        return
      case 'union':
        n.items.forEach(visit)
        return
    }
  }
  visit(ast)
  return ok
}

function parseNumberText(t: string): ParsedInput | null {
  let s = t
  let negative = false
  let currency: string | undefined
  let percent = false
  if (/^\(.*\)$/.test(s)) {
    negative = true
    s = s.slice(1, -1).trim()
  }
  if (s.startsWith('%') || s.endsWith('%')) {
    percent = true
    s = (s.startsWith('%') ? s.slice(1) : s.slice(0, -1)).trim()
  }
  if (s.startsWith('-')) {
    negative = !negative
    s = s.slice(1).trim()
  } else if (s.startsWith('+')) s = s.slice(1).trim()
  if (s.startsWith('$') || s.startsWith('€') || s.endsWith('€')) {
    const last = s.endsWith('€')
    currency = last ? '€' : s[0]
    s = (last ? s.slice(0, -1) : s.slice(1)).trim()
    if (s.startsWith('-')) {
      negative = !negative
      s = s.slice(1).trim()
    }
  }
  // "3 1/2" is a number with a fraction ("1/2" alone is a date)
  let fraction = 0
  let fractionFormat: string | undefined
  const f = /^([\d,]+) +(\d{1,5})\/(\d{1,5})$/.exec(s)
  if (f) {
    if (+f[3] === 0) return null
    fraction = +f[2] / +f[3]
    fractionFormat = f[3].length > 1 ? '# ??/??' : '# ?/?'
    s = f[1]
  }
  const hasThousands = s.includes(',')
  if (hasThousands && !/^[1-9]\d*(,\d{3,})+(\.\d*)?([eE][+-]?\d+)?$/.test(s)) return null
  s = s.replace(/,/g, '')
  if (!/^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(s)) return null
  let n = parseFloat(s)
  if (!isFinite(n) || (n !== 0 && Math.abs(n) < 2.2250738585072014e-308) || (n === 0 && /[1-9]/.test(s.replace(/[eE].*/, '')))) return null
  n += fraction
  if (negative) n = -n
  if (percent) n /= 100
  let impliedFormat: string | undefined
  if (currency === '$') impliedFormat = s.includes('.') ? '"$"#,##0.00' : '"$"#,##0'
  else if (currency) impliedFormat = s.includes('.') ? '[$€-x-euro2] #,##0.00' : '[$€-x-euro2] #,##0'
  else if (percent) impliedFormat = s.includes('.') || fraction ? '0.00%' : '0%'
  else if (fractionFormat) impliedFormat = fractionFormat
  else if (/e/i.test(s)) impliedFormat = '0.00E+00'
  else if (hasThousands) impliedFormat = s.includes('.') ? '#,##0.00' : '#,##0'
  return { value: n, impliedFormat }
}

function parseTimeText(t: string): { serial: number; format: string } | null {
  const m = /^(\d{1,4})(?::(\d{1,4})(?::(\d{1,4}))?)?(\.\d*)?(?:\s+([AaPp][Mm]?))?$/.exec(t)
  if (!m) return null
  const half = m[5]?.toLowerCase()
  if (m[2] === undefined && (!half || m[4] !== undefined)) return null
  let h = parseInt(m[1], 10)
  let min = m[2] ? parseInt(m[2], 10) : 0
  let sec = m[3] ? parseInt(m[3], 10) : 0
  let long = m[3] !== undefined
  // "2:24.5" is minutes and seconds
  const short = m[4] !== undefined && !long
  if (short) {
    sec = min
    min = h
    h = 0
    long = true
  }
  if (m[4]) sec += parseFloat('0' + m[4])
  // Only one part may exceed its range ("25:00", "0:75"), and none beside AM or PM.
  if ((h > 23 ? 1 : 0) + (min > 59 ? 1 : 0) + (sec >= 60 ? 1 : 0) > (half ? 0 : 1)) return null
  if (half) {
    if (h > 12) return null
    if (half.startsWith('p') && h !== 12) h += 12
    if (half.startsWith('a') && h === 12) h = 0
  }
  const serial = timeToSerial(h, min, sec)
  if (short) return { serial, format: 'mm:ss.0' }
  if (!half && serial >= 1) return { serial, format: '[h]:mm:ss' }
  return { serial, format: half ? (long ? 'h:mm:ss AM/PM' : 'h:mm AM/PM') : long ? 'h:mm:ss' : 'h:mm' }
}

function validDate(y: number, mo: number, d: number): boolean {
  // Excel's 1900 date system only covers 1900-01-01 .. 9999-12-31; anything else stays text.
  if (y < 1900 || y > 9999) return false
  if (mo < 1 || mo > 12 || d < 1) return false
  const dim = new Date(Date.UTC(y, mo, 0)).getUTCDate()
  return d <= dim || (y === 1900 && mo === 2 && d === 29)
}

function fixYear(y: number, len: number): number {
  if (len <= 2) return y < 30 ? 2000 + y : 1900 + y
  return y
}

/** The month of a name of at least three letters ("jan", "Sept", "January"), or 0. */
function monthOf(name: string): number {
  return name.length > 9 ? 0 : MONTHS.indexOf(name.slice(0, 3).toLowerCase()) + 1
}

function parseDateText(t: string): { serial: number; format: string } | null {
  const date = (y: number, mo: number, d: number, format: string) => (validDate(y, mo, d) ? { serial: dateToSerial(y, mo, d), format } : null)
  /** Month with a day of this year, or with a year when it is no day of that month ("1/5", "1/75", "Jan 45"). */
  const monthAnd = (mo: number, text: string) => {
    if (text.length <= 2) {
      const asDay = date(new Date().getFullYear(), mo, +text, 'd-mmm')
      if (asDay) return asDay
    }
    return text.length === 3 ? null : date(fixYear(+text, text.length), mo, 1, 'mmm-yy')
  }
  let m: RegExpExecArray | null
  // m/d/yyyy or m/d/yy or m-d-yyyy
  if ((m = /^(\d{1,2})\s*[/-]\s*(\d{1,2})\s*[/-]\s*(\d{1,2}|\d{4})$/.exec(t))) return date(fixYear(+m[3], m[3].length), +m[1], +m[2], 'm/d/yyyy')
  // yyyy-mm-dd or yyyy/mm/dd
  if ((m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(t))) return date(+m[1], +m[2], +m[3], 'yyyy-mm-dd')
  // m/d (current year) or m/yyyy
  if ((m = /^(\d{1,2})[/-](\d{1,2}|\d{4})$/.exec(t))) return monthAnd(+m[1], m[2])
  // 14-Mar-2025 / 14 Mar 2025 / 14-Mar
  if ((m = /^(\d{1,2})[-\s]?([A-Za-z]{3,9})(?:[-\s,]*(\d{1,2}|\d{4}))?$/.exec(t))) {
    const y = m[3] ? fixYear(+m[3], m[3].length) : new Date().getFullYear()
    return date(y, monthOf(m[2]), +m[1], m[3] ? 'd-mmm-yy' : 'd-mmm')
  }
  // Mar 14, 2025 / March 14, 2025
  if ((m = /^([A-Za-z]{3,9})\.?\s+(\d{1,2}),\s+(\d{1,2}|\d{4})$/.exec(t))) return date(fixYear(+m[3], m[3].length), monthOf(m[1]), +m[2], 'd-mmm-yy')
  // March 2025 / Mar-14
  if ((m = /^([A-Za-z]{3,9})[-\s]\s*(\d{1,2}|\d{4})$/.exec(t)) && monthOf(m[1])) return monthAnd(monthOf(m[1]), m[2])
  return null
}

/** A text that is a date, a time or both. */
export function parseDateTimeText(t: string): { value: number; impliedFormat: string } | null {
  const time = parseTimeText(t)
  if (time) return { value: time.serial, impliedFormat: time.format }
  const date = parseDateText(t)
  if (date) return { value: date.serial, impliedFormat: date.format }
  // "date time" or "time date"
  const parts = /^(.*\S)\s+(\d{1,4}(?::[\d:.]+(?:\s+[AaPp][Mm]?)?|\s+[AaPp][Mm]?))$/.exec(t)
  const swapped = /^(\d{1,4}(?::[\d:.]+(?:\s+[AaPp][Mm]?)?|\s+[AaPp][Mm]?))\s+(\S.*)$/.exec(t)
  for (const [d, tm] of [parts && [parts[1], parts[2]], swapped && [swapped[2], swapped[1]]].filter((x) => !!x) as string[][]) {
    const day = parseDateText(d)
    const clock = parseTimeText(tm)
    if (day && clock) return { value: day.serial + clock.serial, impliedFormat: 'm/d/yyyy h:mm' }
  }
  return null
}

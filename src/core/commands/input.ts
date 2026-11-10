import { dateToSerial, timeToSerial } from '../model/dates'
import type { CellValue, ErrorCode } from '../model/types'

export interface ParsedInput {
  /** Set when input begins with "=" (or "+"/"-" followed by a formula-ish token is NOT treated as formula). */
  formula?: string
  value: CellValue
  /** Number format implied by the input, e.g. "0%" for "12%", "m/d/yyyy" for "3/4/2025". */
  impliedFormat?: string
}

const ERRORS: ErrorCode[] = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!']

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/**
 * Interpret raw text typed into a cell the way Excel does (en-US locale).
 * - "=..." -> formula
 * - "'..." -> forced text (apostrophe stripped)
 * - numbers: "1,234.5", "-3", "(42)", "1e5", "$1,200", "12%"
 * - booleans: TRUE / FALSE (any case)
 * - errors: "#N/A" etc.
 * - dates: "3/14/2025", "2025-03-14", "14-Mar-2025", "Mar 14, 2025", "3/14"
 * - times: "13:45", "1:45 PM", "13:45:10", and "3/14/2025 13:45"
 */
export function parseInput(raw: string): ParsedInput {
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

  return { value: raw }
}

function parseNumberText(t: string): ParsedInput | null {
  let s = t
  let negative = false
  let currency = false
  let percent = false
  if (/^\(.*\)$/.test(s)) {
    negative = true
    s = s.slice(1, -1).trim()
  }
  if (s.startsWith('-')) {
    negative = !negative
    s = s.slice(1).trim()
  } else if (s.startsWith('+')) s = s.slice(1).trim()
  if (s.startsWith('$')) {
    currency = true
    s = s.slice(1).trim()
    if (s.startsWith('-')) {
      negative = !negative
      s = s.slice(1).trim()
    }
  }
  if (s.endsWith('%')) {
    percent = true
    s = s.slice(0, -1).trim()
  }
  const hasThousands = s.includes(',')
  if (hasThousands && !/^\d{1,3}(,\d{3})+(\.\d*)?$/.test(s)) return null
  s = s.replace(/,/g, '')
  if (!/^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(s)) return null
  let n = parseFloat(s)
  if (!isFinite(n)) return null
  if (negative) n = -n
  if (percent) n /= 100
  let impliedFormat: string | undefined
  if (currency) impliedFormat = s.includes('.') ? '"$"#,##0.00' : '"$"#,##0'
  else if (percent) impliedFormat = s.includes('.') ? '0.00%' : '0%'
  else if (hasThousands) impliedFormat = s.includes('.') ? '#,##0.00' : '#,##0'
  else if (/e/i.test(s)) impliedFormat = '0.00E+00'
  return { value: n, impliedFormat }
}

function parseTimeText(t: string): { serial: number; format: string } | null {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*([AaPp][Mm]?)?$/.exec(t)
  if (!m) return null
  let h = parseInt(m[1], 10)
  const min = parseInt(m[2], 10)
  const sec = m[3] ? parseFloat(m[3]) : 0
  const ampm = m[4]?.toLowerCase()
  if (min > 59 || sec >= 60) return null
  if (ampm) {
    if (h < 1 || h > 12) return null
    if (ampm.startsWith('p') && h !== 12) h += 12
    if (ampm.startsWith('a') && h === 12) h = 0
  } else if (h > 23) {
    // Excel allows "25:00" as a duration; support it.
    return { serial: timeToSerial(h, min, sec), format: '[h]:mm:ss' }
  }
  const format = ampm ? (m[3] ? 'h:mm:ss AM/PM' : 'h:mm AM/PM') : m[3] ? 'h:mm:ss' : 'h:mm'
  return { serial: timeToSerial(h, min, sec), format }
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

function parseDateText(t: string): { serial: number; format: string } | null {
  let m: RegExpExecArray | null
  // m/d/yyyy or m/d/yy or m-d-yyyy
  if ((m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/.exec(t))) {
    const mo = +m[1], d = +m[2], y = fixYear(+m[3], m[3].length)
    return validDate(y, mo, d) ? { serial: dateToSerial(y, mo, d), format: 'm/d/yyyy' } : null
  }
  // yyyy-mm-dd or yyyy/mm/dd
  if ((m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(t))) {
    const y = +m[1], mo = +m[2], d = +m[3]
    return validDate(y, mo, d) ? { serial: dateToSerial(y, mo, d), format: 'yyyy-mm-dd' } : null
  }
  // m/d (current year)
  if ((m = /^(\d{1,2})\/(\d{1,2})$/.exec(t))) {
    const mo = +m[1], d = +m[2], y = new Date().getFullYear()
    return validDate(y, mo, d) ? { serial: dateToSerial(y, mo, d), format: 'd-mmm' } : null
  }
  // 14-Mar-2025 / 14 Mar 2025 / 14-Mar
  if ((m = /^(\d{1,2})[-\s]([A-Za-z]{3,9})(?:[-\s,]+(\d{2,4}))?$/.exec(t))) {
    const mo = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()) + 1
    const d = +m[1]
    const y = m[3] ? fixYear(+m[3], m[3].length) : new Date().getFullYear()
    if (mo < 1 || !validDate(y, mo, d)) return null
    return { serial: dateToSerial(y, mo, d), format: m[3] ? 'd-mmm-yy' : 'd-mmm' }
  }
  // Mar 14, 2025 / March 14 2025
  if ((m = /^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{2,4})$/.exec(t))) {
    const mo = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()) + 1
    const d = +m[2], y = fixYear(+m[3], m[3].length)
    if (mo < 1 || !validDate(y, mo, d)) return null
    return { serial: dateToSerial(y, mo, d), format: 'd-mmm-yy' }
  }
  return null
}

function parseDateTimeText(t: string): ParsedInput | null {
  const time = parseTimeText(t)
  if (time) return { value: time.serial, impliedFormat: time.format }
  const date = parseDateText(t)
  if (date) return { value: date.serial, impliedFormat: date.format }
  // "date time"
  const sp = t.search(/\s\d{1,2}:\d{2}/)
  if (sp > 0) {
    const d = parseDateText(t.slice(0, sp).trim())
    const tm = parseTimeText(t.slice(sp).trim())
    if (d && tm) return { value: d.serial + tm.serial, impliedFormat: 'm/d/yyyy h:mm' }
  }
  return null
}

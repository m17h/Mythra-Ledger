/** Grouped fields: which group each source value falls in, and the group names (as Excel writes them). */
import type { CellValue } from '../model/types'
import { dateToSerial, serialToParts } from '../model/dates'
import { numberToText } from '../engine/values'
import { formatValue } from '../format'
import { US, type Region } from '../locale/region'
import { PivotError } from './items'
import type { PivotDateUnit, PivotGroupField } from './types'

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
const MONTH_DAYS = [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]

export const DATE_UNITS: PivotDateUnit[] = ['seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years']
export const DATE_UNIT_LABELS: Record<PivotDateUnit, string> = { seconds: 'Seconds', minutes: 'Minutes', hours: 'Hours', days: 'Days', months: 'Months', quarters: 'Quarters', years: 'Years' }

export interface Grouping {
  /** Group names, including the "before the start" and "after the end" ones at both ends. */
  labels: string[]
  /** Index into `labels` for a source value. */
  of: (v: CellValue) => number
}

const isBlank = (v: CellValue) => v === null || v === ''
const shortDate = (serial: number) => {
  const p = serialToParts(Math.floor(serial))
  return `${p.month}/${p.day}/${p.year}`
}

/** First and last number of a column; throws for text, which cannot be grouped. */
export function groupBounds(values: Iterable<CellValue>): { min: number; max: number; blanks: boolean; integer: boolean } {
  let min = Infinity
  let max = -Infinity
  let blanks = false
  let integer = true
  for (const v of values) {
    if (isBlank(v)) {
      blanks = true
      continue
    }
    if (typeof v !== 'number') throw new PivotError('Cannot group that selection: the field holds values that are not numbers or dates.')
    if (v < min) min = v
    if (v > max) max = v
    if (integer && !Number.isInteger(v)) integer = false
  }
  if (min === Infinity) throw new PivotError('Cannot group that selection: the field holds no numbers or dates.')
  return { min, max, blanks, integer }
}

export function groupValues(g: Exclude<PivotGroupField, { by: 'items' }>, values: Iterable<CellValue>): Grouping {
  const b = groupBounds(values)
  return g.by === 'number' ? byNumber(g, b) : byDate(g, b)
}

type Bounds = ReturnType<typeof groupBounds>

/** The name of a group as a region writes it. Items are known, and kept in files, by the name `groupValues` gives. */
export function groupText(label: string, by: 'number' | PivotDateUnit, r: Region): string {
  if (r === US) return label
  if (by === 'number') return label.replace(/(?<=\d)\.(?=\d)/g, r.decimal)
  if (by === 'months') return r.monthsShort[MONTHS.indexOf(label)] ?? datesIn(label, r)
  if (by === 'hours') return label.replace(/ AM$/, ` ${r.am}`).replace(/ PM$/, ` ${r.pm}`)
  // In a leap year, as the list of days has them.
  const day = /^(\d+)-([A-Z][a-z]{2})$/.exec(label)
  return day ? formatValue(dateToSerial(2000, MONTHS.indexOf(day[2]) + 1, Number(day[1])), 'd-mmm', r) : datesIn(label, r)
}
/** The name of a group for a text that has the signs of a region: the other way round, for GETPIVOTDATA. */
export function groupLabel(text: string, by: string, r: Region): string {
  if (r === US) return text
  if (by === 'number') return text.replaceAll(r.decimal, '.')
  return by === 'months' ? MONTHS[r.monthsShort.findIndex((m) => m.toLowerCase() === text.toLowerCase())] ?? text : text
}
const datesIn = (label: string, r: Region): string => label.replace(/(\d+)\/(\d+)\/(\d+)/g, (_, m, d, y) => formatValue(dateToSerial(Number(y), Number(m), Number(d)), 'm/d/yyyy', r))

function byNumber(g: { start?: number; end?: number; step: number }, b: Bounds): Grouping {
  const start = g.start ?? b.min
  const end = g.end ?? b.max
  const step = g.step
  if (!(step > 0)) throw new PivotError('Enter a number greater than 0 for “By”.')
  if (end < start) throw new PivotError('The end of the groups must be after their start.')
  const n = Math.max(1, Math.ceil((end - start) / step - 1e-9))
  if (n > 32000) throw new PivotError('Too many groups. Use a larger interval.')
  // Rounded so that 1.5 + 3 * 0.1 reads as it should.
  const at = (i: number) => Number((start + i * step).toPrecision(15))
  const last = at(n)
  const whole = b.integer && Number.isInteger(start) && Number.isInteger(step)
  const closed = Math.abs(last - end) < 1e-9 * Math.max(1, Math.abs(end))
  const labels = [g.start === undefined ? (b.blanks ? '(blank)' : `<${numberToText(start)}`) : b.blanks ? `<${numberToText(start)} or (blank)` : `<${numberToText(start)}`]
  for (let i = 0; i < n; i++) labels.push(`${numberToText(at(i))}-${numberToText(whole && !(i === n - 1 && closed) ? at(i + 1) - 1 : at(i + 1))}`)
  labels.push(`>${numberToText(last)}`)
  return {
    labels,
    of: (v) => {
      if (typeof v !== 'number' || v < start) return 0
      if (closed ? v > last : v >= last) return n + 1
      let i = Math.min(n - 1, Math.floor((v - start) / step))
      // Floating steps: settle on the group whose bounds hold the value.
      while (i < n - 1 && v >= at(i + 1)) i++
      while (i > 0 && v < at(i)) i--
      return i + 1
    }
  }
}

function byDate(g: { by: PivotDateUnit; start?: number; end?: number; step?: number }, b: Bounds): Grouping {
  const start = g.start ?? (g.by === 'days' || b.min >= 1 ? Math.floor(b.min) : b.min)
  const end = g.end ?? Math.floor(b.max) + 1
  if (end < start) throw new PivotError('The end of the groups must be after their start.')
  const first = b.blanks ? `<${shortDate(start)} or (blank)` : `<${shortDate(start)}`
  const inside: string[] = []
  let index: (v: number) => number
  switch (g.by) {
    case 'seconds':
    case 'minutes':
      for (let i = 0; i < 60; i++) inside.push(`:${i < 10 ? '0' : ''}${i}`)
      index = g.by === 'seconds' ? (v) => serialToParts(v).second : (v) => serialToParts(v).minute
      break
    case 'hours':
      for (let i = 0; i < 24; i++) inside.push(`${i % 12 === 0 ? 12 : i % 12} ${i < 12 ? 'AM' : 'PM'}`)
      index = (v) => serialToParts(v).hour
      break
    case 'days': {
      const step = Math.max(1, Math.round(g.step ?? 1))
      if (step > 1) {
        const n = Math.max(1, Math.ceil((end - start) / step))
        if (n > 32000) throw new PivotError('Too many groups. Use a larger number of days.')
        for (let i = 0; i < n; i++) inside.push(`${shortDate(start + i * step)} - ${shortDate(Math.min(end, start + (i + 1) * step - 1))}`)
        index = (v) => Math.min(n - 1, Math.floor((v - start) / step))
      } else {
        const before: number[] = []
        let sum = 0
        for (let m = 0; m < 12; m++) {
          before.push(sum)
          sum += MONTH_DAYS[m]
          for (let d = 1; d <= MONTH_DAYS[m]; d++) inside.push(`${d}-${MONTHS[m]}`)
        }
        index = (v) => {
          const p = serialToParts(v)
          return before[p.month - 1] + p.day - 1
        }
      }
      break
    }
    case 'months':
      inside.push(...MONTHS)
      index = (v) => serialToParts(v).month - 1
      break
    case 'quarters':
      for (let i = 1; i <= 4; i++) inside.push(`Qtr${i}`)
      index = (v) => Math.floor((serialToParts(v).month - 1) / 3)
      break
    default: {
      const y0 = serialToParts(start).year
      const y1 = serialToParts(end).year
      for (let y = y0; y <= y1; y++) inside.push(String(y))
      index = (v) => serialToParts(v).year - y0
    }
  }
  const labels = [first, ...inside, `>${shortDate(end)}`]
  // The end date itself still belongs to the groups.
  const stop = g.end === undefined ? end : Math.floor(end) + 1
  return {
    labels,
    of: (v) => {
      if (typeof v !== 'number' || v < start) return 0
      if (v >= stop && v > end) return labels.length - 1
      return Math.min(inside.length - 1, Math.max(0, index(v))) + 1
    }
  }
}

/** Excel's names for the fields a date grouping adds: "Months (Date)". */
export const dateGroupName = (unit: PivotDateUnit, base: string) => `${DATE_UNIT_LABELS[unit]} (${base})`

/** Units Excel picks when a date field is dropped in: down to the smallest one that varies. */
export function automaticDateUnits(values: Iterable<CellValue>): PivotDateUnit[] {
  const days = new Set<number>()
  const months = new Set<number>()
  const years = new Set<number>()
  let times = false
  let min = Infinity
  let max = -Infinity
  for (const v of values) {
    if (isBlank(v)) continue
    if (typeof v !== 'number') return []
    if (v < min) min = v
    if (v > max) max = v
    if (days.size < 2) days.add(Math.floor(v))
    if (v !== Math.floor(v)) times = true
  }
  if (min === Infinity) return []
  for (const v of [min, max]) {
    const p = serialToParts(v)
    years.add(p.year)
    months.add(p.year * 12 + p.month)
  }
  if (years.size > 1) return ['months', 'quarters', 'years']
  if (months.size > 1) return ['days', 'months']
  if (days.size > 1) return ['days']
  return times ? ['minutes', 'hours'] : []
}


/** The limits a grouping uses: its own, or those of the data. */
export function groupLimits(g: Exclude<PivotGroupField, { by: 'items' }>, values: Iterable<CellValue>): { start: number; end: number } {
  const b = groupBounds(values)
  if (g.by === 'number') return { start: g.start ?? b.min, end: g.end ?? b.max }
  return { start: g.start ?? (g.by === 'days' || b.min >= 1 ? Math.floor(b.min) : b.min), end: g.end ?? Math.floor(b.max) + 1 }
}

/** Label, date and value filters of a pivot field. */
import type { CellValue } from '../model/types'
import { dateToSerial, nowSerial, serialToParts } from '../model/dates'
import { wildcardRegex } from '../engine/values'
import { compareItems } from './items'
import type { PivotFilterOp, PivotLabelFilter, PivotValueFilter } from './types'

/** Moving date periods, by their name in the file format. */
export const DATE_PERIODS: Record<string, string> = {
  tomorrow: 'Tomorrow', today: 'Today', yesterday: 'Yesterday',
  nextWeek: 'Next Week', thisWeek: 'This Week', lastWeek: 'Last Week',
  nextMonth: 'Next Month', thisMonth: 'This Month', lastMonth: 'Last Month',
  nextQuarter: 'Next Quarter', thisQuarter: 'This Quarter', lastQuarter: 'Last Quarter',
  nextYear: 'Next Year', thisYear: 'This Year', lastYear: 'Last Year', yearToDate: 'Year to Date',
  Q1: 'Quarter 1', Q2: 'Quarter 2', Q3: 'Quarter 3', Q4: 'Quarter 4',
  M1: 'January', M2: 'February', M3: 'March', M4: 'April', M5: 'May', M6: 'June', M7: 'July', M8: 'August', M9: 'September', M10: 'October', M11: 'November', M12: 'December'
}

function inPeriod(period: string, today: number): (serial: number) => boolean {
  const all = /^([QM])(\d+)$/.exec(period)
  if (all) {
    const n = Number(all[2])
    return all[1] === 'M' ? (v) => serialToParts(v).month === n : (v) => Math.floor((serialToParts(v).month - 1) / 3) + 1 === n
  }
  const { year: y, month: m } = serialToParts(today)
  const between = (a: number, b: number) => (v: number) => v >= a && v < b
  const step = period.startsWith('next') ? 1 : period.startsWith('last') ? -1 : 0
  if (period.endsWith('Week')) {
    const sunday = today - ((today - 1) % 7) + step * 7
    return between(sunday, sunday + 7)
  }
  if (period.endsWith('Month')) return between(dateToSerial(y, m + step, 1), dateToSerial(y, m + step + 1, 1))
  if (period.endsWith('Quarter')) {
    const q = Math.floor((m - 1) / 3) * 3 + 1 + step * 3
    return between(dateToSerial(y, q, 1), dateToSerial(y, q + 3, 1))
  }
  if (period.endsWith('Year')) return between(dateToSerial(y + step, 1, 1), dateToSerial(y + step + 1, 1, 1))
  switch (period) {
    case 'tomorrow': return between(today + 1, today + 2)
    case 'yesterday': return between(today - 1, today)
    case 'yearToDate': return between(dateToSerial(y, 1, 1), today + 1)
    default: return between(today, today + 1)
  }
}

function compares(op: PivotFilterOp, cmp: (x: 1 | 2) => number): boolean {
  switch (op) {
    case 'equals': return cmp(1) === 0
    case 'notEquals': return cmp(1) !== 0
    case 'greaterThan': return cmp(1) > 0
    case 'greaterThanOrEqual': return cmp(1) >= 0
    case 'lessThan': return cmp(1) < 0
    case 'lessThanOrEqual': return cmp(1) <= 0
    case 'between': return cmp(1) >= 0 && cmp(2) <= 0
    case 'notBetween': return cmp(1) < 0 || cmp(2) > 0
  }
}

/** Test for the items of a field (`text` = the item as shown). */
export function labelFilterTest(f: PivotLabelFilter, today = Math.floor(nowSerial())): (value: CellValue, text: string) => boolean {
  if (f.op === 'period') {
    const test = inPeriod(String(f.value), today)
    return (v) => typeof v === 'number' && test(v)
  }
  if (f.date) {
    const op = f.op as PivotFilterOp
    return (v) => typeof v === 'number' && compares(op, (k) => Math.floor(v) - Math.floor(Number(k === 1 ? f.value : f.value2)))
  }
  const text = String(f.value)
  const match = (pattern: string) => {
    const rx = wildcardRegex(pattern)
    const low = pattern.toLowerCase()
    return (t: string) => (rx ? rx.test(t) : t.toLowerCase() === low)
  }
  switch (f.op) {
    case 'equals': return ((m) => (_v, t) => m(t))(match(text))
    case 'notEquals': return ((m) => (_v, t) => !m(t))(match(text))
    case 'beginsWith': return ((m) => (_v, t) => m(t))(match(`${text}*`))
    case 'notBeginsWith': return ((m) => (_v, t) => !m(t))(match(`${text}*`))
    case 'endsWith': return ((m) => (_v, t) => m(t))(match(`*${text}`))
    case 'notEndsWith': return ((m) => (_v, t) => !m(t))(match(`*${text}`))
    case 'contains': return ((m) => (_v, t) => m(t))(match(`*${text}*`))
    case 'notContains': return ((m) => (_v, t) => !m(t))(match(`*${text}*`))
    default: {
      // As in Excel the labels compare as text, also when they are numbers ("9" > "15").
      const op = f.op as PivotFilterOp
      return (_v, t) => compares(op, (k) => compareItems(t, String(k === 1 ? f.value : f.value2)))
    }
  }
}

/** Which of the items (their totals of the value field) stay. */
export function valueFilterKeeps(f: PivotValueFilter, totals: CellValue[]): boolean[] {
  const num = (v: CellValue) => (typeof v === 'number' ? v : null)
  if (f.op !== 'top' && f.op !== 'bottom') {
    return totals.map((t) => {
      const n = num(t)
      return n !== null && compares(f.op as PivotFilterOp, (k) => n - (k === 1 ? f.value : ((f as { value2?: number }).value2 ?? f.value)))
    })
  }
  const order = totals.map((_, i) => i).filter((i) => num(totals[i]) !== null)
  order.sort((a, b) => (f.op === 'top' ? num(totals[b])! - num(totals[a])! : num(totals[a])! - num(totals[b])!))
  const keep = totals.map(() => false)
  if (f.unit === 'items') {
    const limit = order[Math.max(1, Math.round(f.value)) - 1]
    for (const i of order) {
      // Items tied with the last one all stay.
      if (limit !== undefined && (f.op === 'top' ? num(totals[i])! < num(totals[limit])! : num(totals[i])! > num(totals[limit])!)) break
      keep[i] = true
    }
    return keep
  }
  const goal = f.unit === 'sum' ? f.value : (order.reduce((s, i) => s + num(totals[i])!, 0) * f.value) / 100
  let sum = 0
  for (const i of order) {
    keep[i] = true
    sum += num(totals[i])!
    if (sum >= goal - 1e-9) break
  }
  return keep
}

const OPS: Record<PivotFilterOp, string> = {
  equals: 'equals', notEquals: 'does not equal', greaterThan: 'is greater than', greaterThanOrEqual: 'is greater than or equal to',
  lessThan: 'is less than', lessThanOrEqual: 'is less than or equal to', between: 'is between', notBetween: 'is not between'
}
export const FILTER_OP_LABELS: Record<PivotLabelFilter['op'], string> = {
  ...OPS, beginsWith: 'begins with', notBeginsWith: 'does not begin with', endsWith: 'ends with', notEndsWith: 'does not end with',
  contains: 'contains', notContains: 'does not contain', period: 'is in'
}


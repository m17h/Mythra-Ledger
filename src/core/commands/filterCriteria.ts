/**
 * What filters and sorts can look at besides values: displayed colours and icons (conditional formats
 * included), date groups and the dynamic filters (today, this month, above average, ...). Pure.
 */
import type { RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { AutoFilter, CellValue, ColumnFilter, DateGroup, IconRef, SortKey } from '../model/types'
import type { Workbook } from '../model/workbook'
import { dateToSerial, nowSerial, serialToParts } from '../model/dates'
import { CfEvaluator, type CfResult } from '../format/conditional'
import { formatCellValue } from '../format'
import { region, US } from '../locale/region'
import { isDateFormat } from './fill'

const hex = (c: string | undefined) => (c ? c.toUpperCase() : undefined)
/** Black text counts as the automatic colour (Excel's default font uses the theme's black). */
const fontHex = (c: string | undefined) => (hex(c) === '#000000' ? undefined : hex(c))

/** The colours and the icon a cell shows. Table styles do not count, as in Excel. */
export class LookReader {
  private readonly cf: CfEvaluator | null
  private at = -1
  private last: CfResult | null = null
  constructor(private readonly wb: Workbook, private readonly sheet: Sheet) {
    const cf = new CfEvaluator(wb, sheet)
    this.cf = cf.empty ? null : cf
  }
  private result(row: number, col: number): CfResult | null {
    if (!this.cf) return null
    const key = row * 16384 + col
    if (key !== this.at) {
      this.at = key
      this.last = this.cf.evaluate(row, col)
    }
    return this.last
  }
  fill(row: number, col: number): string | undefined {
    const r = this.result(row, col)
    return hex(r?.fill ?? r?.style?.fill?.color ?? this.wb.color(this.wb.styles.get(this.sheet.styleIdAt(row, col)).fill?.color))
  }
  font(row: number, col: number): string | undefined {
    return fontHex(this.result(row, col)?.style?.font?.color ?? this.wb.color(this.wb.styles.get(this.sheet.styleIdAt(row, col)).font?.color))
  }
  icon(row: number, col: number): { set: string; id: number } | undefined {
    const i = this.result(row, col)?.icon
    return i && { set: i.set, id: i.index }
  }
}

/**
 * The colour of the theme behind a colour picked from the cells of `range`, so that filters and sorts
 * go on finding those cells after the theme changed (Excel stores them this way too).
 */
export function themedColor(wb: Workbook, sheet: Sheet, range: RangeAddress, what: 'cell' | 'font', color: string | undefined): string | undefined {
  if (!color?.startsWith('#')) return color
  const seen = new Set<number>()
  for (const [a, c] of sheet.cellsInRange(range)) {
    const id = c.styleId || sheet.styleIdAt(a.row, a.col)
    if (seen.has(id)) continue
    seen.add(id)
    const s = wb.styles.get(id), raw = what === 'cell' ? s.fill?.color : s.font?.color
    if (raw && !raw.startsWith('#') && sameColor(wb.color(raw), color)) return raw
  }
  return color
}
/** The same for the keys of a sort. */
export const themedKeys = (wb: Workbook, sheet: Sheet, range: RangeAddress, keys: SortKey[], leftToRight = false): SortKey[] =>
  keys.map((k) => {
    if (k.by !== 'cellColor' && k.by !== 'fontColor') return k
    const line = leftToRight ? { start: { ...range.start, row: k.col }, end: { ...range.end, row: k.col } } : { start: { ...range.start, col: k.col }, end: { ...range.end, col: k.col } }
    const color = themedColor(wb, sheet, line, k.by === 'cellColor' ? 'cell' : 'font', k.color)
    return color === k.color ? k : { ...k, color }
  })

export const sameColor = (a: string | undefined, b: string | undefined) => hex(a) === hex(b)
/** Does the icon shown (none = undefined) match the wanted one? */
export const iconMatches = (shown: { set: string; id: number } | undefined, want: IconRef) =>
  want.id === undefined ? !shown : !!shown && shown.id === want.id && shown.set === want.set

/** [OOXML type, label]: the date filters and average filters of Excel's filter menu, in its order. */
export const DATE_FILTERS = [
  ['tomorrow', 'Tomorrow'], ['today', 'Today'], ['yesterday', 'Yesterday'],
  ['nextWeek', 'Next Week'], ['thisWeek', 'This Week'], ['lastWeek', 'Last Week'],
  ['nextMonth', 'Next Month'], ['thisMonth', 'This Month'], ['lastMonth', 'Last Month'],
  ['nextQuarter', 'Next Quarter'], ['thisQuarter', 'This Quarter'], ['lastQuarter', 'Last Quarter'],
  ['nextYear', 'Next Year'], ['thisYear', 'This Year'], ['lastYear', 'Last Year'], ['yearToDate', 'Year to Date']
] as const
export const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'] as const
export const PERIOD_FILTERS: readonly (readonly [string, string])[] = [
  ...[1, 2, 3, 4].map((q) => [`Q${q}`, `Quarter ${q}`] as const),
  ...MONTHS.map((m, i) => [`M${i + 1}`, m] as const)
]
export const AVERAGE_FILTERS = [['aboveAverage', 'Above Average'], ['belowAverage', 'Below Average']] as const
export const DYNAMIC_TYPES: ReadonlySet<string> = new Set([...DATE_FILTERS, ...PERIOD_FILTERS, ...AVERAGE_FILTERS].map(([t]) => t))

/** First day (inclusive) and end (exclusive) of a relative date filter; null for the other types. */
export function dynamicDates(type: string, today = Math.floor(nowSerial())): [number, number] | null {
  const { year, month, weekday } = serialToParts(today)
  const m = (delta: number): [number, number] => [dateToSerial(year, month + delta, 1), dateToSerial(year, month + delta + 1, 1)]
  const q0 = Math.floor((month - 1) / 3) * 3 + 1
  const q = (delta: number): [number, number] => [dateToSerial(year, q0 + 3 * delta, 1), dateToSerial(year, q0 + 3 * delta + 3, 1)]
  const y = (delta: number): [number, number] => [dateToSerial(year + delta, 1, 1), dateToSerial(year + delta + 1, 1, 1)]
  const week = (delta: number): [number, number] => [today - weekday + 7 * delta, today - weekday + 7 * delta + 7]
  switch (type) {
    case 'today': return [today, today + 1]
    case 'tomorrow': return [today + 1, today + 2]
    case 'yesterday': return [today - 1, today]
    case 'thisWeek': return week(0)
    case 'nextWeek': return week(1)
    case 'lastWeek': return week(-1)
    case 'thisMonth': return m(0)
    case 'nextMonth': return m(1)
    case 'lastMonth': return m(-1)
    case 'thisQuarter': return q(0)
    case 'nextQuarter': return q(1)
    case 'lastQuarter': return q(-1)
    case 'thisYear': return y(0)
    case 'nextYear': return y(1)
    case 'lastYear': return y(-1)
    case 'yearToDate': return [dateToSerial(year, 1, 1), today + 1]
    default: return null
  }
}

/** The criterion with its bounds for this data and this day filled in, as Excel stores them. */
export function resolveDynamic(d: NonNullable<ColumnFilter['dynamic']>, numbers: () => number[], today?: number): NonNullable<ColumnFilter['dynamic']> {
  if (d.type === 'aboveAverage' || d.type === 'belowAverage') {
    const nums = numbers()
    return nums.length ? { type: d.type, value: nums.reduce((a, b) => a + b, 0) / nums.length } : { type: d.type }
  }
  const span = dynamicDates(d.type, today)
  return span ? { type: d.type, value: span[0], maxValue: span[1] } : { type: d.type }
}

export function testDynamic(d: NonNullable<ColumnFilter['dynamic']>, v: CellValue): boolean {
  if (typeof v !== 'number') return false
  if (d.type === 'aboveAverage') return d.value !== undefined && v > d.value
  if (d.type === 'belowAverage') return d.value !== undefined && v < d.value
  if (/^[QM]\d+$/.test(d.type)) {
    if (v < 1) return false
    const { month } = serialToParts(v)
    const n = Number(d.type.slice(1))
    return d.type[0] === 'M' ? month === n : Math.ceil(month / 3) === n
  }
  return d.value !== undefined && d.maxValue !== undefined && v >= d.value && v < d.maxValue
}

export function inDateGroup(v: number, groups: readonly DateGroup[]): boolean {
  const p = serialToParts(v)
  return groups.some((g) => (['year', 'month', 'day', 'hour', 'minute', 'second'] as const).every((k) => g[k] === undefined || g[k] === p[k]))
}

export const hasCriterion = (f: ColumnFilter | undefined): boolean =>
  !!f && !!(f.values || f.dateGroups?.length || f.custom?.length || f.top10 || f.color || f.icon || f.dynamic)

/** Is the cell a date for filters: a number shown with a date format? */
export const isDateCell = (wb: Workbook, sheet: Sheet, row: number, col: number, v: CellValue): v is number =>
  typeof v === 'number' && v >= 1 && isDateFormat(wb.styles.get(sheet.styleIdAt(row, col)).numberFormat)

// ----- what a filter menu offers --------------------------------------------------

export interface FilterChoices {
  /** Texts that are not dates, as the filter names them; '' = blanks. `shown`: written differently in the region. */
  values: { text: string; shown?: string; count: number; numeric: boolean }[]
  /** Days, with a text as the region shows them; newest year first and then in calendar order. */
  days: { year: number; month: number; day: number; count: number; text: string }[]
  /** Most cells are dates / numbers: which kind of condition the menu offers. */
  kind: 'date' | 'number' | 'text'
  /** Looks in the column, null = none / automatic. Fewer than two of a kind: nothing to filter by. */
  fills: (string | null)[]
  fonts: (string | null)[]
  icons: (IconRef | null)[]
}

const MAX_LIST_ROWS = 200_000

/** What the filter menu of a column lists. `skip`: rows other columns hide already. */
export function filterChoices(wb: Workbook, sheet: Sheet, range: RangeAddress, col: number, skip?: ReadonlySet<number>): FilterChoices {
  const values = new Map<string, { text: string; shown?: string; count: number; numeric: boolean; key: number | string }>()
  const days = new Map<number, FilterChoices['days'][number]>()
  const look = new LookReader(wb, sheet)
  const fills = new Set<string | null>()
  const fonts = new Set<string | null>()
  const icons = new Map<string, IconRef | null>()
  let dates = 0, numbers = 0, texts = 0
  for (let r = range.start.row + 1; r <= Math.min(range.end.row, range.start.row + MAX_LIST_ROWS); r++) {
    if (skip?.has(r)) continue
    const v = sheet.getValue(r, col)
    fills.add(look.fill(r, col) ?? null)
    if (v !== null) fonts.add(look.font(r, col) ?? null)
    const icon = look.icon(r, col)
    icons.set(icon ? `${icon.set}:${icon.id}` : '', icon ?? null)
    if (isDateCell(wb, sheet, r, col, v)) {
      dates++
      const day = Math.floor(v)
      const e = days.get(day)
      if (e) e.count++
      else {
        const p = serialToParts(day)
        days.set(day, { year: p.year, month: p.month, day: p.day, count: 1, text: formatCellValue(v, wb.styles.get(sheet.styleIdAt(r, col)).numberFormat).text })
      }
      continue
    }
    const format = wb.styles.get(sheet.styleIdAt(r, col)).numberFormat
    const text = v === null ? '' : formatCellValue(v, format, US).text
    if (typeof v === 'number') numbers++
    else if (text !== '') texts++
    const e = values.get(text)
    if (e) e.count++
    else values.set(text, { text, ...(region() !== US && typeof v === 'number' ? { shown: formatCellValue(v, format).text } : {}), count: 1, numeric: typeof v === 'number', key: typeof v === 'number' ? v : text.toLowerCase() })
  }
  const list = [...values.values()].sort((a, b) => {
    if (a.text === '' || b.text === '') return a.text === '' ? 1 : -1
    if (a.numeric && b.numeric) return (a.key as number) - (b.key as number)
    if (a.numeric !== b.numeric) return a.numeric ? -1 : 1
    return String(a.key).localeCompare(String(b.key))
  })
  return {
    values: list.map(({ key: _key, ...v }) => v),
    days: [...days.values()].sort((a, b) => b.year - a.year || a.month - b.month || a.day - b.day),
    kind: dates > numbers && dates >= texts ? 'date' : numbers > texts ? 'number' : 'text',
    fills: [...fills].sort(noneLast),
    fonts: [...fonts].sort(noneLast),
    icons: [...icons.values()].sort((a, b) => (a && b ? a.set.localeCompare(b.set) || (b.id ?? 0) - (a.id ?? 0) : a ? -1 : 1))
  }
}
const noneLast = (a: string | null, b: string | null) => (a === null ? 1 : b === null ? -1 : a < b ? -1 : 1)

/** The criterion that keeps rows looking like this cell (Filter > By Selected Cell's ...); null = no icon here. */
export function filterByCell(wb: Workbook, sheet: Sheet, row: number, col: number, by: 'value' | 'cell' | 'font' | 'icon'): ColumnFilter | null {
  const look = new LookReader(wb, sheet)
  if (by === 'icon') return look.icon(row, col) ? { icon: look.icon(row, col) } : null
  if (by === 'cell' || by === 'font') {
    const color = by === 'cell' ? look.fill(row, col) : look.font(row, col)
    return { color: { by, ...(color ? { color } : {}) } }
  }
  const v = sheet.getValue(row, col)
  if (isDateCell(wb, sheet, row, col, v)) {
    const p = serialToParts(Math.floor(v))
    return { dateGroups: [{ year: p.year, month: p.month, day: p.day }] }
  }
  return { values: [v === null ? '' : formatCellValue(v, wb.styles.get(sheet.styleIdAt(row, col)).numberFormat, US).text] }
}

/** The sort key that brings this cell's look to the top; null = no icon here. */
export function sortKeyFromCell(wb: Workbook, sheet: Sheet, row: number, col: number, by: 'cellColor' | 'fontColor' | 'icon'): SortKey | null {
  const look = new LookReader(wb, sheet)
  if (by === 'icon') {
    const icon = look.icon(row, col)
    return icon ? { col, by, icon } : null
  }
  const color = by === 'cellColor' ? look.fill(row, col) : look.font(row, col)
  return { col, by, ...(color ? { color } : {}) }
}

/** Dynamic criteria of a filter with today's bounds. */
export function refreshDynamic(sheet: Sheet, af: AutoFilter): AutoFilter {
  if (!Object.values(af.columns).some((f) => f?.dynamic)) return af
  const columns: AutoFilter['columns'] = {}
  for (const [k, f] of Object.entries(af.columns)) {
    columns[+k] = f?.dynamic ? { ...f, dynamic: resolveDynamic(f.dynamic, () => columnNumbers(sheet, af.range, +k)) } : f
  }
  return { ...af, columns }
}

export function columnNumbers(sheet: Sheet, range: RangeAddress, col: number): number[] {
  const nums: number[] = []
  for (let r = range.start.row + 1; r <= range.end.row; r++) {
    const v = sheet.getValue(r, col)
    if (typeof v === 'number') nums.push(v)
  }
  return nums
}

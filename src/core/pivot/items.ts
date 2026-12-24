/** Pivot items: identity, display text and order of the values of a field. */
import type { CellValue } from '../model/types'
import { numberText, numberToText } from '../engine/values'
import { US, userRegion, type Region } from '../locale/region'
import { formatValue } from '../format'
import type { PivotAggregation, PivotValueField } from './types'

export class PivotError extends Error {}

/** How a source value is named as a pivot item (filters and item settings store this text). */
export function pivotItemLabel(v: CellValue): string {
  if (v === null || v === '') return '(blank)'
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'object') return v.code
  if (typeof v === 'number') return numberToText(v)
  return v
}

/**
 * Lossless, typed grouping identity: 0 and 1E-13 are different items, the number 1 and the text
 * "1" are different, and a blank differs from the text "(blank)". Text is case-insensitive (Excel).
 */
export function pivotItemKey(v: CellValue): string {
  if (v === null || v === '') return 'z'
  if (typeof v === 'number') return 'n:' + String(v)
  if (typeof v === 'boolean') return 'b:' + v
  if (typeof v === 'object') return 'e:' + v.code
  return 's:' + v.toLowerCase()
}

/** Key of a path of items (outermost first); '' is the grand total. */
export function pivotPathKey(keys: string[]): string {
  return keys.join('\u0001')
}

/** Key of a value cell in PivotResult.index / PivotDef.cellIndex. */
export function pivotCellKey(value: number, rowKey: string, colKey: string): string {
  return `${value}|${rowKey}|${colKey}`
}

function rank(v: CellValue): number {
  if (typeof v === 'number') return 0
  if (typeof v === 'string' && v !== '') return 1
  if (typeof v === 'boolean') return 2
  if (v !== null && typeof v === 'object') return 3
  return 4 // (blank) sorts last
}

const collator = new Intl.Collator(undefined, { sensitivity: 'base', numeric: false })

export function compareItems(a: CellValue, b: CellValue): number {
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'string' && typeof b === 'string') return collator.compare(a, b)
  if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b)
  return 0
}

const LISTS = [
  ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'],
  ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'],
  ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'],
  ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']
]

/** Excel sorts month and weekday names in calendar order: the list every text item belongs to. */
export function customListOf(values: CellValue[]): Map<string, number> | null {
  const texts = values.filter((v): v is string => typeof v === 'string' && v !== '').map((v) => v.toLowerCase())
  if (texts.length < 2) return null
  const r = userRegion()
  const list = (r === US ? LISTS : [...LISTS, ...[r.monthsShort, r.months, r.daysShort, r.days].map((l) => l.map((x) => x.toLowerCase()))]).find((l) => texts.every((t) => l.includes(t)))
  return list ? new Map(list.map((x, i) => [x, i])) : null
}

/** Item text in the field's number format (dates mostly), as the user's region writes it. */
export function pivotItemText(v: CellValue, format?: string, r: Region = userRegion()): string {
  if (typeof v === 'number') return format && format !== 'General' ? formatValue(v, format, r) : numberText(v, r)
  return pivotItemLabel(v)
}

export const AGG_LABELS: Record<PivotAggregation, string> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
  product: 'Product',
  countNumbers: 'Count',
  stdev: 'StdDev',
  stdevp: 'StdDevp',
  var: 'Var',
  varp: 'Varp'
}

export function valueFieldName(v: PivotValueField): string {
  return v.name || `${AGG_LABELS[v.agg]} of ${v.field}`
}

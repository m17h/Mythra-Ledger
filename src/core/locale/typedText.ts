/**
 * What the user typed into cells, as the same input in the invariant form: for steps of saved actions, which have to
 * give the same everywhere ("1.234,5" -> "1,234.5", "24.12.2026" -> "12/24/2026"). The commands themselves take texts
 * as they were typed (commands/input.ts).
 */
import { parseInput, usNumber, type ParsedInput, type ParseInputOptions } from '../commands/input'
import { numberToText } from '../engine/values'
import { formatValue } from '../format'
import { region, regionOf, US, type Region } from './region'

export interface InvariantTyped {
  text: string
  /** A number format the text cannot bring along (the currency of the region); for a cell that has none. */
  format?: string
}

const near = (a: unknown, b: number): boolean => typeof a === 'number' && Math.abs(a - b) < 1e-9 * Math.max(1, Math.abs(b))
/** Four digits of the year: two of them mean another century in a century's time. */
const DATES: Record<string, string> = { 'm/d/yyyy': 'm/d/yyyy', 'yyyy-mm-dd': 'yyyy-mm-dd', 'd-mmm-yy': 'd-mmm-yyyy', 'd-mmm': 'd-mmm', 'mmm-yy': 'mmm-yyyy', 'm/d/yyyy h:mm': 'm/d/yyyy h:mm:ss' }

/** `raw` as someone in the US would type it. */
export function invariantTyped(raw: string, opts?: ParseInputOptions, r: Region = region()): InvariantTyped {
  if (r === US || raw === '' || raw.startsWith("'") || (raw.length > 1 && raw.startsWith('='))) return { text: raw }
  const p = parseInput(raw, opts, r)
  if (p.formula !== undefined) return { text: `=${p.formula}` }
  if (typeof p.value === 'string') { const us = parseInput(raw, opts, US); return { text: us.formula === undefined && us.value === p.value ? raw : `'${raw}` } }
  if (typeof p.value !== 'number') return { text: raw }
  const n = p.value, same = (x: ParsedInput) => x.formula === undefined && near(x.value, n) && x.impliedFormat === p.impliedFormat
  const code = p.impliedFormat && DATES[p.impliedFormat]
  const tries = [usNumber(raw.trim(), r), code && formatValue(n, code, US), raw.trim().replaceAll(r.timeSep, ':').replace(',', '.')]
  const text = tries.find((t) => t && same(parseInput(t, opts, US)))
  return text ? { text } : { text: numberToText(n), ...(p.impliedFormat ? { format: p.impliedFormat } : {}) }
}

/**
 * A text to look for, or to put in its place: matched with what the formula bar shows, so a number in it is written as
 * the region does. Null: it cannot be said in the invariant form (a sign alone, or part of a number or date).
 */
export function invariantSearch(text: string, r: Region = region()): string | null {
  if (r === US) return text
  const p = parseInput(text, undefined, r), us = usNumber(text.trim(), r)
  if (typeof p.value === 'number' && text === text.trim() && us !== null && near(parseInput(us, undefined, US).value, p.value) && !/[/-]\d/.test(text)) return us
  const signs = [...new Set([r.decimal, r.thousands, r.list, r.dateSep, r.timeSep, '.', ',', ';', '/', '-', ':'])].map((c) => c.replace(/[.*+?^${}()|[\]\\/-]/g, '\\$&')).join('')
  return new RegExp(`\\d\\s?[${signs}]|[${signs}]\\s?\\d|^[^\\p{L}\\p{N}]*[${signs}][^\\p{L}\\p{N}]*$`, 'u').test(text) ? null : text
}

/** The region for texts that were written with its signs: its tag, or null when the user changed the signs of it. */
export function regionTag(r: Region = region()): string | null {
  const known = regionOf(r.tag)
  return (['decimal', 'thousands', 'list', 'order', 'dateSep'] as const).every((k) => known[k] === r[k]) ? r.tag : null
}

/**
 * Values and formulas in the boxes of dialogs (data validation, conditional formatting, Solver …): shown and typed the
 * way of the user's region, kept in the invariant form ("1.5", "=SUM(A1,B1)", dates as their serial number).
 */
import { invariantFormula, localFormula } from '../locale/formulaText'
import { region, US, type Region } from '../locale/region'
import { numberText, numberToText, parseNumber } from '../engine/values'
import { editText } from './index'
import { parseInput } from './input'

/** Typed text in the form it is kept in: a number or date as a number, a formula (also one without "=") in the invariant form. */
export function storedValue(text: string, r: Region = region()): string {
  const t = text.trim()
  if (t === '') return ''
  if (!t.startsWith('=')) {
    const p = parseInput(t, undefined, r)
    if (p.formula === undefined && typeof p.value === 'number') return numberToText(p.value)
  }
  return invariantFormula(t, r)
}

/** A kept value or formula as the user sees it; with `as`, numbers are dates or times. */
export function shownValue(text: string, as?: 'date' | 'time', r: Region = region()): string {
  if (text === '') return ''
  if (!text.startsWith('=')) {
    const p = parseInput(text, undefined, US)
    if (p.formula === undefined && typeof p.value === 'number') {
      const kind = as ?? (/^-?\d*\.?\d+(e[+-]?\d+)?$/i.test(text) ? undefined : isDateText(p.impliedFormat))
      return kind ? editText({ value: p.value }, kind === 'date' ? 'm/d/yyyy' : 'h:mm') : r === US ? text : numberText(p.value, r)
    }
  }
  return localFormula(text, r)
}
const isDateText = (code?: string): 'date' | 'time' | undefined => (!code ? undefined : /y|d/i.test(code) ? 'date' : /h/i.test(code) ? 'time' : undefined)

/** The items of a typed list ("Yes;No" where the list separator is ";"), kept with commas; an item cannot have one itself. */
export function storedList(text: string, r: Region = region()): { list: string } | { problem: string } {
  if (text.trim().startsWith('=')) return { list: invariantFormula(text.trim(), r) }
  if (r.list === ',') return { list: text }
  const items = text.split(r.list).map((x) => {
    const p = parseInput(x.trim(), undefined, r)
    return typeof p.value === 'number' && !p.impliedFormat ? numberToText(p.value) : x.trim()
  })
  const bad = items.find((x) => x.includes(','))
  return bad === undefined ? { list: items.join(',') } : { problem: `The item “${bad}” cannot contain a comma. Separate the items with “${r.list}”.` }
}
export function shownList(list: string, r: Region = region()): string {
  if (list.trim().startsWith('=')) return localFormula(list, r)
  if (r.list === ',') return list
  return list.split(',').map((x) => (/^\s*-?\d*\.\d+\s*$/.test(x) ? x.replace('.', r.decimal) : x)).join(r.list)
}

/** A number as it is typed ("1.5" or "1,5"), without grouping. */
export const boxNumber = (n: number): string => numberText(n, region())
/** What was typed into a box for a number, or NaN. Only outside the US more than Number() takes is read ("1.234,5"). */
export function typedNumber(text: string, r: Region = region()): number {
  const t = text.trim()
  if (t === '') return NaN
  if (r === US) return Number(t)
  return parseNumber(t, r) ?? Number(t.replace(r.decimal, '.'))
}

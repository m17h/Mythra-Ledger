import { describe, expect, it } from 'vitest'
import { parseInput } from '../commands/input'
import { regionOf, US } from './region'
import { invariantSearch, invariantTyped, regionTag } from './typedText'

const de = regionOf('de-DE'), year = new Date().getFullYear()
const typed = (t: string, r = de) => invariantTyped(t, undefined, r)

describe('what was typed, in the invariant form', () => {
  it('writes numbers and dates as in the US', () => {
    expect(typed('1.234,5')).toEqual({ text: '1,234.5' })
    expect(typed('1,5')).toEqual({ text: '1.5' })
    expect(typed('12,5 %').text).toBe('12.5 %')
    expect(typed('24.12.2026')).toEqual({ text: '12/24/2026' })
    expect(typed('5. Mai 2026').text).toBe('5-May-2026')
    expect(typed('13:45')).toEqual({ text: '13:45' })
    expect(typed('24.12.2026 13:45').text).toBe('12/24/2026 13:45:00')
  })
  it('keeps the format the US form cannot say', () => {
    expect(typed('12,50 €')).toEqual({ text: '12.5', format: '#,##0.00 "€"' })
    expect(typed('7,5 kg')).toEqual({ text: '7,5 kg' })
  })
  it('keeps text as text, also where the US would read a number', () => {
    expect(typed('1.5.2.1')).toEqual({ text: '1.5.2.1' })
    expect(typed('1,234.5')).toEqual({ text: "'1,234.5" })
    expect(typed('$5')).toEqual({ text: "'$5" })
    expect(typed("'1,5")).toEqual({ text: "'1,5" })
  })
  it('leaves formulas, which are in the invariant form already, but not those that begin with a sign', () => {
    expect(typed('=SUM(1.5,A2)')).toEqual({ text: '=SUM(1.5,A2)' })
    expect(typed('+A1*1,5')).toEqual({ text: '=+A1*1.5' })
  })
  it.each(['de-DE', 'fr-FR', 'de-CH', 'en-GB', 'sv-SE', 'ja-JP', 'pt-BR', 'fi-FI'])('means the same in %s', (tag) => {
    const r = regionOf(tag), n = `1${r.thousands}234${r.decimal}25`, s = r.dateSep, d = r.order === 'ymd' ? `2026${s}3${s}4` : r.order === 'dmy' ? `4${s}3${s}2026` : `3${s}4${s}2026`
    for (const raw of [n, `-${n}`, `(${n})`, `1${r.decimal}5e3`, `12${r.decimal}5%`, '3 1/2', d, '9:05', '9:05:07 PM', '25:30', '2026-03-04', `${d} 13:45`, `7 ${r.currency.symbol}`, 'WAHR', 'TRUE', '#N/A', 'abc', '3/4', 'Mar 2026']) {
      const was = parseInput(raw, undefined, r), { text, format } = invariantTyped(raw, undefined, r), now = parseInput(text, undefined, US)
      if (typeof was.value === 'number') expect(now.value, `${raw} -> ${text}`).toBeCloseTo(was.value, 9)
      else expect(now.value, `${raw} -> ${text}`).toEqual(was.value)
      expect(format ?? now.impliedFormat, `${raw} -> ${text}`).toBe(was.impliedFormat)
    }
  })
  it('does nothing in the US', () => expect(invariantTyped('1,234.5', undefined, US)).toEqual({ text: '1,234.5' }))
  it('keeps the day of this year', () => expect(parseInput(typed('24.12').text, undefined, US).value).toBe(parseInput(`12/24/${year}`, undefined, US).value))
})

describe('texts to find and replace', () => {
  it('writes numbers as in the US and says what cannot be said', () => {
    expect(invariantSearch('1,5', de)).toBe('1.5')
    expect(invariantSearch('West', de)).toBe('West')
    expect(invariantSearch('Dr. Who', de)).toBe('Dr. Who')
    for (const t of [',', ';', '24.12', '1,5 kg']) expect(invariantSearch(t, de), t).toBeNull()
    expect(invariantSearch(',', US)).toBe(',')
  })
})

it('names a region only when its signs are the usual ones', () => {
  expect(regionTag(de)).toBe('de-DE')
  expect(regionTag(regionOf('de-DE', { decimal: '.' }))).toBeNull()
})

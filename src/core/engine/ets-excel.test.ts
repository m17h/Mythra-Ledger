/**
 * The FORECAST.ETS functions compared with Microsoft Excel on about 1300 series: with trend, season,
 * steps, wandering levels and more or less noise (`fixtures/ets.json`, `scripts/excel/ets-cases.mjs`).
 */
import { describe, expect, it } from 'vitest'
import fixture from './fixtures/ets.json'
import { detectSeason, etsDeviation, fitEts } from './functions/ets'
import { book, err } from './testutil'

type Answers = (number | string)[]
const full = fixture.full as unknown as { y: number[]; a: Answers }[]
const given = fixture.given as unknown as { m: number; y: number[]; a: Answers }[]
const season = fixture.season as unknown as [number, number[]][]

const QUANTILE = 1.959963984540054
const close = (mine: number, excel: number | string, size: number): boolean =>
  typeof excel === 'number' && Math.abs(mine - excel) <= 1e-7 * Math.max(Math.abs(excel), size * 1e-3)

/** What differs from Excel's parameters, errors (RMSE), forecasts and intervals. */
function differences(y: number[], m: number, a: Answers, ahead: number[], half: number[]): string[] {
  const fit = fitEts(y, m)
  const size = Math.max(...y) - Math.min(...y)
  const last = fit.errors.slice(fit.statFrom)
  const rmse = Math.sqrt(last.reduce((s, e) => s + e * e, 0) / last.length)
  const out: string[] = []
  const check = (what: string, mine: number, excel: number | string, scale = size): void => {
    if (!close(mine, excel, scale)) out.push(`${what} ${mine}, Excel ${excel}`)
  }
  // Without errors many parameters are equally right, and which one Excel names is a matter of rounding.
  if (Number(a[6]) > 1e-9 * size) {
    check('alpha', fit.alpha, a[0], 1)
    check('beta', fit.beta, a[1], 1)
    check('gamma', fit.gamma, a[2], 1)
  }
  check('RMSE', rmse, a[6])
  ahead.forEach((h, i) => check(`+${h}`, fit.forecast(h), a[7 + i]))
  half.forEach((h, i) => check(`+${h} ±`, QUANTILE * etsDeviation(fit, m, h), a[7 + ahead.length + i]))
  return out
}

describe('FORECAST.ETS like Excel', () => {
  it('without a season', () => {
    for (const { y, a } of full) expect(differences(y, 1, a.slice(13), [1, 2], [1, 3]), JSON.stringify(y)).toEqual([])
  })

  it('with a given season', () => {
    for (const { m, y, a } of given) expect(differences(y, m, a, [1, 2, m + 1], [1, 2, m, m + 1, 2 * m + 1]), `${m} ${JSON.stringify(y)}`).toEqual([])
  })

  it('with the season it finds', () => {
    let same = 0
    for (const { y, a } of full) {
      const m = detectSeason(y)
      if (m !== a[0]) continue
      same++
      expect(differences(y, m || 1, a.slice(1), [1, 2, 5], [1, 3]), JSON.stringify(y)).toEqual([])
    }
    expect(same / full.length).toBeGreaterThan(0.93)
  })

  it('finds the season Excel finds in about 19 of 20 series', () => {
    const count = (from: number, to: number, right: (mine: number, excel: number) => boolean): number => {
      const some = season.filter(([, y]) => y.length >= from && y.length <= to)
      return some.filter(([s, y]) => right(detectSeason(y), s)).length / some.length
    }
    expect(count(0, 10, (a, b) => a === b)).toBe(1) // (this part of the rule is known exactly)
    expect(count(0, 1000, (a, b) => a === b)).toBeGreaterThan(0.94)
    expect(count(0, 1000, (a, b) => a > 0 === b > 0)).toBeGreaterThan(0.965)
  })

  it('gives the statistics', () => {
    const t = book()
    for (const { y, a } of full.slice(0, 40)) {
      const mine = [4, 5, 6, 7].map((k) => t.ev(`FORECAST.ETS.STAT({${y}},SEQUENCE(1,${y.length}),${k},0)`) as number)
      mine.forEach((v, i) => expect(Math.abs(v - Number(a[16 + i])), `${i + 4} ${y}`).toBeLessThanOrEqual(1e-7 * (1 + Number(a[16 + i]))))
    }
    expect(t.ev('FORECAST.ETS.STAT({5,5,5,5,5,5,5},{1,2,3,4,5,6,7},4)')).toBe(0)
    expect(t.ev('FORECAST.ETS.SEASONALITY({1,2,3,4,5,6,7},{1,2,3,4,5,6,7})')).toBe(0)
    expect(t.ev('FORECAST.ETS.SEASONALITY({1,2},{1,2,3})')).toEqual(err('#N/A'))
  })

  it('takes long series', () => {
    const y = Array.from({ length: 20_000 }, (_, i) => 0.01 * i + 10 * Math.sin((2 * Math.PI * i) / 48) + Math.sin(i * i))
    const from = performance.now()
    expect(detectSeason(y)).toBe(48)
    expect(fitEts(y, 48).forecast(12)).toBeCloseTo(0.01 * 20_011 + 10 * Math.sin((2 * Math.PI * 20_011) / 48), -1)
    expect(performance.now() - from).toBeLessThan(3000)
    // Both ways to the spectrum and the autocorrelation agree.
    for (const n of [250, 256, 257, 300]) expect(detectSeason(y.slice(0, n))).toBe(48)
  })
})

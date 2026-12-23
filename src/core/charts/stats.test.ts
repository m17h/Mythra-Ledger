import { describe, expect, it } from 'vitest'
import { dateSlots } from './axes'
import { axisScale, project } from './scale'
import { squarify, waterfallSteps } from './special'
import { boxStats, coefficient, errorAmounts, fitTrendline, histogramBins, paretoTotals, trendlineName } from './stats'

const xs = [1, 2, 3, 4, 5, 6]
const near = (a: number | null | undefined, b: number) => expect(a!).toBeCloseTo(b, 6)

describe('trendlines', () => {
  it('fits each kind exactly to data made with it', () => {
    const cases: [Parameters<typeof fitTrendline>[0], (x: number) => number][] = [
      [{ type: 'linear' }, (x) => 3 * x - 2], [{ type: 'exponential' }, (x) => 2 * Math.exp(0.3 * x)], [{ type: 'logarithmic' }, (x) => 4 * Math.log(x) + 1],
      [{ type: 'power' }, (x) => 1.5 * x ** 1.7], [{ type: 'polynomial', order: 3 }, (x) => x ** 3 - 2 * x * x + 5]
    ]
    for (const [t, f] of cases) {
      const fit = fitTrendline(t, xs, xs.map(f))!
      near(fit.r2, 1)
      near(fit.at!(8), f(8))
    }
  })
  it('writes the equation as Excel does', () => {
    expect(fitTrendline({ type: 'linear' }, xs, xs.map((x) => 3 * x - 2))!.equation).toBe('y = 3x - 2')
    expect(fitTrendline({ type: 'polynomial', order: 2 }, xs, xs.map((x) => x * x - x + 4))!.equation).toBe('y = x² - x + 4')
    expect(coefficient(12.34567)).toBe('12.346'); expect(coefficient(0.123456)).toBe('0.1235'); expect(coefficient(0.00001234)).toBe('1E-05')
  })
  it('goes through a fixed intercept, skips blanks and averages over periods', () => {
    const fit = fitTrendline({ type: 'linear', intercept: 0 }, [1, 2, 3, 4], [2, null, 6, 8])!
    near(fit.at!(0), 0); near(fit.at!(10), 20)
    expect(fitTrendline({ type: 'movingAverage', period: 3 }, xs, [3, 6, 9, 12, 15, 18])!.points).toEqual([{ x: 3, y: 6 }, { x: 4, y: 9 }, { x: 5, y: 12 }, { x: 6, y: 15 }])
  })
  it('has none where the data cannot carry it', () => {
    expect(fitTrendline({ type: 'exponential' }, xs, [1, 2, -1, 4, 5, 6])).toBeNull()
    expect(fitTrendline({ type: 'logarithmic' }, [0, 1, 2], [1, 2, 3])).toBeNull()
    expect(fitTrendline({ type: 'polynomial', order: 6 }, [1, 2, 3], [1, 2, 3])).toBeNull()
    expect(fitTrendline({ type: 'linear' }, [1], [1])).toBeNull()
  })
  it('is named after its kind and series', () => {
    expect(trendlineName({ type: 'linear' }, 'North')).toBe('Linear (North)')
    expect(trendlineName({ type: 'movingAverage', period: 3 }, 'North')).toBe('3 per. Mov. Avg. (North)')
  })
})

describe('error amounts', () => {
  it('fixed, percent, standard deviation and error, custom', () => {
    const v = [10, 20, null, 30]
    expect(errorAmounts({ type: 'fixed', show: 'both', value: 2 }, v).plus).toEqual([2, 2, null, 2])
    expect(errorAmounts({ type: 'percent', show: 'both', value: 10 }, v).plus).toEqual([1, 2, null, 3])
    expect(errorAmounts({ type: 'stdDev', show: 'both', value: 1 }, v)).toMatchObject({ plus: [10, 10, null, 10], centre: 20 })
    near(errorAmounts({ type: 'stdErr', show: 'both' }, v).plus[0], 10 / Math.sqrt(3))
    expect(errorAmounts({ type: 'custom', show: 'both' }, v, { plus: [1, 2, 3, 4], minus: [5] })).toEqual({ plus: [1, 2, null, 4], minus: [5, 5, null, 5] })
  })
})

describe('distributions', () => {
  it('bins: every value once, by width, count, and with open ends', () => {
    const v = Array.from({ length: 100 }, (_, i) => i)
    for (const o of [undefined, { by: 'width', width: 15 }, { by: 'count', count: 4 }, { by: 'width', width: 20, underflow: 10, overflow: 80 }] as const) expect(histogramBins(v, o).reduce((a, b) => a + b.count, 0)).toBe(100)
    expect(histogramBins(v, { by: 'count', count: 4 })).toHaveLength(4)
    const open = histogramBins(v, { by: 'width', width: 35, underflow: 10, overflow: 80 })
    expect(open.map((b) => b.label)).toEqual(['≤ 10', '(10, 45]', '(45, 80]', '> 80'])
    expect(open.map((b) => b.count)).toEqual([11, 35, 35, 19])
    expect(histogramBins([], undefined)).toEqual([])
    expect(histogramBins([5, 5, 5], undefined)[0].count).toBe(3)
  })
  it('quartiles with and without the median, and outliers', () => {
    const v = [1, 2, 3, 4, 5, 6, 7, 40]
    expect(boxStats(v)).toMatchObject({ q1: 2.25, median: 4.5, q3: 6.75, low: 1, high: 7, outliers: [40] })
    expect(boxStats(v, { inclusive: true })).toMatchObject({ q1: 2.75, median: 4.5, q3: 6.25 })
    expect(boxStats(v, { outliers: false })).toMatchObject({ high: 40, outliers: [] })
    expect(boxStats([null])).toBeNull()
  })
  it('adds up categories for a Pareto chart, largest first', () => {
    expect(paretoTotals(['a', 'b', 'a'], [1, 5, 3])).toEqual([{ label: 'b', value: 5 }, { label: 'a', value: 4 }])
  })
  it('waterfall: steps float, totals start at zero', () => {
    const s = waterfallSteps([10, -4, 6], [2])
    expect(s.kind).toEqual(['up', 'down', 'total'])
    expect(s.lo.slice(0, 2)).toEqual([0, 10]); expect(s.hi.slice(0, 2)).toEqual([10, 6]) // from and to
    expect(s.lo[2]).toBe(0)
  })
  it('treemap tiles fill the box in proportion', () => {
    const tiles = squarify([6, 3, 1], { x: 0, y: 0, w: 100, h: 50 })
    tiles.forEach((t, i) => near(t.w * t.h, [3000, 1500, 500][i]))
  })
})

describe('axis scales', () => {
  it('fixed bounds and units run from the lower bound', () => {
    expect(axisScale(0, 90, { min: 5, max: 65, major: 20 })).toMatchObject({ min: 5, max: 65, ticks: [5, 25, 45, 65] })
    expect(axisScale(0, 80, { major: 30 }).ticks.slice(0, 4)).toEqual([0, 30, 60, 90])
  })
  it('logarithmic, with minor ticks', () => {
    const s = axisScale(3, 4500, { log: 10 }, { minor: true })
    expect(s.ticks).toEqual([1, 10, 100, 1000, 10000])
    expect(s.minor).toContain(300)
    near(project(100, s, 0, 400), 200)
  })
  it('a tiny unit does not make millions of ticks', () => {
    expect(axisScale(0, 1e6, { major: 0.001 }).ticks.length).toBeLessThan(2000)
  })
  it('a date axis gives each month its slot', () => {
    const d = dateSlots([45292, 45323, 45444], { type: 'date' })! // 2024-01-01, 02-01, 06-01
    expect(d).toMatchObject({ base: 'months', slots: 6, at: [0, 1, 5] })
    expect(dateSlots([45292, 45294], { type: 'date' })).toMatchObject({ base: 'days', slots: 3 })
  })
})

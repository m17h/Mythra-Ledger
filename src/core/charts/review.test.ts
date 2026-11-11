/** Regression tests for chart/sparkline review findings. */
import { describe, expect, it } from 'vitest'
import type { ChartDef, SparklineGroup } from '../model/types'
import type { ChartData, SeriesData } from './data'
import { buildScene, stackSeries, type Shape } from './scene'
import { niceScale } from './scale'
import { resizeRect } from './anchor'
import { effectiveSparkValues, sparkBounds, sparkGeometry, valueRange } from './sparkline'

const anchor = { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } }
const ser = (values: (number | null)[], over: Partial<SeriesData> = {}): SeriesData => ({ name: 's', values, color: '#4472C4', type: 'column', secondary: false, ...over })
const data = (series: SeriesData[], n = series[0].values.length): ChartData => ({ categories: Array.from({ length: n }, (_, i) => `c${i}`), series, numericCategories: false })
const texts = (shapes: Shape[]) => shapes.filter((s): s is Extract<Shape, { t: 'text' }> => s.t === 'text').map((s) => s.text)

describe('review fixes', () => {
  it('#3 a single-slice pie / doughnut draws a full circle', () => {
    for (const type of ['pie', 'doughnut'] as const) {
      for (const values of [[10], [10, 0]]) {
        const def: ChartDef = { id: 'c', type, series: [{ values: 'A1' }], anchor }
        const sc = buildScene(def, data([ser(values)]), 400, 300)
        const slice = sc.shapes.find((s) => s.t === 'path' && s.fill === '#4472C4') as Extract<Shape, { t: 'path' }> | undefined
        expect(slice).toBeDefined()
        // two arcs per circle; doughnut has an inner ring too
        expect((slice!.d.match(/A/g) ?? []).length).toBe(type === 'pie' ? 2 : 4)
        const nums = slice!.d.match(/-?\d+(\.\d+)?/g)!.map(Number)
        expect(Math.max(...nums) - Math.min(...nums)).toBeGreaterThan(50)
      }
    }
  })

  it('#9 tiny magnitudes keep distinct ticks', () => {
    const a = niceScale(1e-16, 3e-16)
    expect(a.max).toBeGreaterThan(a.min)
    expect(new Set(a.ticks).size).toBe(a.ticks.length)
    expect(a.ticks.length).toBeGreaterThan(2)
    const def: ChartDef = { id: 'c', type: 'line', series: [{ values: 'A1' }], anchor }
    const sc = buildScene(def, data([ser([1e-12, 3e-12, 2e-12], { type: 'line' })]), 480, 288)
    const labels = texts(sc.shapes).filter((t) => /E-|0\.0/.test(t))
    expect(new Set(labels).size).toBeGreaterThan(2)
    expect(labels.every((t) => t !== '0' || labels.length > 1)).toBe(true)
  })

  it('#10 combo stacking only stacks like-typed series on the same axis', () => {
    const series = [ser([1, 2]), ser([3, 4]), ser([100, 200], { type: 'line', secondary: true })]
    const st = stackSeries(series, 2, 'stacked')
    expect(st.hi[1]).toEqual([4, 6])
    expect(st.hi[2]).toEqual([100, 200])
    expect(st.lo[2]).toEqual([0, 0])
    const pc = stackSeries(series, 2, 'percent')
    expect(pc.hi[1][0]).toBeCloseTo(1)
    expect(pc.hi[2][0]).toBeCloseTo(1)
  })

  it('#14 line axes scale from the data; columns keep zero', () => {
    const line: ChartDef = { id: 'c', type: 'line', series: [{ values: 'A1' }], anchor }
    const sc = buildScene(line, data([ser([950, 980, 1000], { type: 'line' })]), 480, 288)
    expect(sc.valueScale!.min).toBeGreaterThan(800)
    expect(sc.valueScale!.max).toBeLessThan(1100)
    const col: ChartDef = { ...line, type: 'column' }
    expect(buildScene(col, data([ser([950, 980, 1000])]), 480, 288).valueScale!.min).toBe(0)
  })

  it('#13 connected scatter with a shorter X range has no NaN', () => {
    const def: ChartDef = { id: 'c', type: 'scatter', series: [{ values: 'A1' }], anchor, style: { lines: true } }
    const s = ser([1, 2, 3, 4, 5], { type: 'scatter', xValues: [1, 2, 3] })
    const sc = buildScene(def, data([s]), 480, 288)
    const paths = sc.shapes.filter((x): x is Extract<Shape, { t: 'path' }> => x.t === 'path')
    expect(paths.some((p) => /NaN|Infinity/.test(p.d))).toBe(false)
  })

  it('#12 aspect-locked corner resize follows vertical drags', () => {
    const r = { x: 100, y: 100, w: 200, h: 100 }
    const se = resizeRect(r, 'se', 0, 50, true)
    expect(se.h).toBeCloseTo(150)
    expect(se.w).toBeCloseTo(300)
    const nw = resizeRect(r, 'nw', 0, -50, true)
    expect(nw.h).toBeCloseTo(150)
    expect(nw.x + nw.w).toBeCloseTo(300)
    expect(nw.y + nw.h).toBeCloseTo(200)
  })

  it('#11 "empty cells as zero" is applied before the bounds', () => {
    const g: SparklineGroup = { id: 'g', type: 'line', sparklines: [], displayEmptyCellsAs: 'zero' }
    const vals = effectiveSparkValues(g, [5, null, 8])
    const geo = sparkGeometry(g, vals, sparkBounds(g, valueRange(vals), null), 100, 20)
    const pts = geo.lines.flat()
    expect(pts).toHaveLength(3)
    expect(pts.every((p) => p.y >= 0 && p.y <= 20)).toBe(true)
    expect(pts[1].y).toBeCloseTo(18)
  })
})

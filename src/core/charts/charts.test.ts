import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { niceNum, niceScale } from './scale'
import { anchorAt, anchorRect, rectToAnchor, resizeRect, type AxisLike } from './anchor'
import { chartDataRange, chartFromRange, guessLayout, recommendType, seriesFromRange } from './fromRange'
import { resolveChartData } from './data'
import { buildScene, linePath, pieSlices, stackSeries, type Shape } from './scene'
import { seriesColor, shade } from './palette'
import { addChart, deleteObjects, duplicateObject, reorderObject, setObjectAnchors, sheetObjects, updateChart, addImage } from '../commands/objects'
import type { ChartDef } from '../model/types'

/** Uniform axis with optional per-index overrides (mirrors the renderer's Axis). */
function axis(def: number, over: Record<number, number> = {}, count = 1_000_000): AxisLike {
  const size = (i: number) => over[i] ?? def
  return {
    count,
    size,
    offset: (i: number) => {
      let o = i * def
      for (const [k, v] of Object.entries(over)) if (+k < i) o += v - def
      return o
    },
    indexAt(px: number) {
      let i = 0
      let o = 0
      while (i < count - 1 && o + size(i) <= px) {
        o += size(i)
        i++
      }
      while (i < count - 1 && size(i) === 0) i++
      return i
    }
  }
}

function sample(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const rows: (string | number | null)[][] = [
    [null, 'North', 'South'],
    ['Jan', 10, 20],
    ['Feb', 15, 18],
    ['Mar', 30, 12],
    ['Apr', 25, 22]
  ]
  wb.transact('seed', () => rows.forEach((r, i) => r.forEach((v, j) => cmd.setCellInput(wb, s.id, i, j, v === null ? '' : String(v)))))
  return wb
}
const block = { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } }

describe('scale', () => {
  it('rounds to 1/2/2.5/5 steps', () => {
    expect(niceNum(7, false)).toBe(10)
    expect(niceNum(0.23, false)).toBe(0.25)
    expect(niceNum(1.7, true)).toBe(2)
  })
  it('includes zero for positive data and leaves headroom like Excel', () => {
    const s = niceScale(10, 30, { maxTicks: 6, includeZero: true })
    expect(s.min).toBe(0)
    expect(s.max).toBeGreaterThan(30)
    expect(s.ticks[0]).toBe(0)
    expect(s.ticks.every((t, i) => i === 0 || Math.abs(t - s.ticks[i - 1] - s.step) < 1e-9)).toBe(true)
  })
  it('keeps a narrow band away from zero', () => {
    const s = niceScale(950, 1000, { maxTicks: 5 })
    expect(s.min).toBeGreaterThan(0)
    expect(s.min).toBeLessThanOrEqual(950)
    expect(s.max).toBeGreaterThanOrEqual(1000)
  })
  it('handles negatives, a single value and clean decimals', () => {
    const neg = niceScale(-35, 12, { maxTicks: 6 })
    expect(neg.min).toBeLessThanOrEqual(-35)
    expect(neg.ticks).toContain(0)
    const one = niceScale(5, 5)
    expect(one.min).toBe(0)
    expect(one.max).toBeGreaterThan(5)
    const dec = niceScale(0.1, 0.7, { maxTicks: 6 })
    expect(dec.ticks.map(String).every((t) => t.length < 6)).toBe(true)
  })
})

describe('anchor math', () => {
  const cols = axis(64, { 2: 100 })
  const rows = axis(20)
  it('maps anchors to rects including offsets and custom widths', () => {
    const r = anchorRect({ from: { row: 1, col: 1, dx: 10, dy: 5 }, to: { row: 4, col: 3, dx: 0, dy: 0 } }, cols, rows, 1)
    expect(r).toEqual({ x: 74, y: 25, w: 154, h: 55 })
  })
  it('round-trips rect -> anchor -> rect at zoom', () => {
    const zoomCols = axis(128, { 2: 200 })
    const zoomRows = axis(40)
    const rect = { x: 150, y: 63, w: 300, h: 170 }
    const a = rectToAnchor(rect, zoomCols, zoomRows, 2)
    const back = anchorRect(a, zoomCols, zoomRows, 2)
    expect(back.x).toBeCloseTo(rect.x, 0)
    expect(back.w).toBeCloseTo(rect.w, 0)
    expect(back.h).toBeCloseTo(rect.h, 0)
    expect(a.from.dx! * 2 + zoomCols.offset(a.from.col)).toBeCloseTo(150, 1)
  })
  it('anchorAt sizes an object from a cell', () => {
    const a = anchorAt(2, 4, 480, 288, cols, rows, 1)
    const r = anchorRect(a, cols, rows, 1)
    expect(r.w).toBeCloseTo(480, 0)
    expect(r.h).toBeCloseTo(288, 0)
    expect(a.from).toMatchObject({ row: 2, col: 4, dx: 0, dy: 0 })
  })
  it('resize handles respect minimum size and aspect lock', () => {
    const r = { x: 100, y: 100, w: 200, h: 100 }
    expect(resizeRect(r, 'se', 20, 10)).toEqual({ x: 100, y: 100, w: 220, h: 110 })
    expect(resizeRect(r, 'nw', 300, 0).w).toBe(8)
    const locked = resizeRect(r, 'se', 100, 0, true)
    expect(locked.w / locked.h).toBeCloseTo(2, 5)
  })
})

describe('chart from range', () => {
  it('detects header row, label column and series by columns', () => {
    const wb = sample()
    const s = wb.sheets[0]
    expect(guessLayout(s, block)).toEqual({ byColumns: true, headerRow: true, labelCol: true })
    const series = seriesFromRange(s, block, 'column')
    expect(series).toHaveLength(2)
    expect(series[0]).toEqual({ values: 'Sheet1!$B$2:$B$5', name: 'Sheet1!$B$1', categories: 'Sheet1!$A$2:$A$5' })
    expect(recommendType(wb, s, block)).toBe('column')
  })
  it('wide blocks plot series by rows; scatter uses first column as X', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    for (let c = 0; c < 6; c++) {
      cmd.setCellInput(wb, s.id, 0, c, String(c * 2))
      cmd.setCellInput(wb, s.id, 1, c, String(c * 3))
    }
    const wide = { start: { row: 0, col: 0 }, end: { row: 1, col: 5 } }
    expect(guessLayout(s, wide).byColumns).toBe(false)
    expect(seriesFromRange(s, wide, 'line')).toHaveLength(2)
    const tall = { start: { row: 0, col: 0 }, end: { row: 5, col: 1 } }
    for (let r = 0; r < 6; r++) {
      cmd.setCellInput(wb, s.id, r, 0, String(r))
      cmd.setCellInput(wb, s.id, r, 1, String(r * r))
    }
    expect(recommendType(wb, s, tall)).toBe('scatter')
    const xy = seriesFromRange(s, tall, 'scatter')
    expect(xy).toEqual([{ values: 'Sheet1!$B$1:$B$6', xValues: 'Sheet1!$A$1:$A$6', name: undefined }])
  })
  it('finds the data range of a chart again', () => {
    const wb = sample()
    const def = chartFromRange(wb, wb.sheets[0], block, 'line')
    expect(chartDataRange({ ...def, id: 'c', anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } })).toEqual({ sheet: 'Sheet1', range: block })
  })
})

describe('live chart data', () => {
  it('reads values, names, categories and formats; updates with the cells', () => {
    const wb = sample()
    const s = wb.sheets[0]
    cmd.formatRange(wb, s.id, { start: { row: 1, col: 1 }, end: { row: 4, col: 2 } }, { numberFormat: '$#,##0' })
    const def: ChartDef = { id: 'c', anchor: { from: { row: 0, col: 4 }, to: { row: 10, col: 10 } }, ...chartFromRange(wb, s, block, 'column') }
    let d = resolveChartData(wb, s.id, def)
    expect(d.categories).toEqual(['Jan', 'Feb', 'Mar', 'Apr'])
    expect(d.series.map((x) => x.name)).toEqual(['North', 'South'])
    expect(d.series[0].values).toEqual([10, 15, 30, 25])
    expect(d.valueFormat).toBe('$#,##0')
    cmd.setCellInput(wb, s.id, 1, 1, '99')
    cmd.setCellInput(wb, s.id, 0, 1, 'East')
    d = resolveChartData(wb, s.id, def)
    expect(d.series[0].values[0]).toBe(99)
    expect(d.series[0].name).toBe('East')
  })
  it('skips hidden rows and treats blanks as gaps', () => {
    const wb = sample()
    const s = wb.sheets[0]
    cmd.setHidden(wb, s.id, 'row', 2, 2, true)
    cmd.setCellInput(wb, s.id, 3, 1, '')
    const def: ChartDef = { id: 'c', anchor: { from: { row: 0, col: 4 }, to: { row: 10, col: 10 } }, ...chartFromRange(wb, s, block, 'line') }
    const d = resolveChartData(wb, s.id, def)
    expect(d.categories).toEqual(['Jan', 'Mar', 'Apr'])
    expect(d.series[0].values).toEqual([10, null, 25])
  })
  it('follows formula results', () => {
    const wb = sample()
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 4, 1, '=B2*10')
    const def: ChartDef = { id: 'c', anchor: { from: { row: 0, col: 4 }, to: { row: 10, col: 10 } }, ...chartFromRange(wb, s, block, 'column') }
    expect(resolveChartData(wb, s.id, def).series[0].values[3]).toBe(100)
    cmd.setCellInput(wb, s.id, 1, 1, '7')
    expect(resolveChartData(wb, s.id, def).series[0].values[3]).toBe(70)
  })
})

describe('scene', () => {
  const finite = (shapes: Shape[]) =>
    shapes.every((sh) => Object.values(sh).every((v) => typeof v !== 'number' || Number.isFinite(v)) && (sh.t !== 'path' || !/NaN|Infinity/.test(sh.d)))
  const make = (type: ChartDef['type'], extra: Partial<ChartDef> = {}) => {
    const wb = sample()
    const s = wb.sheets[0]
    const def: ChartDef = { id: 'c', anchor: { from: { row: 0, col: 4 }, to: { row: 10, col: 10 } }, ...chartFromRange(wb, s, block, type), ...extra }
    return { def, data: resolveChartData(wb, s.id, def) }
  }
  for (const type of ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'bubble', 'radar', 'stock', 'combo'] as const) {
    it(`renders a ${type} chart with finite geometry`, () => {
      const { def, data } = make(type)
      const sc = buildScene(def, data, 480, 288)
      expect(sc.shapes.length).toBeGreaterThan(5)
      expect(finite(sc.shapes)).toBe(true)
      expect(sc.plot.w).toBeGreaterThan(50)
    })
  }
  it('columns: title, legend, value axis from zero with source-formatted ticks', () => {
    const wb = sample()
    const s = wb.sheets[0]
    cmd.formatRange(wb, s.id, { start: { row: 1, col: 1 }, end: { row: 4, col: 2 } }, { numberFormat: '0.0' })
    const def: ChartDef = { id: 'c', anchor: { from: { row: 0, col: 4 }, to: { row: 10, col: 10 } }, ...chartFromRange(wb, s, block, 'column'), title: 'Sales' }
    const sc = buildScene(def, resolveChartData(wb, s.id, def), 480, 288)
    const texts = sc.shapes.filter((x): x is Extract<Shape, { t: 'text' }> => x.t === 'text').map((x) => x.text)
    expect(texts).toContain('Sales')
    expect(texts).toContain('North')
    expect(texts).toContain('Jan')
    expect(texts).toContain('0.0')
    expect(sc.valueScale!.min).toBe(0)
    expect(sc.valueScale!.max).toBeGreaterThanOrEqual(30)
    const bars = sc.shapes.filter((x) => x.t === "rect" && x.fill === seriesColor(0) && x.w !== 9)
    expect(bars).toHaveLength(4)
  })
  it('stacking and percent stacking', () => {
    const series = [
      { name: 'a', values: [1, 2, -1], color: '#000', type: 'column' as const, secondary: false },
      { name: 'b', values: [3, null, -2], color: '#111', type: 'column' as const, secondary: false }
    ]
    const st = stackSeries(series, 3, 'stacked')
    expect(st.hi[1]).toEqual([4, null, -3])
    expect(st.lo[1]).toEqual([1, null, -1])
    const pc = stackSeries(series, 3, 'percent')
    expect(pc.hi[1][0]).toBeCloseTo(1)
    expect(pc.hi[0][0]).toBeCloseTo(0.25)
  })
  it('pie slices start at 12 o’clock and sum to a full turn', () => {
    const sl = pieSlices([1, 1, 2, null, 0])
    expect(sl).toHaveLength(3)
    expect(sl[0].a0).toBeCloseTo(-Math.PI / 2)
    expect(sl[2].a1 - sl[0].a0).toBeCloseTo(Math.PI * 2)
    expect(sl[2].fraction).toBeCloseTo(0.5)
  })
  it('decimates very long lines', () => {
    const pts = Array.from({ length: 50_000 }, (_, i) => [i / 100, Math.sin(i)] as [number, number])
    const d = linePath(pts, 500)
    expect(d.length).toBeLessThan(50_000 * 3)
    expect(d.startsWith('M')).toBe(true)
  })
  it('empty charts say so instead of crashing', () => {
    const def: ChartDef = { id: 'c', type: 'column', series: [], anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } }
    const sc = buildScene(def, { categories: [], series: [], numericCategories: false }, 300, 200)
    expect(sc.shapes.some((x) => x.t === 'text' && /data/.test(x.text))).toBe(true)
  })
  it('palette cycles and darkens', () => {
    expect(seriesColor(0)).toBe('#4472C4')
    expect(seriesColor(12)).not.toBe(seriesColor(0))
    expect(shade('#808080', 0.5)).toBe('#404040')
  })
})

describe('object commands (undoable)', () => {
  const anchor = { from: { row: 1, col: 5 }, to: { row: 15, col: 12 } }
  it('insert / update / move / delete are single undo steps', () => {
    const wb = sample()
    const s = wb.sheets[0]
    const cid = addChart(wb, s.id, { ...chartFromRange(wb, s, block, 'column'), anchor })
    expect(s.props.charts).toHaveLength(1)
    updateChart(wb, s.id, cid, { type: 'line', title: 'T' })
    expect(s.props.charts[0].type).toBe('line')
    setObjectAnchors(wb, s.id, new Map([[cid, { from: { row: 3, col: 6 }, to: { row: 17, col: 13 } }]]))
    expect(s.props.charts[0].anchor.from.row).toBe(3)
    deleteObjects(wb, s.id, [cid])
    expect(s.props.charts).toHaveLength(0)
    wb.undo()
    expect(s.props.charts[0].anchor.from.row).toBe(3)
    wb.undo()
    expect(s.props.charts[0].anchor.from.row).toBe(1)
    wb.undo()
    expect(s.props.charts[0].type).toBe('column')
    wb.undo()
    expect(s.props.charts).toHaveLength(0)
    wb.redo()
    expect(s.props.charts).toHaveLength(1)
  })
  it('z-order across charts and pictures, and duplicate', () => {
    const wb = sample()
    const s = wb.sheets[0]
    const png = 'data:image/png;base64,iVBORw0KGgo='
    const a = addChart(wb, s.id, { type: 'column', series: [], anchor })
    const b = addImage(wb, s.id, { src: png, anchor })
    expect(sheetObjects(wb, s.id).map((o) => o.obj.id)).toEqual([a, b])
    reorderObject(wb, s.id, b, 'back')
    expect(sheetObjects(wb, s.id).map((o) => o.obj.id)).toEqual([b, a])
    wb.undo()
    expect(sheetObjects(wb, s.id).map((o) => o.obj.id)).toEqual([a, b])
    const c = duplicateObject(wb, s.id, a, { from: { row: 2, col: 6 }, to: { row: 16, col: 13 } })!
    expect(sheetObjects(wb, s.id).at(-1)!.obj.id).toBe(c)
    expect(() => addImage(wb, s.id, { src: 'javascript:alert(1)', anchor })).toThrow()
  })
  it('chart references and anchors follow inserted rows', () => {
    const wb = sample()
    const s = wb.sheets[0]
    const cid = addChart(wb, s.id, { ...chartFromRange(wb, s, block, 'column'), anchor })
    cmd.insertRows(wb, s.id, 0, 2)
    const ch = s.props.charts.find((c) => c.id === cid)!
    expect(ch.series[0].values).toBe('Sheet1!$B$4:$B$7')
    expect(ch.series[0].name).toBe('Sheet1!$B$3')
    expect(ch.anchor.from.row).toBe(3)
    expect(resolveChartData(wb, s.id, ch).series[0].values).toEqual([10, 15, 30, 25])
  })
})

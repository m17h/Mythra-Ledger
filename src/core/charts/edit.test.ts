import { describe, expect, it } from 'vitest'
import { createEngine } from '../engine'
import { setRangeInputs } from '../commands'
import type { ChartDef } from '../model/types'
import { Workbook } from '../model/workbook'
import { resolveChartData } from './data'
import { abilities, axisTitleOf, canMove, deleteElement, fillOf, lineOf, moveLabel, patchPoint, placeElement, resetElement, setAxisTitle, setFill, setLine, setText, textOf } from './edit'
import { chartFromRange, guessLayout } from './fromRange'
import { applyLayout, applyStyle, applyTemplate, CHART_STYLES, chartLayouts, styleOf, templateOf } from './presets'
import { buildScene } from './scene'
import { VARIANTS, variantOf, variantPatch } from './variants'

const A = { from: { row: 0, col: 5 }, to: { row: 10, col: 12 } }
const wb = new Workbook()
createEngine(wb)
const s = wb.sheets[0]
setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['', 'North', 'South', 'West'], ['Jan', '30', '22', '14'], ['Feb', '42', '30', '18'], ['Mar', '35', '12', '25'], ['Apr', '58', '41', '30']])
setRangeInputs(wb, s.id, { row: 10, col: 0 }, [['Year', 'Quarter', 'Sales'], ['2023x', 'Q1', '5'], ['', 'Q2', '7'], ['2024x', 'Q1', '9'], ['', 'Q2', '4']])
const block = { start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }
const chart = (more: Partial<ChartDef> = {}): ChartDef => ({ id: 'c', anchor: A, ...chartFromRange(wb, s, block, more.type ?? 'column'), ...more })
const scene = (d: ChartDef) => buildScene(d, resolveChartData(wb, s.id, d), 480, 288)
const el = (d: ChartDef, id: string) => scene(d).elements.find((e) => e.id === id)
const put = (d: ChartDef, p: Partial<ChartDef>): ChartDef => JSON.parse(JSON.stringify({ ...d, ...p }))

describe('chart types', () => {
  it('every subtype can be made from any other, is recognised again and draws', () => {
    for (const from of ['column', 'scatter', 'combo', 'sunburst', 'pie'] as const) for (const v of VARIANTS) {
      const d = put(chart({ type: from }), variantPatch(v, chart({ type: from })))
      // A combination needs two series to be told from another.
      if (v.type !== 'combo' || d.series.length > 1) expect([from, variantOf(d).id]).toEqual([from, v.id])
      expect(scene(d).shapes.length, v.id).toBeGreaterThan(3)
    }
  })

  it('two columns of text become levels of the categories', () => {
    const r = { start: { row: 10, col: 0 }, end: { row: 14, col: 2 } }
    expect(guessLayout(s, r)).toEqual({ byColumns: true, headerRow: true, labelCol: true, labelCols: 2 })
    const d = { id: 'x', anchor: A, ...chartFromRange(wb, s, r, 'treemap') }
    expect(d.series).toEqual([{ name: 'Sheet1!$C$11', values: 'Sheet1!$C$12:$C$15', categories: 'Sheet1!$A$12:$B$15', labels: { category: true } }])
    expect(resolveChartData(wb, s.id, d).levels).toEqual([['2023x', '', '2024x', '']])
  })
})

describe('changing an element', () => {
  it('colours a bar series and a line series by what they show', () => {
    const bar = put(chart(), setFill(chart(), 'series:1', { color: 'accent3', transparency: 0.5 }))
    expect(bar.series[1]).toMatchObject({ color: 'accent3', fill: { transparency: 0.5 } }); expect(fillOf(bar, 'series:1')).toEqual({ color: 'accent3', transparency: 0.5 })
    const line = chart({ type: 'line' })
    expect(fillOf(line, 'series:0')).toBeUndefined()
    const l = put(line, setLine(line, 'series:0', { color: '#FF0000', width: 4, dash: 'dash' }))
    expect(l.series[0]).toMatchObject({ color: '#FF0000', line: { width: 4, dash: 'dash' } })
    expect(put(l, setLine(l, 'series:0', null)).series[0]).toEqual(line.series[0])
  })

  it('formats one point, and forgets the point when nothing is left', () => {
    const d = put(chart(), setFill(chart(), 'point:0:2', { color: 'accent5' }))
    expect(d.series[0].points).toEqual([{ index: 2, fill: { color: 'accent5' } }])
    expect(put(d, setFill(d, 'point:0:2', null)).series[0].points).toBeUndefined()
    const both = put(d, patchPoint(d, 0, 1, { explosion: 10 }))
    expect(both.series[0].points!.map((p) => p.index)).toEqual([1, 2])
  })

  it('sets text and axis titles where the axis stands', () => {
    const d = chart({ type: 'bar' })
    const t = put(d, setAxisTitle(d, 'cat', 'Months'))
    expect(t.yAxisTitle).toBe('Months'); expect(axisTitleOf(t, 'cat')).toBe('Months'); expect(el(t, 'axisTitle:cat')).toBeTruthy()
    const f = put(d, setText(d, 'axis:val', { bold: true, size: 14 }))
    expect(textOf(f, 'axis:val')).toEqual({ bold: true, size: 14 })
  })

  it('deletes each kind of element', () => {
    const d = chart({ xAxisTitle: 'x', yAxisTitle: 'y', dataLabels: true, dataTable: {} })
    for (const id of ['title', 'legend', 'axis:val', 'axisTitle:cat', 'table']) {
      expect(el(d, id), id).toBeTruthy()
      expect(el(put(d, deleteElement(d, id)!), id), id).toBeFalsy()
    }
    expect(put(d, deleteElement(d, 'series:1')!).series).toHaveLength(2)
    expect(deleteElement(chart({ pivot: { id: 'p' } }), 'series:1')).toBeNull()
    expect(scene(put(d, deleteElement(d, 'legendEntry:1')!)).shapes.some((x) => x.el === 'legendEntry:1')).toBe(false)
  })

  it('moves elements to where they are dropped, never outside the chart', () => {
    const d = chart(), sc = scene(d)
    for (const id of ['title', 'legend', 'plot']) {
      expect(canMove(d, id)).toBe(true)
      const b = sc.elements.find((e) => e.id === id)!
      const at = el(put(d, placeElement(d, sc, id, { x: 60, y: 90, w: Math.min(b.w, 300), h: Math.min(b.h, 150) })), id)!
      expect(Math.abs(at.x - 60), id).toBeLessThan(6); expect(Math.abs(at.y - 90), id).toBeLessThan(6)
    }
    expect(placeElement(d, sc, 'title', { x: 5000, y: -50, w: 80, h: 20 }).titleLayout).toEqual({ x: 0.8333, y: 0 })
    const lab = put(d, moveLabel(chart({ dataLabels: true }), sc, 0, 1, 48, -28.8))
    expect(lab.series[0].points![0].label!.offset).toEqual({ x: 0.1, y: -0.1 })
  })

  it('reset takes all formatting off but keeps what the chart shows', () => {
    let d = chart({ dataLabels: true, area: { fill: { color: '#000000' } } })
    d = put(d, setFill(d, 'series:0', { color: '#123456' })); d = put(d, setLine(d, 'axis:cat', { color: '#123456' })); d = put(d, setText(d, 'title', { size: 30 }))
    expect(put(d, resetElement(d, 'area'))).toEqual(put(chart({ dataLabels: true }), {}))
    expect(lineOf(put(d, resetElement(d, 'axis:cat')), 'axis:cat')).toEqual({})
  })
})

describe('looks', () => {
  it('every layout and style of every type draws and can be undone by style 1', () => {
    for (const v of VARIANTS) {
      const d = put(chart(), variantPatch(v, chart()))
      for (const l of chartLayouts(d)) expect(scene(put(d, applyLayout(d, l.id))).shapes.length, `${v.id} ${l.label}`).toBeGreaterThan(3)
      for (const st of CHART_STYLES) { const n = put(d, applyStyle(d, st.id)); expect(styleOf(n)).toBe(st.id); expect(scene(n).shapes.length).toBeGreaterThan(3) }
    }
    const d = chart()
    expect(put(put(d, applyStyle(d, 'style6')), applyStyle(put(d, applyStyle(d, 'style6')), 'style1'))).toEqual(put(d, {}))
  })

  it('a template brings the look and leaves the data', () => {
    const src = chart({ type: 'line', title: 'Secret title', area: { fill: { color: 'accent2' } }, axes: { val: { min: 5, log: 10 } }, legend: 'right' })
    src.series[0] = { ...src.series[0], color: '#111111', smooth: true, points: [{ index: 1, explosion: 5 }] }
    const t = templateOf(src, 'Mine', 't1')
    expect(JSON.stringify(t)).not.toMatch(/Secret|Sheet1|explosion/)
    const to = chart({ title: 'Mine' }), n = put(to, applyTemplate(to, t))
    expect(n).toMatchObject({ type: 'line', title: 'Mine', legend: 'right', axes: { val: { log: 10 } }, area: { fill: { color: 'accent2' } } })
    expect(n.axes!.val!.min).toBeUndefined()
    expect(n.series[0]).toEqual({ ...to.series[0], color: '#111111', smooth: true })
    expect(n.anchor).toEqual(to.anchor)
  })

  it('offers only what a type can show', () => {
    expect(abilities(chart({ type: 'pie' }))).toMatchObject({ axes: [], trendlines: false, errorBars: false, dataTable: false })
    expect(abilities(chart({ stacked: 'stacked' })).trendlines).toBe(false)
    expect(abilities(chart({ type: 'line' }))).toMatchObject({ trendlines: true, dropLines: true, upDownBars: true })
  })
})

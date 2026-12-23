import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import type { ChartDef, ChartType } from '../model/types'
import { condense } from './condense'
import { resolveChartData } from './data'
import { buildScene } from './scene'
import type { Shape } from './shapes'

const N = 12_000
const wb = new Workbook(), s = wb.sheets[0]
wb.transact('seed', () => { for (let i = 0; i < N; i++) { wb.setCell(s.id, i, 0, { value: i }); wb.setCell(s.id, i, 1, { value: 5 + (i * 7919) % 97 }) } })
const types: ChartType[] = ['column', 'bar', 'line', 'area', 'scatter', 'bubble', 'pie', 'doughnut', 'radar', 'histogram', 'pareto', 'boxWhisker', 'waterfall', 'treemap', 'sunburst', 'funnel']

describe('charts of thousands of points', () => {
  it.each(types)('a %s chart stays small and knows its points', (type) => {
    const A = `Sheet1!$A$1:$A$${N}`, B = `Sheet1!$B$1:$B$${N}`
    const def: ChartDef = { id: 'c', type, anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } }, series: [{ values: B, ...(type === 'scatter' || type === 'bubble' ? { xValues: A, ...(type === 'bubble' ? { sizes: B } : {}) } : { categories: A }) }] }
    const scene = buildScene(def, resolveChartData(wb, s.id, def), 640, 360)
    expect(scene.shapes.length).toBeLessThan(1000)
    if (!['histogram', 'treemap', 'pareto'].includes(type)) expect(scene.marks.reduce((n, m) => n + m.index.length, 0)).toBeGreaterThanOrEqual(N)
  })
})

describe('fewer shapes for the same picture', () => {
  const rect = (i: number, fill: string, el = 'series:0'): Shape => ({ t: 'rect', x: i, y: 0, w: 1, h: 2, fill, el })
  it('leaves small charts alone', () => {
    const few = [rect(1, '#111111'), rect(2, '#111111')]
    expect(condense(few)).toBe(few)
  })
  it('joins what looks the same inside an element, and keeps elements and texts in order', () => {
    const text: Shape = { t: 'text', x: 0, y: 0, text: 'a', size: 9, fill: 'text', anchor: 'start', baseline: 'top' }
    const many = [...Array.from({ length: 4000 }, (_, i) => rect(i, i % 2 ? '#111111' : '#222222')), text, rect(1, '#111111', 'series:1')]
    const out = condense(many)
    expect(out.map((x) => [x.t, x.el, x.t === 'text' ? '' : x.fill])).toEqual([['path', 'series:0', '#222222'], ['path', 'series:0', '#111111'], ['text', undefined, ''], ['path', 'series:1', '#111111']])
    expect((out[1] as { d: string }).d.match(/M/g)).toHaveLength(2000)
  })
})

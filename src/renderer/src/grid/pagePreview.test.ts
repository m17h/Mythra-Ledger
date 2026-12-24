import { describe, expect, it } from 'vitest'
import { parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { paginate } from '@core/print/pagination'
import type { PrintSettings } from '@core/model/types'
import { buildAxes, type Viewport } from './layout'
import { draggedArea, lineAt, linePx, outside, previewCursor, previewHit, type PagePreview } from './pagePreview'

const wb = new Workbook(), sheet = wb.sheets[0]
const viewport = (o: Partial<Viewport> = {}, frozen = { rows: 0, cols: 0 }): Viewport => ({ geom: { ...buildAxes(sheet, 1, 1), zoom: 1, headerW: 36, headerH: 20, frozenRows: frozen.rows, frozenCols: frozen.cols }, width: 1500, height: 1500, scrollX: 0, scrollY: 0, ...o })
const preview = (print: PrintSettings): PagePreview => ({ layout: paginate(sheet, { paperSize: '1', ...print }), manualRows: new Set(print.rowBreaks), manualCols: new Set(print.colBreaks) })
const x = (col: number) => 36 + col * 64, y = (row: number) => 20 + row * 20

describe('Page Break Preview on the grid', () => {
  const p = preview({ printArea: parseRange('B3:P60')!, rowBreaks: [20] })
  it('finds breaks and the edges of the print area under the pointer', () => {
    const vp = viewport()
    expect(previewHit(vp, p, x(5), y(20) + 2)).toEqual({ kind: 'break', axis: 'row', area: 0, from: 20 })
    expect(previewHit(vp, p, x(11) - 3, y(30))).toEqual({ kind: 'break', axis: 'col', area: 0, from: 11 })
    expect(previewHit(vp, p, x(5) + 30, y(3) - 1 + 9)).toBeNull()
    expect(previewHit(vp, p, x(1), y(30))).toEqual({ kind: 'edge', area: 0, sides: { left: true } })
    expect(previewHit(vp, p, x(16), y(60))).toEqual({ kind: 'edge', area: 0, sides: { right: true, bottom: true } })
    expect(previewCursor(previewHit(vp, p, x(16), y(60))!)).toBe('nwse-resize')
    // Outside the area a break is not there, and headings are not the sheet.
    expect(previewHit(vp, p, x(17), y(20))).toBeNull()
    expect(previewHit(vp, p, 10, y(20))).toBeNull()
  })
  it('nothing of a line that is scrolled under a frozen pane', () => {
    const vp = viewport({ scrollY: 300 }, { rows: 3, cols: 0 })
    // Row 21 (index 20) stands at 20 + 60 + (400 - 60) - 300 = 120.
    expect(previewHit(vp, p, x(5), 120)).toMatchObject({ kind: 'break', from: 20 })
    expect(linePx(vp, 'row', 20)).toBe(120)
    expect(lineAt(vp, 'row', 121)).toBe(20)
    expect(lineAt(vp, 'row', 45)).toBe(1)
  })
  it('an edge snaps to the nearest line and leaves at least one cell', () => {
    const vp = viewport(), a = parseRange('B3:P60')!
    expect(draggedArea(vp, a, { right: true, bottom: true }, x(8) + 10, y(40) + 15)).toEqual(parseRange('B3:H41'))
    expect(draggedArea(vp, a, { left: true }, x(40), 0)).toEqual(parseRange('P3:P60'))
    expect(draggedArea(vp, a, { bottom: true }, 0, 0)).toEqual(parseRange('B3:P3'))
  })
  it('the grey is what no area covers, also when they overlap', () => {
    const left = outside({ x: 0, y: 0, w: 10, h: 10 }, [{ x: 0, y: 0, w: 5, h: 5 }, { x: 3, y: 3, w: 5, h: 5 }])
    expect(left.reduce((n, r) => n + r.w * r.h, 0)).toBe(100 - 25 - 25 + 4)
    expect(outside({ x: 0, y: 0, w: 10, h: 10 }, [{ x: -5, y: -5, w: 50, h: 50 }])).toEqual([])
  })
})

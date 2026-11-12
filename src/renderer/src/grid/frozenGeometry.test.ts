import { afterEach, expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import { buildAxes, panes, paneRangeRect, visibleRangeBounds, onRangeBorder, type Viewport } from './layout'
import { drawOverlay, fillHandleRect } from './overlay'
import { LIGHT_THEME } from './render'
afterEach(() => vi.unstubAllGlobals())
it.each([1, 0.85])('projects frozen-spanning outlines without negative sizes at zoom %s and fractional DPR', zoom => {
  vi.stubGlobal('devicePixelRatio', 1.25)
  const sheet = new Workbook().sheets[0]
  sheet.hiddenRows.add(1); sheet.hiddenCols.add(1)
  const axes = buildAxes(sheet, zoom, 1)
  const vp: Viewport = { geom: { ...axes, zoom, headerW: 36, headerH: 20, frozenRows: 2, frozenCols: 2 }, width: 900, height: 600, scrollX: 300, scrollY: 200 }
  const range = parseRange('A1:D4')!, selection = { active: range.start, ranges: [range] }
  for (const pane of panes(vp)) {
    const r = paneRangeRect(vp, range, pane)
    expect(r.w).toBeGreaterThan(0); expect(r.h).toBeGreaterThan(0)
  }
  expect(visibleRangeBounds(vp, range)).toMatchObject({ x: 36, y: 20, w: Math.round(64 * zoom), h: Math.round(20 * zoom) })
  expect(fillHandleRect(vp, selection)).toBeNull()
  expect(onRangeBorder(vp, range, 36, 25)).toBe(true)
  const rectangles: number[][] = []
  const ctx = new Proxy({}, { get: (_target, key) => (...args: number[]) => { if (key === 'strokeRect') rectangles.push(args) }, set: () => true }) as CanvasRenderingContext2D
  drawOverlay(ctx, { vp, theme: LIGHT_THEME, selection, showSelection: true, showFillHandle: true, ants: { range, phase: 0 }, refs: [{ range, color: '#f00' }], fillPreview: range, movePreview: null, spill: range, editing: false, activeRange: parseRange('A1')! })
  expect(rectangles.length).toBeGreaterThan(0)
  for (const [, , w, h] of rectangles) { expect(w).toBeGreaterThan(0); expect(h).toBeGreaterThan(0) }
})

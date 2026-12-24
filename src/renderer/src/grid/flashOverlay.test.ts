import { afterEach, describe, expect, it, vi } from 'vitest'
import { MAX_COLS } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { claudeFlash, pruneFlash } from '../state/flash'
import { drawFlash } from './flashOverlay'
import { buildAxes, panes, type Viewport } from './layout'
import { sameViewport } from './controller'
import { Axis } from '@core/model/axis'

const wb = new Workbook(), sheet = wb.sheets[0]
const axes = buildAxes(sheet, 1, 0)
const vp: Viewport = { width: 300, height: 200, scrollX: 0, scrollY: 0, geom: { ...axes, zoom: 1, headerW: 40, headerH: 20, frozenRows: 1, frozenCols: 1 } }
afterEach(() => { claudeFlash.clear(); vi.restoreAllMocks() })

describe('independent flash canvas and geometry', () => {
  it('never iterates changed keys, including frozen panes and a huge offscreen change', () => {
    const keys = new Set([0, 2 * MAX_COLS + 2, 999999 * MAX_COLS])
    keys[Symbol.iterator] = () => { throw Error('enumerated changed cells') }
    const has = vi.spyOn(keys, 'has')
    claudeFlash.set(sheet.id, [{ keys, time: 10 }])
    const fillRect = vi.fn(), clearRect = vi.fn()
    const ctx = new Proxy({ fillRect, clearRect }, { get: (t, p) => p in t ? t[p as keyof typeof t] : () => {}, set: () => true }) as unknown as CanvasRenderingContext2D
    expect(drawFlash(ctx, vp, sheet.id, '#ff0000', 100)).toBe(true)
    expect(fillRect).toHaveBeenCalledTimes(2)
    expect(clearRect).toHaveBeenCalledTimes(1)
    expect(has.mock.calls.length).toBeLessThan(100)
    expect(drawFlash(ctx, vp, sheet.id, '#ff0000', 2300)).toBe(false)
    expect(pruneFlash(2300)).toBe(false)
  })

  it('notifies only for actual geometry differences, not fresh viewport/axis wrappers', () => {
    expect(sameViewport(vp, { ...vp, geom: { ...vp.geom } })).toBe(true)
    expect(sameViewport(vp, { ...vp, geom: { ...vp.geom, rows: new Axis(axes.rows.count, axes.rows.defaultSize, []) } })).toBe(true)
    expect(sameViewport(vp, { ...vp, scrollY: 20 })).toBe(false)
    expect(sameViewport(vp, { ...vp, geom: { ...vp.geom, frozenRows: 2 } })).toBe(false)
    expect(sameViewport(vp, { ...vp, geom: { ...vp.geom, rows: new Axis(axes.rows.count, 20, [[0, 40]]) } })).toBe(false)
  })

  it('clips very large frozen regions to the viewport and skips hidden runs', () => {
    const huge = { ...vp, geom: { ...vp.geom, frozenRows: 200000, frozenCols: 10000 } }
    const list = panes(huge)
    expect(list).toHaveLength(1)
    expect(list[0].rows.last).toBeLessThan(12)
    expect(list[0].cols.last).toBeLessThan(6)
    const axis = new Axis(10002, 20, Array.from({ length: 10000 }, (_, i) => [i, 0] as [number, number]))
    expect(axis.nextVisible(0)).toBe(10000)
    expect(axis.nextVisible(10002)).toBe(10002)
    expect(axis.indexAt(0)).toBe(10000)
  })
})

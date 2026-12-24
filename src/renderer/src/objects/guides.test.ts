import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { addImage, addShape } from '@core/commands/objects'
import { boundsOf, placeAll, sheetAxes } from '@core/shapes/place'
import { dragged, type Grip } from './drag'
import { guidesAt, snapTo } from './guides'

/** 4 × 2 pixels. */
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEUlEQVR42mNk+M9QzwAEYAIAFgcCAfUIcQwAAAAASUVORK5CYII='
const box = (x: number, y: number, w = 50, h = 20) => ({ x, y, w, h }), all = { x: 'all', y: 'all' } as const

describe('smart guides', () => {
  it('bring edges and centres together within reach', () => {
    expect(snapTo(box(103, 60), [box(100, 0)], all, 5)).toEqual({ dx: -3, dy: 0 })
    expect(snapTo(box(109, 60), [box(100, 0)], all, 5)).toEqual({ dx: 0, dy: 0 })
    expect(snapTo(box(78, 60, 100), [box(100, 0)], all, 5).dx).toBe(-3) // centre to centre
    expect(snapTo(box(152, 60), [box(100, 0)], all, 5).dx).toBe(-2) // left edge to right edge
  })
  it('show a line along everything that lines up', () => {
    const g = guidesAt(box(100, 60), [box(100, 0), box(100, 200), box(300, 300)], all)
    expect(g).toContainEqual({ x1: 100, x2: 100, y1: 0, y2: 220 })
    expect(g.filter((x) => x.gap)).toEqual([]) // 40 above, 120 below
  })
  it('make gaps equal, between two and beside two', () => {
    expect(snapTo(box(98, 0), [box(0, 3), box(200, 3)], { x: 'all', y: null }, 5).dx).toBe(2)
    expect(snapTo(box(163, 1), [box(0, 0), box(80, 0)], { x: 'all', y: null }, 5).dx).toBe(-3)
    const g = guidesAt(box(160, 1), [box(0, 0), box(80, 0)], { x: 'all', y: null }).filter((x) => x.gap)
    expect(g.map((x) => [x.x1, x.x2]).sort((a, b) => a[0] - b[0])).toEqual([[50, 80], [130, 160]])
  })
})

describe('dragging with guides', () => {
  const setup = () => {
    const wb = new Workbook(), s = wb.sheets[0]
    const add = (id: string, x: number, y: number, w = 80, h = 40, rot?: number) => addShape(wb, s.id, { id, kind: 'shape', geom: { preset: 'rect' }, ...(rot ? { rot } : {}) }, { x, y, w, h })
    const drag = (grip: Grip, id: string, dx: number, dy: number, keys = {}, zoom = 1) => {
      const axes = sheetAxes(s), items = new Map(placeAll(s.props, axes).map((p) => [p.ref.obj.id, p]))
      return dragged({ grip, lead: id, ids: [id], from: { x: 0, y: 0 }, items }, { x: dx, y: dy }, { shift: false, alt: false, mod: false, ...keys }, axes, zoom)
    }
    return { add, drag, wb, id: s.id }
  }
  it('moves to a line, not with Alt, and sooner lets go when zoomed in', () => {
    const { add, drag } = setup()
    add('a', 100, 20); add('b', 300, 200)
    const r = drag('move', 'b', -197, 0)
    expect(r.changes[0].place).toMatchObject({ x: 100, y: 200 })
    expect(r.guides!.length).toBeGreaterThan(0)
    expect(drag('move', 'b', -197, 0, {}, 2).changes[0].place!.x).toBe(103)
    expect(drag('move', 'b', -197, 0, { alt: true }).guides).toBeUndefined()
    // Held to one direction, the other one stays.
    expect(drag('move', 'b', 0, -178, { shift: true }).changes[0].place).toMatchObject({ x: 300, y: 20 })
  })
  it('does not line up with a picture that was placed in a cell, but again when it is above the cells', () => {
    const { add, drag, wb, id } = setup()
    const image = addImage(wb, id, { src: PNG, anchor: { from: { row: 1, col: 1 }, to: { row: 3, col: 2 } } }), edge = sheetAxes(wb.sheets[0]).cols.offset(1)
    add('b', edge + 3, 200)
    const left = () => drag('move', 'b', 0, 0).changes[0].place!.x
    expect(left()).toBe(edge)
    cmd.placeObjectsInCells(wb, id, [image])
    expect([left(), drag('move', 'b', 0, 0).guides]).toEqual([edge + 3, undefined])
    const [above] = cmd.placeOverCells(wb, id, [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }])
    const x = boundsOf(placeAll(wb.sheets[0].props, sheetAxes(wb.sheets[0])).find((p) => p.ref.obj.id === above)!.place).x
    expect(drag('move', 'b', x - edge, 0).changes[0].place!.x).toBeCloseTo(x)
  })
  it('sizes to a line with the pulled side only, keeping proportions when asked to', () => {
    const { add, drag } = setup()
    add('a', 100, 20, 80, 40); add('b', 20, 100, 80, 40)
    expect(drag('e', 'b', 77, 0).changes[0].place).toMatchObject({ x: 20, w: 160, h: 40 })
    const r = drag('se', 'b', 77, 38, { shift: true }).changes[0].place!
    expect([r.w, r.h]).toEqual([160, 80])
    expect(drag('w', 'b', 0, 0).changes[0].place).toMatchObject({ x: 20, w: 80 })
  })
})

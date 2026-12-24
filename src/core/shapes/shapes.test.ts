import { describe, expect, it } from 'vitest'
import { Sheet } from '../model/sheet'
import { OFFICE_THEME } from '../model/theme'
import { connectorStyle, route, siteAt } from './connect'
import { drawnBox, resizeLike, resizePlace, straightened } from './edit'
import { dragHandle, freeform, isPreset, outline, pathData, presetNames } from './geometry'
import { anchorFor, boundsOf, boxInGroup, boxOf, placeAll, placeInGroup, pointAt, pointIn, quarter, sheetAxes, shiftAnchor, type Place } from './place'
import { shapeHtml, textHtml } from './render'
import type { ObjectAnchor, ShapeDef } from './types'

const at = (r1: number, c1: number, r2: number, c2: number, d: { dx?: number; dy?: number } = {}): ObjectAnchor => ({ from: { row: r1, col: c1, dx: 0, dy: 0, ...d }, to: { row: r2, col: c2, dx: 0, dy: 0 } })
const place = (x: number, y: number, w: number, h: number, more: Partial<Place> = {}): Place => ({ x, y, w, h, rot: 0, flipH: false, flipV: false, ...more })

describe('geometry', () => {
  it('evaluates the preset formulas', () => {
    expect(presetNames().length).toBeGreaterThan(180)
    expect(pathData(outline({ preset: 'rect' }, 100, 50).paths[0].segs)).toBe('M0 0L100 0L100 50L0 50Z')
    // The arrow's head is half as long as the shape is high; its shaft half as thick.
    expect(pathData(outline({ preset: 'rightArrow' }, 100, 40).paths[0].segs)).toBe('M0 10L80 10L80 0L100 20L80 40L80 30L0 30Z')
    expect(pathData(outline({ preset: 'rightArrow', adj: { adj1: 100000 } }, 100, 40).paths[0].segs)).toContain('M0 0L80 0')
    const all = presetNames().flatMap((n) => outline({ preset: n }, 120, 80).paths.flatMap((p) => pathData(p.segs)))
    expect(all.filter((d) => /NaN|Infinity/.test(d))).toEqual([])
  })
  it('has connection sites with directions and handles that can be dragged', () => {
    expect(outline({ preset: 'rect' }, 100, 50).sites).toEqual([{ x: 50, y: 0, angle: 270 }, { x: 0, y: 25, angle: 180 }, { x: 50, y: 50, angle: 90 }, { x: 100, y: 25, angle: 0 }])
    expect(outline({ preset: 'ellipse' }, 100, 50).sites).toHaveLength(8)
    const adj = dragHandle({ preset: 'roundRect' }, 100, 100, 0, 30, 0)
    expect(adj.adj).toBeCloseTo(30000, -2)
  })
  it('draws freeforms and unknown presets', () => {
    expect(isPreset('nothing')).toBe(false)
    expect(pathData(outline({ path: freeform([[0, 0], [1, 0], [0.5, 1]], true) }, 200, 100).paths[0].segs)).toBe('M0 0L200 0L100 100Z')
  })
})

describe('places', () => {
  const sheet = new Sheet('s', 'S'), axes = sheetAxes(sheet), cw = sheet.props.defaultColWidth, rh = sheet.props.defaultRowHeight
  const shape = (o: Partial<ShapeDef>): ShapeDef => ({ id: 'a', kind: 'shape', anchor: at(1, 1, 5, 3), geom: { preset: 'rect' }, ...o })

  it('turns the anchor of a shape lying on its side', () => {
    expect(quarter(90) && quarter(45) && quarter(270) && !quarter(44) && !quarter(180)).toBe(true)
    const box = { x: 100, y: 100, w: 200, h: 40 }, s = shape({ rot: 90 })
    s.anchor = anchorFor(s, box, axes)
    const back = boxOf(s, axes)
    for (const k of ['x', 'y', 'w', 'h'] as const) expect(back[k]).toBeCloseTo(box[k], 0)
    const flat = boxOf({ ...s, rot: undefined }, axes)
    expect([flat.w, flat.h].map(Math.round)).toEqual([40, 200])
  })
  it('converts between the sheet and nested, turned and flipped groups', () => {
    for (const g of [place(50, 60, 300, 200), place(50, 60, 300, 100, { rot: 30 }), place(50, 60, 150, 200, { flipH: true, rot: 300 }), place(0, 0, 300, 200, { flipV: true })]) {
      const space = { w: 300, h: 200 }, p = place(120, 90, 60, 30, { rot: g.w === 300 && g.h === 200 ? 25 : 0, flipH: true })
      if (g.w !== 300 || g.h !== 200) p.rot = g.rot // scaled groups cannot hold every angle
      const m = boxInGroup(p, g, space), back = placeInGroup(shape(m), g, space)
      for (const k of ['x', 'y', 'w', 'h', 'rot'] as const) expect(back[k]).toBeCloseTo(p[k], 6)
      expect([back.flipH, back.flipV]).toEqual([p.flipH, p.flipV])
    }
    const q = place(10, 20, 80, 40, { rot: 33, flipV: true }), on = pointAt(q, 5, 9), inside = pointIn(q, on.x, on.y)
    expect(inside.x).toBeCloseTo(5, 9); expect(inside.y).toBeCloseTo(9, 9)
    expect(boundsOf({ x: 0, y: 0, w: 100, h: 20, rot: 90 }).w).toBeCloseTo(20)
  })
  it('lists objects back to front, members below their group', () => {
    const group = shape({ id: 'g', kind: 'group', z: 1, space: { w: 100, h: 100 }, hidden: true })
    const shapes = [shape({ id: 'top', z: 2 }), shape({ id: 'm2', group: 'g', inGroup: { x: 50, y: 50, w: 50, h: 50 }, z: 1 }), group, shape({ id: 'm1', group: 'g', inGroup: { x: 0, y: 0, w: 50, h: 50 }, z: 0 }), shape({ id: 'low', z: 0 })]
    const all = placeAll({ charts: [], images: [], shapes }, axes)
    expect(all.map((p) => p.ref.obj.id)).toEqual(['low', 'g', 'm1', 'm2', 'top'])
    expect(all[2]).toMatchObject({ groups: ['g'], hidden: true, place: { x: cw, y: rh, w: cw, h: 2 * rh } })
  })
  it('follows inserted and deleted lines by its type, as Excel does', () => {
    const a = at(5, 1, 10, 3, { dy: 4 })
    expect(shiftAnchor(a, 'row', 5, 2, true)).toMatchObject({ from: { row: 7, dy: 4 }, to: { row: 12 } })
    expect(shiftAnchor(a, 'row', 7, 2, true)).toMatchObject({ from: { row: 5 }, to: { row: 12 } })
    expect(shiftAnchor(a, 'row', 11, 2, true)).toBe(a)
    expect(shiftAnchor(a, 'row', 4, 3, false)).toMatchObject({ from: { row: 4, dy: 0 }, to: { row: 7 } })
    expect(shiftAnchor(a, 'row', 5, 5, false)).toBeNull()
    const move = { ...a, ext: { w: 100, h: 90 } }
    expect(shiftAnchor(move, 'row', 7, 2, true)).toBe(move)
    expect(shiftAnchor(move, 'row', 0, 2, true)).toMatchObject({ from: { row: 7 }, to: { row: 12 }, ext: { w: 100, h: 90 } })
    expect(shiftAnchor(move, 'row', 5, 5, false)).toMatchObject({ from: { row: 5, dy: 0 }, ext: { w: 100, h: 90 } })
    const free = { ...move, at: { x: 1, y: 2 } }
    expect(shiftAnchor(free, 'row', 0, 5, false)).toBe(free)
  })
})

describe('connectors', () => {
  const box = (x: number, y: number) => ({ o: { id: 'b', kind: 'shape', anchor: at(0, 0, 1, 1), geom: { preset: 'rect' } } as ShapeDef, p: place(x, y, 80, 53) })
  // What Excel made of these (scripts/excel/make-shapes.ps1, sheet Routes): offset of the second box, sites, preset, corners from the middle of the first.
  const EXCEL: [number, number, number, number, string, string][] = [
    [200, 120, 1, 1, 'bentConnector3', '0,-27 0,-51 200,-51 200,94'], [200, 120, 1, 3, 'bentConnector5', '0,-27 0,-51 100,-51 100,171 200,171 200,147'],
    [200, 120, 2, 4, 'bentConnector5', '-40,0 -64,0 -64,60 264,60 264,120 240,120'], [200, 120, 3, 2, 'bentConnector2', '0,27 0,120 160,120'],
    [200, 120, 4, 2, 'bentConnector3', '40,0 100,0 100,120 160,120'], [-200, 120, 1, 2, 'bentConnector4', '0,-27 0,-51 -264,-51 -264,120 -240,120'],
    [-200, 120, 4, 1, 'bentConnector4', '40,0 64,0 64,60 -200,60 -200,94'], [200, -120, 3, 2, 'bentConnector4', '0,27 0,51 100,51 100,-120 160,-120'],
    [200, -120, 4, 4, 'bentConnector3', '40,0 264,0 264,-120 240,-120'], [-200, -120, 2, 1, 'bentConnector4', '-40,0 -100,0 -100,-171 -200,-171 -200,-147']
  ]
  it('takes the way Excel takes', () => {
    for (const [dx, dy, i, j, preset, corners] of EXCEL) {
      const a = box(500, 500), b = box(500 + dx, 500 + dy)
      const r = route(siteAt(a.o, a.p, i - 1)!, siteAt(b.o, b.p, j - 1)!, { preset: 'bentConnector3' })
      expect(r.geom.preset).toBe(preset)
      const drawn = outline(r.geom, r.place.w, r.place.h).paths[0].segs.map((s) => pointAt(r.place, (s as { x: number }).x, (s as { y: number }).y)).map((q) => [q.x - 540, q.y - 526.5])
      corners.split(' ').map((c) => c.split(',').map(Number)).forEach(([x, y], k) => { expect(Math.abs(drawn[k][0] - x)).toBeLessThan(1.5); expect(Math.abs(drawn[k][1] - y)).toBeLessThan(1.5) })
      const curve = route(siteAt(a.o, a.p, i - 1)!, siteAt(b.o, b.p, j - 1)!, { preset: 'curvedConnector3' })
      expect(curve).toEqual({ place: r.place, geom: { ...r.geom, preset: preset.replace('bent', 'curved') } })
    }
  })
  it('keeps a middle part that was moved, and connects straight and flat lines', () => {
    const a = box(0, 0), b = box(300, 200)
    expect(route(siteAt(a.o, a.p, 3)!, siteAt(b.o, b.p, 1)!, { preset: 'bentConnector3', adj: { adj1: 20000 } }).geom.adj).toEqual({ adj1: 20000 })
    expect(route({ x: 10, y: 50 }, { x: 0, y: 20 }, { preset: 'straightConnector1' })).toEqual({ place: place(0, 20, 10, 30, { flipH: true, flipV: true }), geom: { preset: 'straightConnector1' } })
    const level = route(siteAt(a.o, a.p, 3)!, siteAt(b.o, { ...b.p, y: 0 }, 1)!, { preset: 'bentConnector3' })
    expect(level.place.h).toBeLessThan(2)
    expect(connectorStyle({ preset: 'curvedConnector4' })).toBe('curved')
  })
  it('turns sites with their shape', () => {
    const { o, p } = box(0, 0)
    const s = siteAt(o, { ...p, rot: 90 }, 0)!
    expect([Math.round(s.x), Math.round(s.y)]).toEqual([67, 27])
    expect(((s.angle! % 360) + 360) % 360).toBe(0)
  })
})

describe('drawing', () => {
  const ctx = { theme: OFFICE_THEME, font: 'Aptos' }
  const s: ShapeDef = { id: 'a', kind: 'shape', anchor: at(0, 0, 1, 1), geom: { preset: 'rect' }, fill: { color: 'accent1', transparency: 0.25 }, line: { color: '#FF0000', width: 2, dash: 'dash' }, text: { paras: [{ runs: [{ text: '<b>&', bold: true }], align: 'center' }] } }
  it('is SVG with escaped text over it', () => {
    const html = shapeHtml(s, 100, 50, ctx)
    expect(html).toContain('stroke="#FF0000"')
    expect(html).toContain('&lt;b&gt;&amp;')
    expect(html).not.toContain('<b>&')
    expect(html).toContain('stroke-dasharray')
  })
  it('lets dark ink follow a dark sheet, only on screen and only without a fill', () => {
    const open: ShapeDef = { ...s, fill: undefined, line: { color: 'tx1' }, text: { paras: [{ runs: [{ text: 'a' }, { text: 'b', color: '#FF0000' }] }] } }, screen = { ...ctx, onSheet: true }
    const html = shapeHtml(open, 100, 50, screen)
    expect(html).toContain('stroke="var(--shape-ink,#000000)"')
    expect(html).toContain('color:var(--shape-ink,#000000)')
    expect(html).toContain('color:#FF0000')
    expect(shapeHtml(open, 100, 50, ctx)).not.toContain('--shape-ink')
    expect(shapeHtml({ ...open, fill: { color: '#FFFFFF' } }, 100, 50, screen)).not.toContain('--shape-ink')
  })
  it('shows the text of a linked cell and nothing for an empty shape', () => {
    expect(textHtml({ ...s, textLink: 'S!$A$1' }, 100, 50, { ...ctx, linked: () => '42' })).toContain('42')
    expect(textHtml({ ...s, text: undefined }, 100, 50, ctx)).toBe('')
  })
})

describe('handles', () => {
  const near = (a: Place, b: Partial<Place>) => { for (const [k, v] of Object.entries(b)) if (typeof v === 'number') expect(a[k as 'x']).toBeCloseTo(v, 6); else expect(a[k as 'flipH']).toBe(v) }
  it('keep the other side where it is, also when turned, and mirror when pulled over it', () => {
    near(resizePlace(place(10, 10, 100, 50), 'se', 20, 10), { x: 10, y: 10, w: 120, h: 60 })
    near(resizePlace(place(10, 10, 100, 50), 'nw', 20, 10), { x: 30, y: 20, w: 80, h: 40 })
    near(resizePlace(place(10, 10, 100, 50), 'e', -150, 7), { x: -40, y: 10, w: 50, h: 50, flipH: true })
    near(resizePlace(place(10, 10, 100, 50), 'se', 100, 0, { keep: true }), { w: 200, h: 100 })
    near(resizePlace(place(10, 10, 100, 50), 'e', 10, 0, { center: true }), { x: 0, w: 120 })
    const p = place(0, 0, 100, 40, { rot: 90 }), q = resizePlace(p, 'e', 0, 30) // its right side points down
    near(q, { w: 130, h: 40 })
    const a = pointAt(p, 0, 20), b = pointAt(q, 0, 20)
    expect(a.x).toBeCloseTo(b.x); expect(a.y).toBeCloseTo(b.y)
  })
  it('size others by the same share, and draw boxes and straight lines', () => {
    const a = place(0, 0, 100, 100), to = resizePlace(a, 'se', 50, -50)
    near(resizeLike(place(200, 200, 40, 20), 'se', a, to), { x: 200, y: 200, w: 60, h: 10 })
    near(drawnBox(50, 50, 20, 90), { x: 20, y: 50, w: 30, h: 40, flipH: true, flipV: false })
    near(drawnBox(50, 50, 60, 90, { square: true }), { w: 40, h: 40 })
    expect(straightened(0, 0, 100, 8).y).toBeCloseTo(0)
  })
})

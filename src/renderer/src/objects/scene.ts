/** Places of the objects of the active sheet for the window: at its zoom, in its panes, under the pointer. */
import { boundsOf, placeAll, sheetAxes, type Axes, type Placed } from '@core/shapes/place'
import type { Box } from '@core/shapes/types'
import type { Sheet } from '@core/model/sheet'
import type { SheetProps } from '@core/model/types'
import type { PageAxis } from '@core/print/pageGrid'
import { frozenSize, type SheetGeometry, type Viewport } from '../grid/layout'

type Drawn = Pick<SheetProps, 'charts' | 'images' | 'shapes'>
export interface Scene { items: Placed[]; byId: ReadonlyMap<string, Placed> }

interface Kept { charts: unknown; images: unknown; shapes: unknown; geom: SheetGeometry; scene: Scene }
let kept: Kept | null = null
/** All objects at the zoom of the window, back to front. */
export function sceneOf(p: Drawn, geom: SheetGeometry): Scene {
  const k = kept
  if (k && k.charts === p.charts && k.images === p.images && k.shapes === p.shapes && k.geom.zoom === geom.zoom && k.geom.rows.equals(geom.rows) && k.geom.cols.equals(geom.cols)) return k.scene
  const scene = makeScene(p, geom)
  kept = { charts: p.charts, images: p.images, shapes: p.shapes, geom, scene }
  return scene
}
export function makeScene(p: Drawn, geom: SheetGeometry): Scene {
  const items = placeAll(p, geom, geom.zoom)
  return { items, byId: new Map(items.map((i) => [i.ref.obj.id, i])) }
}

let axes: { sheet: Sheet; geom: SheetGeometry; axes: Axes } | null = null
/** Axes of the sheet at zoom 1, where commands measure. */
export function axesAt1(sheet: Sheet, geom: SheetGeometry): Axes {
  if (axes?.sheet !== sheet || axes.geom.zoom !== geom.zoom || !axes.geom.rows.equals(geom.rows) || !axes.geom.cols.equals(geom.cols)) axes = { sheet, geom, axes: sheetAxes(sheet) }
  return axes.axes
}

/** A point of the grid's box (px) as a place on the sheet at zoom 1. */
export function toSheet(vp: Viewport, at1: Axes, x: number, y: number): { x: number; y: number } {
  const g = vp.geom, f = frozenSize(g)
  if (g.pages) {
    // On the nearest page; its margins belong to its first and last lines.
    const on = (pos: number, pages: PageAxis, own: Axes['cols']) => { const i = pages.lineAt(pos), k = pages.pageOf(i), d = (pos - pages.at(i)) / g.zoom; return own.offset(i) + (i === pages.starts[k] && i > 0 ? Math.max(0, d) : i === 0 ? d : Math.min(d, own.size(i))) }
    return { x: on(x - g.headerW + vp.scrollX, g.pages.cols, at1.cols), y: on(y - g.headerH + vp.scrollY, g.pages.rows, at1.rows) }
  }
  const one = (pos: number, header: number, frozen: number, count: number, scroll: number, axis: SheetGeometry['cols'], own: Axes['cols']) => {
    const l = pos - header, px = l < frozen ? l : l - frozen + axis.offset(count) + scroll, i = axis.indexAt(Math.max(0, px))
    return px < 0 ? px / g.zoom : own.offset(i) + Math.min((px - axis.offset(i)) / g.zoom, own.size(i))
  }
  return { x: one(x, g.headerW, f.w, g.frozenCols, vp.scrollX, g.cols, at1.cols), y: one(y, g.headerH, f.h, g.frozenRows, vp.scrollY, g.rows, at1.rows) }
}
/** The nearest edge between cells. */
export function snapped(axis: Axes['cols'], px: number): number {
  const i = axis.indexAt(Math.max(0, px)), a = axis.offset(i), b = a + axis.size(i)
  return px - a < b - px ? a : b
}

/** Room a shape may take beside its box: lines, arrowheads, shadows, text that hangs out. */
const AROUND = 60
const below = (p: Placed) => ('reflection' in p.ref.obj && p.ref.obj.reflection ? p.place.h : 0)
export const touches = (p: Placed, view: Box): boolean => { const b = boundsOf(p.place), more = below(p); return b.x - AROUND < view.x + view.w && b.x + b.w + AROUND > view.x && b.y - AROUND < view.y + view.h && b.y + b.h + more + AROUND > view.y }

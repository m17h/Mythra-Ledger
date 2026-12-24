/** Every reference inside a drawing object, in one place: structural edits, renames and copies use it. */
import { parseSheetRange, quoteSheetName } from '../model/address'
import type { ChartDef, ImageDef, SheetProps } from '../model/types'
import { mapChartRefs } from '../charts/refs'
import type { DrawingObject } from './place'
import type { ShapeDef } from './types'

type Fn = (ref: string) => string

export function mapShapeRefs(s: ShapeDef, fn: Fn): ShapeDef {
  let out = s
  if (s.textLink) { const f = fn(s.textLink); if (f !== s.textLink) out = { ...out, textLink: f } }
  const c = s.control
  if (c?.cell || c?.range) {
    const cell = c.cell && fn(c.cell), range = c.range && fn(c.range)
    if (cell !== c.cell || range !== c.range) out = { ...out, control: { ...c, ...(cell ? { cell } : {}), ...(range ? { range } : {}) } }
  }
  return out
}
export function mapImageRefs(im: ImageDef, fn: Fn): ImageDef {
  const f = im.source && fn(im.source)
  return f === im.source ? im : { ...im, source: f }
}
export const mapObjectRefs = (o: DrawingObject, fn: Fn): DrawingObject => ('series' in o ? mapChartRefs(o as ChartDef, fn) : 'src' in o ? mapImageRefs(o as ImageDef, fn) : mapShapeRefs(o as ShapeDef, fn))

/** The objects of a sheet that `fn` changes, as the props to set; empty when there are none. */
export function mapSheetRefs(p: SheetProps, fn: Fn): Partial<Pick<SheetProps, 'charts' | 'images' | 'shapes'>> {
  const out: Partial<Pick<SheetProps, 'charts' | 'images' | 'shapes'>> = {}
  const charts = p.charts.map((c) => mapChartRefs(c, fn)), images = p.images.map((i) => mapImageRefs(i, fn)), shapes = p.shapes?.map((s) => mapShapeRefs(s, fn))
  if (charts.some((c, i) => c !== p.charts[i])) out.charts = charts
  if (images.some((c, i) => c !== p.images[i])) out.images = images
  if (shapes?.some((c, i) => c !== p.shapes![i])) out.shapes = shapes
  return out
}

/** References without a sheet mean the sheet the object is on: they get its name before it leaves. */
export function qualifyRef(ref: string, sheet: string): string {
  const f = ref.replace(/^=/, ''), p = parseSheetRange(f)
  return p && !p.sheet ? `${quoteSheetName(sheet)}!${f}` : ref
}

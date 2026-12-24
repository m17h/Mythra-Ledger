import type { ChartDef, ImageDef, SheetProps } from '../../model/types'

const PICTURE = new Set(['id', 'src', 'anchor', 'z'])
const drawn = (o: ChartDef | ImageDef) => !!(o.anchor.ext || o.name || o.hidden || o.link || o.macro || o.group || o.locked === false || o.noPrint)

/**
 * Whether the drawing of a sheet is just charts and pictures lying on the cells. Everything else
 * (shapes, groups, turned or cropped pictures, objects that keep their size) is written by the
 * preservation layer, preserve/save.ts, also when the workbook never was a file.
 */
export const plainDrawing = (p: SheetProps): boolean =>
  !p.shapes?.length && !p.charts.some(drawn) && p.images.every((im) => !drawn(im) && Object.entries(im).every(([k, v]) => v === undefined || PICTURE.has(k)))

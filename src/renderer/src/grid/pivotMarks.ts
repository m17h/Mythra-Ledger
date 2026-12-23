/** The buttons a PivotTable shows in its cells: expand / collapse boxes and field drop-downs. */
import { rangesIntersect, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import { isModern, pivotAt } from '@core/pivot/getPivotData'
import { pivotButton, pivotFold } from '@core/pivot/styles'
import type { PivotAxisField, PivotDef, PivotFilterField } from '@core/pivot/types'
import type { Rect } from './layout'

export interface PivotButton {
  pivot: PivotDef
  area: 'rows' | 'cols' | 'filters'
  fields: number[]
  filtered: boolean
  descending?: boolean
}

const blank = (sheet: Sheet) => (r: number, c: number) => { const v = sheet.getValue(r, c); return v === null || v === '' }

/** The PivotTable at a cell whose buttons the grid shows. */
function reportAt(sheet: Sheet, row: number, col: number): PivotDef | null {
  if (!sheet.props.pivots?.length) return null
  const p = pivotAt({ getSheet: () => sheet }, sheet.id, row, col)
  return p && isModern(p) && p.report ? p : null
}

export function foldAt(sheet: Sheet, row: number, col: number): 'open' | 'closed' | null {
  const p = reportAt(sheet, row, col)
  return p ? pivotFold(p, row, col, blank(sheet)) : null
}

export function pivotButtonAt(sheet: Sheet, row: number, col: number): PivotButton | null {
  const p = reportAt(sheet, row, col)
  const b = p && pivotButton(p, row, col)
  if (!b) return null
  const list = b.fields.map((i) => p[b.area][i]).filter((f) => !!f)
  if (!list.length) return null
  const filtered = b.area === 'filters'
    ? !!(list[0] as PivotFilterField).selected
    : (list as PivotAxisField[]).some((f) => f.hidden?.length || f.labelFilter || f.valueFilter)
  const first = b.area === 'filters' ? undefined : (list[0] as PivotAxisField)
  const sort = first?.sortByValue?.order ?? first?.sort
  return { pivot: p, ...b, filtered, ...(sort ? { descending: sort === 'desc' } : {}) }
}

/** Does any report with buttons touch the window? (Usually not: nothing to look up per cell.) */
export const hasPivotMarks = (sheet: Sheet, window: RangeAddress): boolean =>
  !!sheet.props.pivots?.some((p) => p.output && p.report && isModern(p) && rangesIntersect(p.output, window))

/** The expand / collapse box, before the (indented) label. */
export function foldRect(cell: Rect, indent: number, zoom: number): Rect {
  const s = Math.max(7, Math.round(9 * zoom))
  const pad = Math.max(2, Math.round(3 * zoom))
  return { x: cell.x + pad + indent * Math.round(9 * zoom), y: Math.round(cell.y + cell.h - s - Math.max(4, Math.round(5 * zoom))), w: s, h: s }
}
export const foldWidth = (zoom: number): number => Math.max(7, Math.round(9 * zoom)) + Math.round(4 * zoom)

export function drawFold(ctx: CanvasRenderingContext2D, r: Rect, state: 'open' | 'closed'): void {
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(r.x, r.y, r.w, r.h)
  ctx.strokeStyle = '#8a8f94'
  ctx.lineWidth = 1
  ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1)
  ctx.fillStyle = '#3c4043'
  const mid = Math.floor(r.w / 2)
  ctx.fillRect(r.x + 2, r.y + mid, r.w - 4, 1)
  if (state === 'closed') ctx.fillRect(r.x + mid, r.y + 2, 1, r.h - 4)
}


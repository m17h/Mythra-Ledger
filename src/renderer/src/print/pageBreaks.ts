/** Pages of a sheet for the grid, cached per sheet and document version. */
import type { Sheet } from '@core/model/sheet'
import { isFitToPage, pageBreakLines, paginate } from '@core/print/pagination'
import { PageAxis, sheetPages } from '@core/print/pageGrid'
import { sheetAxes } from '@core/shapes/place'
import { buildAxes, type SheetGeometry } from '../grid/layout'
import type { PagePreview } from '../grid/pagePreview'
import { useUi } from '../state/ui'

export interface BreakLines { rows: number[]; cols: number[]; manualRows: ReadonlySet<number>; manualCols: ReadonlySet<number> }

let cache: { sheet: Sheet; key: unknown; value: PagePreview } | null = null

/** What Page Break Preview shows. */
export function pagePreviewOf(sheet: Sheet, version: number): PagePreview {
  if (cache && cache.sheet === sheet && cache.key === version) return cache.value
  const print = sheet.props.print, manual = !isFitToPage(print)
  const value = { layout: paginate(sheet, print), manualRows: new Set(manual ? print?.rowBreaks : []), manualCols: new Set(manual ? print?.colBreaks : []) }
  cache = { sheet, key: version, value }
  return value
}

/** Thin lines in Normal view, once a break was inserted there. */
export function pageBreaksFor(sheet: Sheet, version: number): BreakLines | null {
  if (!useUi.getState().showPageBreaks || sheet.props.view) return null
  const { layout, manualRows, manualCols } = pagePreviewOf(sheet, version)
  return { ...pageBreakLines(layout), manualRows, manualCols }
}

type PageGeometry = Pick<SheetGeometry, 'rows' | 'cols' | 'zoom'> & { pages: NonNullable<SheetGeometry['pages']> }
const laid = new WeakMap<Sheet, { key: string; value: PageGeometry }>()
const GAP = 16

/** Page Layout view: the sheet on pages at the zoom of the view. Kept until sizes or the page setup change. */
export function pageGeometry(sheet: Sheet, version: number, layoutVersion: number, zoom = sheet.props.zoom || 1): PageGeometry {
  const { layout } = pagePreviewOf(sheet, version), print = sheet.props.print
  const p = sheet.props, manual = !isFitToPage(print)
  const key = JSON.stringify([layoutVersion, p.defaultRowHeight, p.defaultColWidth, zoom, layout.scale, layout.paper, layout.margins, print?.headings, print?.printArea ? layout.areas : 0, layout.titleRows, layout.titleCols, manual && [print?.rowBreaks, print?.colBreaks]])
  const had = laid.get(sheet)
  if (had?.key === key) return had.value
  const axes = buildAxes(sheet, zoom * layout.scale, layoutVersion), starts = sheetPages(sheetAxes(sheet), print, layout), px = (v: number) => Math.round(v * zoom), inch = 96
  const value: PageGeometry = {
    ...axes, zoom: zoom * layout.scale,
    pages: {
      zoom,
      rows: new PageAxis(axes.rows, starts.rows, layout.titleRows, px(layout.paper.height), px(layout.margins.top * inch), px(layout.content.height), GAP),
      cols: new PageAxis(axes.cols, starts.cols, layout.titleCols, px(layout.paper.width), px(layout.margins.left * inch), px(layout.content.width), GAP)
    }
  }
  laid.set(sheet, { key, value })
  return value
}

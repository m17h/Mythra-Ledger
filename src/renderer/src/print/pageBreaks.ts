/** Pages of a sheet for the grid, cached per sheet and document version. */
import type { Sheet } from '@core/model/sheet'
import { isFitToPage, pageBreakLines, paginate } from '@core/print/pagination'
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

/** Page-break lines for the grid (View › Page Break Preview), cached per sheet + document version. */
import type { Sheet } from '@core/model/sheet'
import { pageBreakLines, paginate } from '@core/print/pagination'
import { isFitToPage } from '@core/print/pagination'
import { useUi } from '../state/ui'

let cache: { sheet: Sheet; key: unknown; value: { rows: number[]; cols: number[]; manualRows?: number[]; manualCols?: number[] } } | null = null

export function pageBreaksFor(sheet: Sheet, version: number): { rows: number[]; cols: number[]; manualRows?: number[]; manualCols?: number[] } | null {
  if (!useUi.getState().showPageBreaks) return null
  if (cache && cache.sheet === sheet && cache.key === version) return cache.value
  const print = sheet.props.print
  const lines = pageBreakLines(paginate(sheet, print))
  const manual = isFitToPage(print) ? {} : { manualRows: print?.rowBreaks, manualCols: print?.colBreaks }
  const value = { ...lines, ...manual }
  cache = { sheet, key: version, value }
  return value
}

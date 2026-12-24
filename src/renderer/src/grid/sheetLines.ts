/** Rows and columns of a sheet as this window shows them, also when it shows another sheet: what scroll positions count in. */
import type { CellAddress } from '@core/model/address'
import type { SheetViewProps } from '@core/commands/view'
import type { Sheet } from '@core/model/sheet'
import { pageGeometry } from '../print/pageBreaks'
import { useDoc } from '../state/doc'
import { buildAxes, type SheetLines } from './layout'

/** `view`: how it is about to be shown, when it is not yet. */
export function linesOf(sheet: Sheet, view: Partial<SheetViewProps> = sheet.props): SheetLines {
  const { version, layoutVersion } = useDoc.getState(), zoom = view.zoom || 1
  if (view.view === 'pageLayout') return { ...pageGeometry(sheet, version, layoutVersion, zoom), frozenRows: 0, frozenCols: 0 }
  return { ...buildAxes(sheet, zoom, layoutVersion), frozenRows: view.freeze?.rows ?? 0, frozenCols: view.freeze?.cols ?? 0 }
}
/** The cell a pane scrolled there begins with; of a lower or right pane without the frozen lines. */
export function firstCell(g: SheetLines, x: number, y: number): CellAddress {
  const line = (along: 'rows' | 'cols', frozen: number, px: number) => g.pages ? g.pages[along].lineAt(px) : g[along].indexAt(g[along].offset(frozen) + px)
  return { row: line('rows', g.frozenRows, y), col: line('cols', g.frozenCols, x) }
}

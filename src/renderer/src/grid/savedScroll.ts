/** Where the panes of a sheet stand (grid/panes.ts). */
import type { Sheet } from '@core/model/sheet'
import type { SplitPanes } from '@core/model/types'
import { useUi, type UiState } from '../state/ui'
import { scrolledPx, type SheetLines } from './layout'

export type PaneId = 'tl' | 'tr' | 'bl' | 'br'
export interface PanePlace { id: PaneId; right: boolean; bottom: boolean; split: SplitPanes }

export interface Where { scroll: Record<string, Partial<UiState['scroll'][string]>>; places: UiState['places'] }

/** Scroll position of a pane (px); of a sheet not shown yet, where the file says it stands. */
export function savedScroll(sheet: Sheet, place: PanePlace | undefined, lines: SheetLines, from: Where = useUi.getState()): { x: number; y: number } {
  const { scroll, places } = from, s = scroll[sheet.id], p = places[sheet.id], to = p?.corner ?? place?.split.to
  // Beside frozen panes, positions count from the first cell that scrolls.
  const start = sheet.props.freeze ? p?.corner : p?.top, px = (along: 'rows' | 'cols', first: number) => scrolledPx(lines, along, first - (along === 'rows' ? lines.frozenRows : lines.frozenCols))
  return {
    x: place?.right ? s?.x2 ?? (to ? lines.cols.offset(to.col) : 0) : s?.x ?? (start ? px('cols', start.col) : 0),
    y: place?.bottom ? s?.y2 ?? (to ? lines.rows.offset(to.row) : 0) : s?.y ?? (start ? px('rows', start.row) : 0)
  }
}

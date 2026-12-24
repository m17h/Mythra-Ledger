/** Where the panes of a sheet stand (grid/panes.ts). */
import type { Sheet } from '@core/model/sheet'
import type { SplitPanes } from '@core/model/types'
import { useUi, type UiState } from '../state/ui'
import type { Viewport } from './layout'

export type PaneId = 'tl' | 'tr' | 'bl' | 'br'
export interface PanePlace { id: PaneId; right: boolean; bottom: boolean; split: SplitPanes }

export interface Where { scroll: Record<string, Partial<UiState['scroll'][string]>>; places: UiState['places'] }

/** Scroll position of a pane (px); of a sheet not shown yet, where the file says it stands. */
export function savedScroll(sheet: Sheet, place: PanePlace | undefined, axes: Pick<Viewport['geom'], 'rows' | 'cols'>, from: Where = useUi.getState()): { x: number; y: number } {
  const { scroll, places } = from, s = scroll[sheet.id], p = places[sheet.id], { freeze } = sheet.props, to = p?.corner ?? place?.split.to
  // Beside frozen panes, positions count from the first cell that scrolls.
  const start = freeze ? p?.corner : p?.top, px = (axis: typeof axes.rows, first: number, frozen = 0) => Math.max(0, axis.offset(first) - axis.offset(frozen))
  return {
    x: place?.right ? s?.x2 ?? (to ? axes.cols.offset(to.col) : 0) : s?.x ?? (start ? px(axes.cols, start.col, freeze?.cols) : 0),
    y: place?.bottom ? s?.y2 ?? (to ? axes.rows.offset(to.row) : 0) : s?.y ?? (start ? px(axes.rows, start.row, freeze?.rows) : 0)
  }
}

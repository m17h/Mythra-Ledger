/**
 * How a window shows its workbook: sheet, selections, scroll positions, panes, zoom. A new window
 * starts with that of the window it was opened from, and the first window takes over that of the last
 * one when it is closed before it.
 */
import { VIEW_KEYS, sheetView, type SheetViewProps } from '@core/commands/view'
import { cmd } from '../host/cmd'
import { ViewWorkbook } from '../host/viewWorkbook'
import { paneCtls, type GridController } from '../grid/controller'
import { buildAxes } from '../grid/layout'
import { savedScroll, type PaneId, type Where } from '../grid/savedScroll'
import { useDoc, type Selection } from '../state/doc'
import { useUi, type UiState } from '../state/ui'

const UI_KEYS = ['showFormulas', 'showFormulaBar', 'showPageBreaks', 'ribbonCollapsed'] as const
export interface WindowView {
  sheetId: string
  selections: Record<string, Selection>
  scroll: UiState['scroll']
  panes: UiState['panes']
  /** Of sheets not shown yet: where the file says they stand. */
  places?: UiState['places']
  sheets: Record<string, Partial<SheetViewProps>>
  ui: Partial<Pick<UiState, (typeof UI_KEYS)[number]>>
}

export function captureView(): WindowView {
  const doc = useDoc.getState(), ui = useUi.getState(), at = { ...ui.scroll[doc.activeSheetId] } as UiState['scroll'][string]
  // The grids keep their position to themselves until the sheet is left.
  for (const [id, ctl] of paneCtls) {
    const vp = ctl.viewport()
    if (vp) Object.assign(at, { [id[1] === 'r' ? 'x2' : 'x']: vp.scrollX, [id[0] === 'b' ? 'y2' : 'y']: vp.scrollY })
  }
  return {
    sheetId: doc.activeSheetId, selections: { ...doc.sheetSelections, [doc.activeSheetId]: doc.selection },
    // Not drawn yet: it stands where the file says.
    scroll: at.x === undefined && ui.places[doc.activeSheetId] ? ui.scroll : { ...ui.scroll, [doc.activeSheetId]: { ...at, x: at.x ?? 0, y: at.y ?? 0 } }, panes: ui.panes, places: ui.places,
    sheets: Object.fromEntries(doc.workbook.sheets.map((s) => [s.id, sheetView(s.props)])),
    ui: Object.fromEntries(UI_KEYS.map((k) => [k, ui[k]]))
  }
}

export const isWindowView = (v: unknown): v is WindowView => {
  const o = v as Partial<WindowView> | null
  return !!o && typeof o === 'object' && typeof o.sheetId === 'string' && [o.selections, o.scroll, o.panes, o.sheets, o.ui].every((x) => !!x && typeof x === 'object')
}

/** Show the workbook that way. Of sheets that are gone meanwhile nothing is left. */
export function applyView(v: WindowView): void {
  const { workbook: wb } = useDoc.getState(), known = <T>(all: Record<string, T>): Record<string, T> => Object.fromEntries(Object.entries(all).filter(([id]) => wb.getSheet(id)))
  useUi.getState().set({ ...v.ui, scroll: known(v.scroll), panes: known(v.panes), places: known(v.places ?? {}) })
  for (const [id, s] of Object.entries(known(v.sheets))) {
    if (wb instanceof ViewWorkbook && wb.ownViews) wb.setOwnView(id, s)
    else {
      const now = wb.getSheet(id)!.props, patch = Object.fromEntries(VIEW_KEYS.filter((k) => JSON.stringify(now[k]) !== JSON.stringify(s[k])).map((k) => [k, s[k]]))
      if (Object.keys(patch).length) cmd.setSheetView(wb, id, patch)
    }
  }
  const selections = known(v.selections), sheet = wb.getSheet(v.sheetId), id = sheet && !sheet.props.hidden ? v.sheetId : useDoc.getState().activeSheetId
  useDoc.setState({ activeSheetId: id, sheetSelections: selections, ...(selections[id] ? { selection: selections[id] } : {}) })
  placeGrids(id)
}
/**
 * A grid that was there before has its own position. Until it is placed it can write that one down
 * once more, so what holds is what is known now.
 */
export function placeGrids(id: string, where: Where = useUi.getState()): void {
  const { scroll, places } = where
  let placed = false
  const place = () => {
    const { activeSheetId, workbook, layoutVersion } = useDoc.getState(), sheet = workbook.getSheet(id)
    if (placed || !sheet || activeSheetId !== id || !(scroll[id] || places[id])) return
    placed = true
    const axes = buildAxes(sheet, sheet.props.zoom || 1, layoutVersion), { split } = sheet.props
    for (const [pane, ctl] of paneCtls as Map<PaneId, GridController>) { const at = savedScroll(sheet, split && { id: pane, right: pane[1] === 'r', bottom: pane[0] === 'b', split }, axes, where); ctl.scrollTo(at.x, at.y) }
  }
  if (typeof requestAnimationFrame !== 'function') return
  requestAnimationFrame(() => requestAnimationFrame(place))
  // A window that was hidden in the meantime gets no frames.
  setTimeout(place, 250)
}

/**
 * How a window shows its workbook: sheet, selections, scroll positions, panes, zoom. A new window
 * starts with that of the window it was opened from, and the first window takes over that of the last
 * one when it is closed before it.
 */
import { VIEW_KEYS, sheetView, type SheetViewProps } from '@core/commands/view'
import { cmd } from '../host/cmd'
import { ViewWorkbook } from '../host/viewWorkbook'
import { paneCtls } from '../grid/controller'
import { useDoc, type Selection } from '../state/doc'
import { useUi, type UiState } from '../state/ui'

const UI_KEYS = ['showFormulas', 'showFormulaBar', 'hideOutline', 'showPageBreaks', 'ribbonCollapsed'] as const
export interface WindowView {
  sheetId: string
  selections: Record<string, Selection>
  scroll: UiState['scroll']
  panes: UiState['panes']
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
    scroll: { ...ui.scroll, [doc.activeSheetId]: { ...at, x: at.x ?? 0, y: at.y ?? 0 } }, panes: ui.panes,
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
  useUi.getState().set({ ...v.ui, scroll: known(v.scroll), panes: known(v.panes) })
  for (const [id, s] of Object.entries(known(v.sheets))) {
    if (wb instanceof ViewWorkbook && wb.ownViews) wb.setOwnView(id, s)
    else {
      const now = wb.getSheet(id)!.props, patch = Object.fromEntries(VIEW_KEYS.filter((k) => JSON.stringify(now[k]) !== JSON.stringify(s[k])).map((k) => [k, s[k]]))
      if (Object.keys(patch).length) cmd.setSheetView(wb, id, patch)
    }
  }
  const selections = known(v.selections), sheet = wb.getSheet(v.sheetId), id = sheet && !sheet.props.hidden ? v.sheetId : useDoc.getState().activeSheetId
  useDoc.setState({ activeSheetId: id, sheetSelections: selections, ...(selections[id] ? { selection: selections[id] } : {}) })
  // A grid that was there before has its own position.
  const place = () => { for (const [pane, ctl] of paneCtls) { const s = useUi.getState().scroll[id]; if (s) ctl.scrollTo((pane[1] === 'r' ? s.x2 : s.x) ?? 0, (pane[0] === 'b' ? s.y2 : s.y) ?? 0) } }
  if (typeof requestAnimationFrame === 'function') requestAnimationFrame(() => requestAnimationFrame(place))
}

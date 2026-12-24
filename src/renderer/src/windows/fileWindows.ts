/**
 * Where a file was left (its `windows`, core/io/viewXml.ts): opening it shows the sheet, the cells and
 * the scroll positions of every window again, saving it takes them down.
 */
import type { SheetPlace, BookWindow } from '@core/model/types'
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import { sheetView } from '@core/commands/view'
import type { SavedWindow } from '../../../shared/views'
import { cmd } from '../host/cmd'
import { activePane } from '../grid/panes'
import { buildAxes } from '../grid/layout'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { isAttached } from './attached'
import { useViews } from './state'
import { viewsApi } from './api'
import { viewFromFile } from './fileView'
import { captureView, placeGrids } from './viewState'

/** Once the file is read to its end: its places, unless the user has gone somewhere meanwhile, and its other windows. */
export function showAsSaved(wb: Workbook): void {
  const windows = wb.props.windows, doc = useDoc.getState()
  if (!windows?.length || doc.workbook !== wb || isAttached()) return
  const v = viewFromFile(wb, windows[0]), a = doc.selection, fresh = doc.activeSheetId === v.sheetId && a.ranges.length === 1 && [a.active, a.ranges[0].start, a.ranges[0].end].every((c) => !c.row && !c.col)
  const ui = useUi.getState()
  ui.set({ places: { ...ui.places, ...v.places }, panes: { ...v.panes, ...ui.panes } })
  const selections = { ...v.selections, ...doc.sheetSelections }
  useDoc.setState({ sheetSelections: selections, ...(fresh && v.selections[v.sheetId] ? { selection: v.selections[v.sheetId] } : {}) })
  if (fresh || JSON.stringify(doc.selection) === JSON.stringify(v.selections[v.sheetId])) placeGrids(v.sheetId)
  if (windows.length < 2) return
  const list: SavedWindow[] = windows.map((w, i) => ({ ...(i ? { state: viewFromFile(wb, w) } : {}), bounds: w.bounds, hidden: w.hidden }))
  void viewsApi()?.restore?.(list).catch((e) => console.error('Could not open the other windows of the file:', e))
}

/** This window, as the file is to have it. */
export function windowNow(): BookWindow {
  const v = captureView(), { workbook: wb, layoutVersion } = useDoc.getState(), own = isAttached()
  const place = (s: Sheet): SheetPlace => {
    const { freeze, split, zoom } = s.props, at = v.scroll[s.id], wait = v.places?.[s.id], sel = v.selections[s.id], out: SheetPlace = own ? { view: sheetView(s.props) } : {}
    if (s.props.chartSheet) return out
    if (at) {
      const { rows, cols } = buildAxes(s, zoom || 1, layoutVersion), first = (y: number, x: number, from = { rows: 0, cols: 0 }) => ({ row: rows.indexAt(rows.offset(from.rows) + y), col: cols.indexAt(cols.offset(from.cols) + x) })
      if (freeze) out.corner = first(at.y, at.x, freeze)
      else out.top = first(at.y, at.x)
      if (split) {
        const to = wait?.corner ?? split.to ?? { row: 0, col: 0 }
        out.corner = { row: at.y2 === undefined ? to.row : rows.indexAt(at.y2), col: at.x2 === undefined ? to.col : cols.indexAt(at.x2) }
      }
    } else Object.assign(out, wait)
    if (split) out.pane = activePane(s, v.panes[s.id])
    if (sel) { out.active = sel.active; out.ranges = sel.ranges }
    return JSON.parse(JSON.stringify(out))
  }
  return { sheet: v.sheetId, sheets: Object.fromEntries(wb.sheets.map((s) => [s.id, place(s)] as const).filter(([, p]) => Object.keys(p).length)) }
}

/** Take down how the workbook is shown, in all its windows, for the save that follows. No change of the document. */
export async function noteWindows(wb: Workbook): Promise<void> {
  if (isAttached()) return
  const before = wb.props.windows ?? [], api = viewsApi(), mine = windowNow()
  let windows: BookWindow[]
  if (!api) windows = [{ ...before[0], ...mine }, ...before.slice(1)]
  else if (useViews.getState().count < 2 || !api.states) windows = [{ ...mine, ...(before.length === 1 && before[0].hidden ? { hidden: true } : {}) }]
  else {
    const all = await api.states()
    windows = all.flatMap((w, i) => {
      const said = i ? (w.state as BookWindow | null) ?? before[i] : mine
      return said ? [{ ...said, bounds: w.bounds, hidden: w.hidden || undefined }] : []
    })
  }
  if (useDoc.getState().workbook === wb) cmd.setBookWindows(wb, JSON.parse(JSON.stringify(windows)))
}

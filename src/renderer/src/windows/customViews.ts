/** View > Custom Views: what a view keeps of the window, and showing it. The document's part is in commands/customViews.ts. */
import * as commands from '@core/commands'
import type { Sheet } from '@core/model/sheet'
import type { CustomSheetView } from '@core/model/types'
import { register } from '../commands/registry'
import { buildAxes, rowHeaderWidth } from '../grid/layout'
import { docCall } from '../host/route'
import { isDocumentLoading } from '../files/loadingState'
import { useDoc } from '../state/doc'
import { useUi, type UiState } from '../state/ui'
import { applyView, captureView, type WindowView } from './viewState'

const axesOf = (s: Sheet, zoom = s.props.zoom || 1) => buildAxes(s, zoom, useDoc.getState().layoutVersion)
/** Headings of the upper left pane, as Grid.computeViewport has them. */
const headings = (s: Sheet, zoom: number, shown: boolean, lastRow: number) => (shown && !s.props.chartSheet ? { w: rowHeaderWidth(lastRow, zoom), h: Math.round(20 * zoom) } : { w: 0, h: 0 })

function sheetNow(s: Sheet, view: WindowView): CustomSheetView {
  const p = s.props, { rows, cols } = axesOf(s), at = view.scroll[s.id] ?? { x: 0, y: 0 }, frozen = p.freeze ?? { rows: 0, cols: 0 }
  const first = { row: rows.indexAt(rows.offset(frozen.rows) + at.y), col: cols.indexAt(cols.offset(frozen.cols) + at.x) }, active = view.selections[s.id]?.active
  const out: CustomSheetView = { zoom: p.zoom }
  if (!p.showGridlines) out.showGridlines = false
  if (!p.showHeaders) out.showHeaders = false
  if (view.ui.showFormulas) out.showFormulas = true
  if (first.row || first.col) out.topLeft = first
  if (active) out.active = { row: active.row, col: active.col }
  if (p.freeze) out.freeze = p.freeze
  else if (p.split) {
    const head = headings(s, p.zoom, p.showHeaders, first.row)
    const n = (axis: typeof rows, from: number, px: number | undefined, header: number) => (px ? Math.max(1, axis.indexAt(axis.offset(from) + px - header + 1) - from) : 0)
    out.split = { rows: n(rows, first.row, p.split.y, head.h), cols: n(cols, first.col, p.split.x, head.w), to: { row: rows.indexAt(at.y2 ?? rows.offset(p.split.to?.row ?? 0)), col: cols.indexAt(at.x2 ?? cols.offset(p.split.to?.col ?? 0)) } }
  }
  return out
}

const guid = (): string => crypto.randomUUID().toUpperCase()

export async function keepView(name: string, print: boolean, hidden: boolean): Promise<void> {
  const { workbook: wb } = useDoc.getState(), view = captureView()
  await docCall(wb, 'cmd', 'addCustomView', commands.addCustomView, [{ id: guid(), name, print, hidden, sheetId: view.sheetId, sheets: Object.fromEntries(wb.sheets.map((s) => [s.id, sheetNow(s, view)])) }])
}

export async function removeView(id: string): Promise<void> {
  await docCall(useDoc.getState().workbook, 'cmd', 'deleteCustomView', commands.deleteCustomView, [id])
}

/** Show the workbook as in a view. */
export async function showView(id: string): Promise<void> {
  const before = useDoc.getState().workbook, view = before.props.customViews?.find((v) => v.id === id)
  if (!view) return
  const all = await docCall(before, 'cmd', 'applyCustomView', commands.applyCustomView, [id])
  const { workbook: wb } = useDoc.getState()
  if (wb !== before) return
  const now = captureView(), scroll: UiState['scroll'] = { ...now.scroll }, selections = { ...now.selections }, sheets: WindowView['sheets'] = {}
  for (const s of wb.sheets) {
    const v = view.sheets[s.id]
    if (!v) continue
    const { rows, cols } = axesOf(s, v.zoom), first = v.topLeft ?? { row: v.freeze?.rows ?? 0, col: v.freeze?.cols ?? 0 }, head = headings(s, v.zoom, v.showHeaders !== false, first.row)
    const px = (axis: typeof rows, from: number, n: number, header: number) => (n ? { px: header + axis.offset(from + n) - axis.offset(from) } : undefined)
    const x = v.split && px(cols, first.col, v.split.cols, head.w), y = v.split && px(rows, first.row, v.split.rows, head.h)
    sheets[s.id] = { zoom: v.zoom, showGridlines: v.showGridlines !== false, showHeaders: v.showHeaders !== false, freeze: v.freeze, split: x || y ? { ...(x ? { x: x.px } : {}), ...(y ? { y: y.px } : {}), ...(v.split!.to ? { to: v.split!.to } : {}) } : undefined }
    scroll[s.id] = {
      x: Math.max(0, cols.offset(first.col) - cols.offset(v.freeze?.cols ?? 0)), y: Math.max(0, rows.offset(first.row) - rows.offset(v.freeze?.rows ?? 0)),
      ...(v.split?.to ? { x2: cols.offset(v.split.to.col), y2: rows.offset(v.split.to.row) } : {})
    }
    if (v.active) selections[s.id] = { active: v.active, ranges: [{ start: v.active, end: v.active }] }
  }
  const active = view.sheetId && wb.getSheet(view.sheetId) ? view.sheetId : now.sheetId
  applyView({ sheetId: active, selections, scroll, places: now.places, panes: {}, sheets, ui: { showFormulas: !!view.sheets[active]?.showFormulas } })
  if (!all) useUi.getState().showMessage('Custom Views', 'Some view settings could not be applied, because a sheet or the workbook is protected.')
}

export function registerCustomViews(): void {
  register([{ id: 'view.customViews', label: 'Custom Views…', run: () => useUi.getState().openDialog({ type: 'customViews' }), enabled: () => !isDocumentLoading() && !commands.customViewsBlocked(useDoc.getState().workbook) }])
}

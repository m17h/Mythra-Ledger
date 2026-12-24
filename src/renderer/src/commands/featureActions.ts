/**
 * Commands for Page Layout, Review, printing, page breaks and app options. Registered next to
 * the core UI commands (actions.ts) so the ribbon, QAT, keyboard and native menus share them.
 */
import { cmd, printCmd } from '../host/cmd'
import { viewModePatch } from '@core/commands/view'
import { MARGIN_PRESETS } from '@core/print/paper'
import type { PrintSettings, SheetViewMode } from '@core/model/types'
import { isThread } from '@core/comments'
import { hereNow } from '../comments/state'
import { register, run } from './registry'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { isWholeCols, isWholeRows } from '../grid/selection'
import { startSpelling } from '../spell/startSpelling'

function ctx() {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId) ?? doc.workbook.sheets[0]
  return { wb: doc.workbook, sheet, sel: doc.selection }
}
const notEditing = () => !useUi.getState().editing

export function setPrint(patch: Partial<PrintSettings>): void {
  const { wb, sheet } = ctx()
  printCmd.setPrintSettings(wb, sheet.id, patch)
}

/** View > Workbook Views. */
export async function showSheetView(view: SheetViewMode | undefined): Promise<void> {
  if (view === 'pageLayout' && (ctx().sheet.props.freeze || ctx().sheet.props.split) && await useUi.getState().showMessage('Mythra Ledger', 'Page Layout view cannot show frozen or split panes. If you go on, the panes of this sheet are unfrozen.', ['OK', 'Cancel']) !== 'OK') return
  const { wb, sheet } = ctx(), patch = viewModePatch(sheet.props, view)
  useUi.getState().set({ showPageBreaks: false })
  if (Object.keys(patch).length) cmd.setSheetView(wb, sheet.id, patch)
}
const cells = () => notEditing() && !ctx().sheet.props.chartSheet

/** Where Insert/Remove Page Break act: above whole rows, left of whole columns, else both. */
function breakAt(): { row?: number; col?: number } {
  const { sel } = ctx()
  const r = sel.ranges[sel.ranges.length - 1]
  if (isWholeRows(r)) return { row: r.start.row }
  if (isWholeCols(r)) return { col: r.start.col }
  return { row: sel.active.row, col: sel.active.col }
}

export function registerFeatureActions(): void {
  const D = (id: string, label: string, fn: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled?: () => boolean) => ({ id, label, run: fn, shortcut, enabled })
  register([
    D('layout.pageSetup', 'Page Setup…', (tab) => useUi.getState().openDialog({ type: 'pageSetup', tab: typeof tab === 'string' ? tab as 'page' : undefined })),
    D('layout.printTitles', 'Print Titles…', () => useUi.getState().openDialog({ type: 'pageSetup', tab: 'sheet' })),
    D('layout.margins', 'Margins', (arg) => {
      const preset = MARGIN_PRESETS.find((p) => p.id === arg)
      if (preset) setPrint({ margins: { ...preset.margins } })
      else useUi.getState().openDialog({ type: 'pageSetup', tab: 'margins' })
    }),
    D('layout.orientation', 'Orientation', (arg) => setPrint({ orientation: arg === 'landscape' ? 'landscape' : undefined })),
    D('layout.size', 'Size', (arg) => setPrint({ paperSize: String(arg) })),
    D('layout.setPrintArea', 'Set Print Area', () => {
      const { wb, sheet, sel } = ctx()
      // A multi-range (Ctrl+click) selection sets a multi-area print range.
      printCmd.setPrintArea(wb, sheet.id, [...sel.ranges])
    }, undefined, notEditing),
    D('layout.addToPrintArea', 'Add to Print Area', () => {
      const { wb, sheet, sel } = ctx()
      printCmd.addToPrintArea(wb, sheet.id, [...sel.ranges])
    }, undefined, () => notEditing() && !!ctx().sheet.props.print?.printArea),
    D('layout.clearPrintArea', 'Clear Print Area', () => { const { wb, sheet } = ctx(); printCmd.setPrintArea(wb, sheet.id, undefined) }, undefined, () => notEditing() && !!ctx().sheet.props.print?.printArea),
    D('layout.insertPageBreak', 'Insert Page Break', () => { const { wb, sheet } = ctx(); printCmd.insertPageBreak(wb, sheet.id, breakAt()); if (!sheet.props.view) useUi.getState().set({ showPageBreaks: true }) }, undefined, notEditing),
    D('layout.removePageBreak', 'Remove Page Break', () => { const { wb, sheet } = ctx(); printCmd.removePageBreak(wb, sheet.id, breakAt()) }, undefined, () => notEditing() && printCmd.hasPageBreakAt(ctx().sheet.props.print, ctx().sel.active)),
    D('layout.resetPageBreaks', 'Reset All Page Breaks', () => { const { wb, sheet } = ctx(); printCmd.resetPageBreaks(wb, sheet.id) }, undefined, () => notEditing() && !!(ctx().sheet.props.print?.rowBreaks?.length || ctx().sheet.props.print?.colBreaks?.length)),
    D('layout.scaleWidth', 'Width', (arg) => { const n = Number(arg); setPrint(n > 0 || n === 0 ? { fitToWidth: n, fitToHeight: ctx().sheet.props.print?.fitToHeight ?? 0, scale: undefined } : { fitToWidth: undefined, fitToHeight: ctx().sheet.props.print?.fitToHeight || undefined }) }),
    D('layout.scaleHeight', 'Height', (arg) => { const n = Number(arg); setPrint(n > 0 || n === 0 ? { fitToHeight: n, fitToWidth: ctx().sheet.props.print?.fitToWidth ?? 0, scale: undefined } : { fitToHeight: undefined, fitToWidth: ctx().sheet.props.print?.fitToWidth || undefined }) }),
    D('layout.scale', 'Scale', (arg) => { const n = Math.round(Number(arg)); if (n >= 10 && n <= 400) setPrint({ scale: n === 100 ? undefined : n, fitToWidth: undefined, fitToHeight: undefined }) }),
    D('layout.printGridlines', 'Print Gridlines', () => setPrint({ gridlines: !ctx().sheet.props.print?.gridlines || undefined })),
    D('layout.printHeadings', 'Print Headings', () => setPrint({ headings: !ctx().sheet.props.print?.headings || undefined })),
    D('view.normal', 'Normal', () => showSheetView(undefined), undefined, cells),
    D('view.pageBreaks', 'Page Break Preview', () => showSheetView(ctx().sheet.props.view === 'pageBreakPreview' ? undefined : 'pageBreakPreview'), undefined, cells),
    D('view.pageLayout', 'Page Layout', () => showSheetView('pageLayout'), undefined, cells),
    D('review.spelling', 'Spelling…', () => startSpelling(), 'F7', notEditing),
    D('review.newComment', 'New Comment', () => { run('comments.new') }, undefined, notEditing),
    D('review.newNote', 'New Note', () => { run('notes.edit') }, undefined, notEditing),
    D('review.deleteComment', 'Delete Comment or Note', () => { run(isThread(hereNow().comment) ? 'comments.delete' : 'notes.delete') }, undefined, () => !!hereNow().comment),
    D('app.options', 'Options', () => useUi.getState().set({ backstage: 'options', menu: null }))
  ])
}

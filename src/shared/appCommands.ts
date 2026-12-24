/**
 * Command ids dispatched from the native application menu (main process) to the
 * renderer over the 'app:command' IPC channel. The renderer UI handles them.
 * Add new ids here (append-only) when adding menu items.
 */
export const APP_COMMANDS = [
  'file.new', 'file.open', 'file.save', 'file.saveAs', 'file.exportCsv', 'file.print', 'file.close',
  'edit.undo', 'edit.redo', 'edit.cut', 'edit.copy', 'edit.paste', 'edit.pasteSpecial', 'edit.pasteValues',
  'edit.delete', 'edit.selectAll', 'edit.find', 'edit.replace', 'edit.goTo', 'edit.fillDown', 'edit.fillRight',
  'view.zoomIn', 'view.zoomOut', 'view.zoomReset', 'view.freezePanes', 'view.unfreezePanes',
  'view.toggleGridlines', 'view.toggleHeaders', 'view.toggleFormulaBar', 'view.toggleClaude', 'view.showFormulas',
  'insert.rowsAbove', 'insert.rowsBelow', 'insert.colsLeft', 'insert.colsRight', 'insert.sheet', 'insert.chart',
  'insert.table', 'insert.comment', 'insert.hyperlink', 'insert.function',
  'format.cells', 'format.bold', 'format.italic', 'format.underline', 'format.strike', 'format.clear',
  'format.conditional', 'format.autofitCols', 'format.autofitRows',
  'data.sortAsc', 'data.sortDesc', 'data.sortCustom', 'data.filter', 'data.validation', 'data.removeDuplicates',
  'data.textToColumns', 'formulas.recalc', 'formulas.names', 'formulas.showFormulas',
  'claude.newChat', 'claude.focus', 'app.settings',
  'file.exportPdf', 'layout.pageSetup', 'layout.setPrintArea', 'layout.clearPrintArea', 'layout.insertPageBreak',
  'layout.removePageBreak', 'layout.resetPageBreaks', 'layout.printTitles', 'view.pageBreaks',
  'review.spelling', 'review.newComment', 'review.deleteComment', 'review.protectSheet',
  'data.clearFilter', 'data.reapplyFilter', 'data.group', 'data.ungroup', 'data.autoOutline', 'data.clearOutline',
  'data.showDetail', 'data.hideDetail', 'data.subtotal',
  'edit.goToSpecial', 'data.advancedFilter', 'formulas.defineName', 'formulas.createNames', 'formulas.tracePrecedents', 'formulas.traceDependents',
  'formulas.removeArrows', 'formulas.errorChecking', 'formulas.evaluate', 'formulas.watchWindow',
  'file.encrypt', 'file.exportOds', 'review.protectWorkbook', 'review.editRanges', 'review.newNote',
  'data.scenarios', 'data.goalSeek', 'data.dataTable', 'data.forecastSheet', 'data.consolidate', 'data.analysis', 'data.solver', 'data.quickAnalysis',
  'view.split', 'view.newWindow', 'view.arrangeAll', 'view.sideBySide', 'view.hideWindow', 'view.unhideWindow', 'view.customViews'
] as const

export type AppCommand = (typeof APP_COMMANDS)[number]

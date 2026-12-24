/**
 * Context-menu item builders (Excel's items for cells, headers and sheet tabs).
 */
import type { MenuItem } from '../state/ui'
import { useDoc, activeSheet } from '../state/doc'
import { useUi } from '../state/ui'
import { isEnabled } from '../commands/registry'
import { refusal } from '../protection/guard'
import { filterState } from '../tables/tableActions'
import { tableAt } from '@core/model/tables'
import { isThread } from '@core/comments'
import { hereNow } from '../comments/state'
import { insertItems, tableItems } from '../tables/tableMenu'
import { pivotCellMenu } from '../analysis/pivotGrid'
import { onCellPicture } from '../objects/objectActions'

const sep: MenuItem = { separator: true }

function pasteItems(): MenuItem[] {
  const hasClip = !!useUi.getState().clip
  return [
    { label: 'Paste', command: 'edit.paste', shortcut: 'Mod+V' },
    { label: 'Paste Values', command: 'edit.pasteValues' },
    { label: 'Paste Formulas', command: 'edit.pasteFormulas', disabled: !hasClip },
    { label: 'Paste Formatting', command: 'edit.pasteFormats', disabled: !hasClip },
    { label: 'Transpose', command: 'edit.pasteTranspose' },
    { label: 'Paste Link', command: 'edit.pasteAs', arg: { link: true }, disabled: !hasClip },
    { label: 'Keep Source Column Widths', command: 'edit.pasteAs', arg: { mode: 'allAndColumnWidths' }, disabled: !hasClip },
    { label: 'Picture', command: 'edit.pastePicture', disabled: !hasClip },
    { label: 'Linked Picture', command: 'edit.pasteLinkedPicture', disabled: !hasClip },
    { label: 'Paste Special…', command: 'edit.pasteSpecial', shortcut: 'Mod+Alt+V' }
  ]
}

/** Page Break Preview has the commands for pages at the top. */
function pageItems(): MenuItem[] {
  if (activeSheet().props.view !== 'pageBreakPreview') return []
  return [
    { label: 'Insert Page Break', command: 'layout.insertPageBreak' },
    ...(isEnabled('layout.removePageBreak') ? [{ label: 'Remove Page Break', command: 'layout.removePageBreak' }] : []),
    { label: 'Reset All Page Breaks', command: 'layout.resetPageBreaks' },
    { label: 'Print Area', submenu: [{ label: 'Set Print Area', command: 'layout.setPrintArea' }, { label: 'Add to Print Area', command: 'layout.addToPrintArea' }, { label: 'Clear Print Area', command: 'layout.clearPrintArea' }] },
    { label: 'Page Setup…', command: 'layout.pageSetup' }, sep
  ]
}

const several = () => { const r = useDoc.getState().selection.ranges[0]; return r.start.row !== r.end.row || r.start.col !== r.end.col }

export function cellMenu(): MenuItem[] {
  const pivot = pivotCellMenu()
  if (pivot) return pivot
  const sheet = activeSheet()
  const a = useDoc.getState().selection.active
  const key = a.row * 16384 + a.col
  const { comment } = hereNow()
  const hasLink = sheet.hyperlinks.has(key)
  const table = tableAt(sheet, a.row, a.col)
  const filter = filterState()
  return [
    ...pageItems(),
    { label: 'Cut', command: 'edit.cut', shortcut: 'Mod+X' },
    { label: 'Copy', command: 'edit.copy', shortcut: 'Mod+C' },
    { label: 'Paste Options', submenu: pasteItems() },
    sep,
    ...(table ? insertItems(table) : [{ label: 'Insert…', command: 'insert.cells' }, { label: 'Delete…', command: 'delete.cells' }]),
    { label: 'Clear Contents', command: 'edit.clearContents' },
    ...(onCellPicture() ? [{ label: 'Place Picture over Cells', command: 'picture.placeOverCells' }] : []),
    ...(several() ? [{ label: 'Quick Analysis', command: 'data.quickAnalysis', shortcut: 'Ctrl+Q' }] : []),
    sep,
    {
      label: 'Filter',
      submenu: [
        { label: filter.on ? 'Remove Filter' : 'Add Filter', command: 'data.filter' },
        { label: 'Reapply', command: 'data.reapplyFilter', disabled: !filter.active },
        { label: 'Clear Filter', command: 'data.clearFilter', disabled: !filter.active },
        sep,
        { label: "Filter by Selected Cell's Value", command: 'data.filterBySelected', arg: 'value' },
        { label: "Filter by Selected Cell's Color", command: 'data.filterBySelected', arg: 'cell' },
        { label: "Filter by Selected Cell's Font Color", command: 'data.filterBySelected', arg: 'font' },
        { label: "Filter by Selected Cell's Icon", command: 'data.filterBySelected', arg: 'icon' }
      ]
    },
    {
      label: 'Sort',
      submenu: [
        { label: 'Sort A to Z', command: 'data.sortAsc' },
        { label: 'Sort Z to A', command: 'data.sortDesc' },
        { label: 'Put Selected Cell Color On Top', command: 'data.sortBySelected', arg: 'cellColor' },
        { label: 'Put Selected Font Color On Top', command: 'data.sortBySelected', arg: 'fontColor' },
        { label: 'Put Selected Formatting Icon On Top', command: 'data.sortBySelected', arg: 'icon' },
        { label: 'Custom Sort…', command: 'data.sortCustom' }
      ]
    },
    ...(table ? [{ label: 'Table', submenu: tableItems(table) }] : []),
    sep,
    ...(!comment ? [{ label: 'New Comment', command: 'comments.new' }, { label: 'New Note', command: 'notes.edit' }]
      : isThread(comment) ? [{ label: 'Reply to Comment', command: 'comments.reply' }, { label: comment.done ? 'Reopen Comment' : 'Resolve Comment', command: 'comments.resolve' }, { label: 'Delete Comment', command: 'comments.delete' }]
      : [{ label: 'Edit Note', command: 'notes.edit' }, { label: 'Delete Note', command: 'notes.delete' }, { label: comment.visible ? 'Hide Note' : 'Show Note', command: 'notes.toggle' }, { label: 'Convert to Comment', command: 'notes.convert' }]),
    sep,
    { label: 'Format Cells…', command: 'format.cells', shortcut: 'Mod+1' },
    { label: 'Pick From Drop-down List…', command: 'data.validation' },
    { label: 'Define Name…', command: 'formulas.defineName' },
    hasLink ? { label: 'Edit Link…', command: 'insert.hyperlink' } : { label: 'Link', command: 'insert.hyperlink', shortcut: 'Mod+K' },
    ...(hasLink ? [{ label: 'Open Hyperlink', command: 'edit.openLink' }, { label: 'Remove Hyperlink', command: 'edit.clearHyperlinks' }] : []),
    sep,
    { label: 'Ask Claude about this…', command: 'claude.focus' }
  ]
}

export function colHeaderMenu(): MenuItem[] {
  return [
    ...pageItems(),
    { label: 'Cut', command: 'edit.cut' },
    { label: 'Copy', command: 'edit.copy' },
    { label: 'Paste Options', submenu: pasteItems() },
    sep,
    { label: 'Insert Columns', command: 'insert.colsLeft' },
    { label: 'Delete Columns', command: 'delete.cols' },
    { label: 'Clear Contents', command: 'edit.clearContents' },
    sep,
    { label: 'Format Cells…', command: 'format.cells' },
    { label: 'Column Width…', command: 'format.colWidth' },
    { label: 'AutoFit Column Width', command: 'format.autofitCols' },
    { label: 'Hide', command: 'format.hideCols' },
    { label: 'Unhide', command: 'format.unhideCols' },
    { label: 'Group', command: 'data.group' },
    { label: 'Ungroup', command: 'data.ungroup' },
    sep,
    { label: 'Sort A to Z', command: 'data.sortAsc' },
    { label: 'Sort Z to A', command: 'data.sortDesc' }
  ]
}

export function rowHeaderMenu(): MenuItem[] {
  return [
    ...pageItems(),
    { label: 'Cut', command: 'edit.cut' },
    { label: 'Copy', command: 'edit.copy' },
    { label: 'Paste Options', submenu: pasteItems() },
    sep,
    { label: 'Insert Rows', command: 'insert.rowsAbove' },
    { label: 'Delete Rows', command: 'delete.rows' },
    { label: 'Clear Contents', command: 'edit.clearContents' },
    sep,
    { label: 'Format Cells…', command: 'format.cells' },
    { label: 'Row Height…', command: 'format.rowHeight' },
    { label: 'AutoFit Row Height', command: 'format.autofitRows' },
    { label: 'Hide', command: 'format.hideRows' },
    { label: 'Unhide', command: 'format.unhideRows' },
    sep,
    { label: 'Group', command: 'data.group' },
    { label: 'Ungroup', command: 'data.ungroup' }
  ]
}

export function sheetTabMenu(sheetId: string): MenuItem[] {
  const wb = useDoc.getState().workbook
  const visible = wb.sheets.filter((s) => !s.props.hidden).length
  return [
    { label: 'Insert Sheet', command: 'insert.sheet' },
    { label: 'Delete', command: 'delete.sheet', arg: sheetId, disabled: visible <= 1 },
    { label: 'Rename', command: 'sheet.rename', arg: sheetId },
    { label: 'Duplicate', command: 'sheet.duplicate', arg: sheetId },
    sep,
    { label: 'Tab Color…', disabled: refusal('sheet.tabColor') !== null, action: () => useUi.getState().openDialog({ type: 'tabColor', sheetId }) },
    { label: 'Hide', command: 'sheet.hide', arg: sheetId, disabled: visible <= 1 },
    { label: 'Unhide…', command: 'sheet.unhide', disabled: !isEnabled('sheet.unhide') },
    sep,
    { label: wb.getSheet(sheetId)?.props.protection?.enabled ? 'Unprotect Sheet…' : 'Protect Sheet…', command: 'sheet.protect', arg: sheetId }
  ]
}

/**
 * Open a menu at (x, y). With `anchor` (the button that opens it), a click on that button while
 * its menu is open closes the menu instead (a toggle, as in Excel).
 */
export function openMenu(x: number, y: number, items: MenuItem[], anchor?: HTMLElement): void {
  const open = useUi.getState().menu
  if (anchor && open?.anchor === anchor) {
    useUi.getState().set({ menu: null })
    return
  }
  useUi.getState().set({ menu: { x, y, items, anchor } })
}

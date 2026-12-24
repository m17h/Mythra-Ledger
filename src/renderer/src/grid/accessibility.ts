import { commentText, isThread } from '@core/comments'
import { cellKey, formatAddress, formatRange } from '@core/model/address'
import { formatCellValue } from '@core/format'
import { showsCheckbox } from '@core/commands/checkboxes'
import type { DocState } from '../state/doc'

/** One active-cell description, not a DOM mirror of the workbook. All reads are non-promoting. */
export function gridAnnouncement(state: Pick<DocState, 'workbook' | 'activeSheetId' | 'selection'>): string {
  const sheet = state.workbook.getSheet(state.activeSheetId) ?? state.workbook.sheets[0]
  const active = state.selection.active
  const at = sheet.mergeAt(active.row, active.col)?.start ?? active
  const value = sheet.getValue(at.row, at.col)
  const style = state.workbook.styles.get(sheet.styleIdAt(at.row, at.col))
  const text = value === null || value === '' ? 'blank' : formatCellValue(value, style.numberFormat).text
  const boxed = showsCheckbox(style, value) ? `checkbox, ${value ? 'checked' : 'not checked'}` : null
  const said = sheet.comments.get(cellKey(at.row, at.col))
  const ranges = state.selection.ranges
  const selection = ranges.length > 1 ? `; ${ranges.length} selected areas` : ranges[0] &&
    (ranges[0].start.row !== ranges[0].end.row || ranges[0].start.col !== ranges[0].end.col) ? `; selected ${formatRange(ranges[0])}` : ''
  return `${sheet.name}, ${formatAddress(at)}: ${(boxed ?? text).slice(0, 256)}${text.length > 256 ? '…' : ''}${said ? `; ${isThread(said) ? `comment${said.done ? ', resolved' : ''}` : 'note'}: ${commentText(said).slice(0, 256)}` : ''}${selection}`
}

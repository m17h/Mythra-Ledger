import type { DocState } from './doc'
import * as cmd from '@core/commands'
import { shownText } from '../tables/tableModel'
import { isFormulaHidden } from '@core/model/protection'
import { formatAddress, formatRange, quoteSheetName, cellKey } from '@core/model/address'

export function selectedSheet(s: DocState) {
  return s.workbook.getSheet(s.activeSheetId) ?? s.workbook.sheets[0]
}

/** Immutable interned styles make equality cheap even when cell values change. */
export function ribbonFormat(s: DocState) {
  const sheet = selectedSheet(s), a = s.selection.active
  return {
    style: s.workbook.styles.get(sheet.styleIdAt(a.row, a.col)),
    merged: !!sheet.mergeAt(a.row, a.col),
    fontName: s.workbook.props.defaultFont.name,
    fontSize: s.workbook.props.defaultFont.size,
    theme: s.workbook.theme
  }
}

export function formulaDisplay(s: DocState): string {
  const sheet = selectedSheet(s), a = s.selection.active
  const at = sheet.mergeAt(a.row, a.col)?.start ?? a
  const style = s.workbook.styles.get(sheet.styleIdAt(at.row, at.col))
  if (isFormulaHidden(s.workbook, sheet, at.row, at.col)) return ''
  return shownText(sheet, at.row, at.col, cmd.editText(sheet.cells.peek(cellKey(at.row, at.col)), style.numberFormat, s.workbook.links))
}

export function sheetTabDisplay(s: DocState): string {
  return JSON.stringify(s.workbook.sheets.map(sheet => [sheet.id, sheet.name, sheet.props.hidden, s.workbook.color(sheet.props.tabColor)]))
}

/** The Name Box subscribes to its label, not to the whole selection/ranges object. */
export function nameBoxDisplay(s: DocState, editing: { sheetId: string; row: number; col: number } | null): string {
  if (editing?.sheetId === s.activeSheetId) return formatAddress(editing)
  const sheet = selectedSheet(s), sel = s.selection
  if (sel.ranges.length === 1) {
    const ref = (quoteSheetName(sheet.name) + '!' + formatRange(sel.ranges[0])).replace(/\$/g, '').toLowerCase()
    const n = s.workbook.names.find(x => !x.hidden && x.formula.replace(/\$/g, '').replace(/^=/, '').toLowerCase() === ref)
    if (n) return n.name
  }
  return formatAddress(sel.active)
}

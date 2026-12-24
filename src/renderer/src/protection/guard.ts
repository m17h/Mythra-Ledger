/**
 * Which commands protection switches off. The document refuses the changes themselves
 * (core/model/protection.ts); this greys the commands out beforehand and words the refusal of a shortcut.
 */
import { MARKED_FINAL, permits, PROTECTED_CELL, PROTECTED_WORKBOOK, protectionOf, type Permission } from '@core/model/protection'
import { useDoc } from '../state/doc'

type Need = Permission | 'free' | 'structure' | 'unprotected' | readonly Permission[]

/** Longest match first; anything in these groups that is not listed needs an unprotected sheet. */
export const NEEDS: Record<string, Need> = {
  // Look at the document, or only touch cells that may be unlocked (the document decides per cell).
  app: 'free', claude: 'free', view: 'free', layout: 'free', file: 'free', review: 'free', edit: 'free', 'insert.function': 'free', 'insert.sheet': 'structure',
  'review.newComment': 'allowEditObjects', 'review.deleteComment': 'allowEditObjects', 'insert.comment': 'allowEditObjects', 'edit.deleteComment': 'allowEditObjects', 'edit.clearComments': 'allowEditObjects',
  'edit.clearFormats': 'allowFormatCells', 'edit.formatPainter': 'allowFormatCells', 'edit.pasteFormats': 'allowFormatCells', 'edit.clearHyperlinks': 'allowInsertHyperlinks',
  sheet: 'structure', 'sheet.next': 'free', 'sheet.prev': 'free', 'sheet.protect': 'free', 'delete.sheet': 'structure',
  format: 'allowFormatCells', 'format.merge': 'unprotected', 'format.unmerge': 'unprotected', 'format.cells': 'allowFormatCells',
  'format.colWidth': 'allowFormatColumns', 'format.autofitCols': 'allowFormatColumns', 'format.hideCols': 'allowFormatColumns', 'format.unhideCols': 'allowFormatColumns',
  'format.rowHeight': 'allowFormatRows', 'format.autofitRows': 'allowFormatRows', 'format.hideRows': 'allowFormatRows', 'format.unhideRows': 'allowFormatRows',
  'format.conditional': 'allowFormatCells', 'format.clearConditional': 'allowFormatCells', style: 'allowFormatCells', 'style.merge': 'free', theme: 'free',
  insert: 'unprotected', 'insert.hyperlink': 'allowInsertHyperlinks', 'insert.rowsAbove': 'allowInsertRows', 'insert.rowsBelow': 'allowInsertRows', 'insert.colsLeft': 'allowInsertColumns', 'insert.colsRight': 'allowInsertColumns',
  'insert.chart': 'allowEditObjects', 'insert.chartType': 'allowEditObjects', 'insert.recommendedChart': 'allowEditObjects', 'insert.picture': 'allowEditObjects', 'insert.cells': ['allowInsertRows', 'allowInsertColumns'],
  'insert.pivotTable': 'free',
  delete: 'unprotected', 'delete.rows': 'allowDeleteRows', 'delete.cols': 'allowDeleteColumns', 'delete.cells': ['allowDeleteRows', 'allowDeleteColumns'],
  formulas: 'free', data: 'unprotected', 'data.sortAsc': 'allowSort', 'data.sortDesc': 'allowSort', 'data.sortCustom': 'allowSort', 'data.sortBySelected': 'allowSort',
  'data.filterMenu': 'allowAutoFilter', 'data.clearFilter': 'allowAutoFilter', 'data.reapplyFilter': 'allowAutoFilter', 'data.filterBySelected': 'allowAutoFilter',
  'data.refreshAll': 'free', 'data.goalSeek': 'free', 'data.scenarios': 'free', 'data.solver': 'free', 'data.forecastSheet': 'free', 'data.outlineSymbols': 'free', 'data.flashFill': 'free', 'data.analysis': 'free', 'data.consolidate': 'free', 'data.quickAnalysis': 'free', 'data.validation': 'unprotected',
  pivot: 'allowPivotTables', 'pivot.select': 'free', table: 'unprotected', 'table.select': 'free', sparkline: 'unprotected',
  chart: 'allowEditObjects', object: 'allowEditObjects', picture: 'allowEditObjects'
}
/** Of the free ones, those that change the document: a workbook marked as final has them off too. */
const EDITS = /^(?:edit\.(?:cut|paste|clear|delete|fill|insert|replace|editCell|undo|redo|formatPainter)|insert\.|formulas\.(?:autosum|defineName|createNames|calcMode)|data\.|layout\.|theme\.|style\.|review\.(?:spelling|new|delete|protectWorkbook|editRanges)|view\.freeze|view\.unfreeze|sheet\.protect|review\.protectSheet)/

const needOf = (id: string): Need => NEEDS[id] ?? NEEDS[id.slice(0, id.indexOf('.'))] ?? 'free'

/** Why the command cannot run on the sheet shown, or null. */
export function refusal(id: string): string | null {
  const s = useDoc.getState(), wb = s.workbook, need = needOf(id)
  if (wb.props.final && (need !== 'free' || EDITS.test(id))) return MARKED_FINAL
  if (need === 'free') return null
  if (need === 'structure') return wb.props.protection?.structure ? PROTECTED_WORKBOOK : null
  const p = protectionOf(wb.getSheet(s.activeSheetId))
  if (!p) return null
  if (need === 'unprotected') return PROTECTED_CELL
  return (typeof need === 'string' ? [need] : need).some((x) => permits(p, x)) ? null : PROTECTED_CELL
}

/** What-If commands with their inputs as text, the way dialogs and Claude's tools have them. */
import { formatAddress, type RangeAddress } from '../model/address'
import { isError, type CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { createDataTable } from './dataTable'
import { editText, type CmdOpts } from './index'
import type { PivotLocation } from './pivot'
import { onePlace, parsePlaces } from './places'
import { addScenario, changingCells, editScenario, scenarioPivot, scenarioSummary, scenarioValue } from './scenarios'

/** `row` and `col`: input cells as typed, empty when not used. */
export function dataTableFromText(wb: Workbook, sheetId: string, range: RangeAddress, row: string, col: string, opts?: CmdOpts): RangeAddress {
  const cell = (text: string) => {
    if (!text.trim()) return null
    const p = onePlace(wb, sheetId, text)
    if (p.range.start.row !== p.range.end.row || p.range.start.col !== p.range.end.col) throw new Error('An input cell must be a single cell.')
    if (p.sheetId !== sheetId) throw new Error('The input cells must be on the same sheet as the data table.')
    return p.range.start
  }
  return createDataTable(wb, sheetId, range, { row: cell(row), col: cell(col) }, opts)
}

const onSheet = (wb: Workbook, sheetId: string, text: string, what: string): RangeAddress[] => {
  const p = parsePlaces(wb, sheetId, text)
  if (!p) throw new Error(text.trim() ? `${what}: "${text.trim()}" is not a valid reference.` : `${what}: type a reference.`)
  if (p.some((x) => x.sheetId !== sheetId)) throw new Error(`${what} must be on the active sheet.`)
  return p.map((x) => x.range)
}

export interface ScenarioField { cell: string; name?: string; value: string }

/** The changing cells of a reference with what they hold now, to fill in a scenario. */
export function scenarioFields(wb: Workbook, sheetId: string, refs: string): ScenarioField[] {
  const sheet = wb.getSheet(sheetId)!
  return changingCells(onSheet(wb, sheetId, refs, 'Changing cells')).map((c) => {
    const at = formatAddress(c, true, true), full = `${sheet.name}!${at}`.toLowerCase()
    const name = wb.names.find((n) => !n.hidden && n.formula.replace(/^=|'/g, '').toLowerCase() === full)?.name
    const cell = sheet.getCell(c.row, c.col), v = cell?.value ?? null
    return { cell: at, ...(name ? { name } : {}), value: cell?.formula === undefined ? editText(cell, wb.styles.get(sheet.styleIdAt(c.row, c.col)).numberFormat) : isError(v) ? v.code : v === null ? '' : String(v) }
  })
}

export interface ScenarioForm {
  name: string
  cells: string
  /** One per changing cell, as typed: numbers, text or a formula (its value is kept). */
  values: string[]
  comment?: string
  locked?: boolean
  hidden?: boolean
}

/** Add a scenario, or change the one called `old`. */
export function saveScenario(wb: Workbook, sheetId: string, old: string | null, s: ScenarioForm, opts?: CmdOpts): void {
  const cells = changingCells(onSheet(wb, sheetId, s.cells, 'Changing cells'))
  if (cells.length !== s.values.length) throw new Error('Type a value for every changing cell.')
  const input = { name: s.name.trim(), cells: cells.map((c, i): { row: number; col: number; value: CellValue } => ({ ...c, value: scenarioValue(wb, sheetId, s.values[i]) })), comment: s.comment, locked: s.locked, hidden: s.hidden }
  if (old === null) addScenario(wb, sheetId, input, opts)
  else editScenario(wb, sheetId, old, input, opts)
}

/** Summary or PivotTable report; the id of the new sheet. `results` may be empty for a summary. */
export function scenarioReport(wb: Workbook, sheetId: string, kind: 'summary' | 'pivot', results: string, opts?: CmdOpts): string {
  const ranges = results.trim() ? onSheet(wb, sheetId, results, 'Result cells') : []
  return kind === 'summary' ? scenarioSummary(wb, sheetId, ranges, opts) : (scenarioPivot(wb, sheetId, ranges, opts) as PivotLocation).sheetId
}

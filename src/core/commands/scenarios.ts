/** Data > What-If Analysis > Scenario Manager. Scenarios are kept per sheet, as files store them. */
import { cellKey, formatRange, iterateRange, rangeContains, rangeSize, type CellAddress, type RangeAddress } from '../model/address'
import type { CellData, CellStyle, CellValue, Scenario } from '../model/types'
import { toCellData, type Workbook } from '../model/workbook'
import { Substitution } from '../engine'
import type { Scalar } from '../engine/values'
import { assertCellEditable } from './arrays'
import { addSheet, type CmdOpts } from './index'
import { parseInput } from './input'
import { setOutlineLevels } from './outline'
import { createPivot, type PivotLocation } from './pivot'
import { cellLabel, Report, REPORT, reportSheetName, type ReportValue } from './report'
import { isCellLocked, MARKED_FINAL, permits, protectionOf } from '../model/protection'

const MAX_CELLS = 32
const same = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase()
const list = (wb: Workbook, sheetId: string): Scenario[] => wb.getSheet(sheetId)?.props.scenarios ?? []

export const findScenario = (wb: Workbook, sheetId: string, name: string): Scenario | undefined => list(wb, sheetId).find((s) => same(s.name, name))

function store(wb: Workbook, sheetId: string, next: Scenario[]): void {
  // Which scenarios protection freezes was decided before (scenarioFrozen).
  if (wb.guards && wb.props.final) throw new Error(MARKED_FINAL)
  wb.unguarded(() => wb.setSheetProp(sheetId, 'scenarios', next.length ? next : undefined))
}

/** The cells of the ranges, in order, each once. */
export function changingCells(ranges: RangeAddress[]): CellAddress[] {
  const out = new Map<number, CellAddress>()
  for (const r of ranges) {
    const n = rangeSize(r)
    if (n.rows * n.cols > MAX_CELLS) throw new Error(`A scenario can have at most ${MAX_CELLS} changing cells.`)
    for (const c of iterateRange(r)) out.set(cellKey(c.row, c.col), { row: c.row, col: c.col })
  }
  return [...out.values()]
}

/** Cells as short range text, `B1:B2,D4`. */
export function cellsText(cells: CellAddress[], abs = false): string {
  const parts: RangeAddress[] = []
  for (const c of cells) {
    const last = parts[parts.length - 1]
    if (last && last.start.col === c.col && last.end.col === c.col && c.row === last.end.row + 1) last.end = { row: c.row, col: c.col }
    else if (last && last.start.row === c.row && last.end.row === c.row && c.col === last.end.col + 1) last.end = { row: c.row, col: c.col }
    else parts.push({ start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } })
  }
  return parts.map((r) => (abs ? formatRange(r).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2') : formatRange(r))).join(',')
}

/** Text typed for a changing cell as a value: like typing it into the cell; a formula becomes its result (Excel). */
export function scenarioValue(wb: Workbook, sheetId: string, text: string): CellValue {
  const p = parseInput(text)
  if (p.formula === undefined) return p.value
  const v = wb.engine?.evaluate(p.formula, sheetId, { row: 0, col: 0 })
  if (v === undefined || Array.isArray(v)) throw new Error(`"${text}" is not a value.`)
  return v
}

export interface ScenarioInput {
  name: string
  cells: { row: number; col: number; value: CellValue }[]
  comment?: string
  /** Protected sheets: the scenario cannot be changed (default) / is not listed. */
  locked?: boolean
  hidden?: boolean
  user?: string
}

function check(wb: Workbook, sheetId: string, s: ScenarioInput, except?: string): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  if (!s.name.trim()) throw new Error('Type a name for the scenario.')
  if (s.name.length > 255) throw new Error('A scenario name can have at most 255 characters.')
  if (!s.cells.length) throw new Error('Choose at least one changing cell.')
  if (s.cells.length > MAX_CELLS) throw new Error(`A scenario can have at most ${MAX_CELLS} changing cells.`)
  if (list(wb, sheetId).some((x) => same(x.name, s.name) && !(except && same(x.name, except)))) throw new Error(`The name "${s.name.trim()}" is already used by another scenario.`)
}

/** The sheet is protected and this scenario may not be changed. */
export const scenarioFrozen = (wb: Workbook, sheetId: string, s: Pick<Scenario, 'locked'>): boolean => !permits(protectionOf(wb.getSheet(sheetId)), 'allowEditScenarios') && s.locked !== false
const FROZEN = 'This scenario is protected. Unprotect the sheet to change it.'

const clean = (s: ScenarioInput): Scenario => ({
  name: s.name.trim(), cells: s.cells.map((c) => ({ row: c.row, col: c.col, value: c.value })),
  ...(s.locked === false ? { locked: false } : {}), ...(s.hidden ? { hidden: true } : {}),
  ...(s.comment?.trim() ? { comment: s.comment.slice(0, 255) } : {}), ...(s.user ? { user: s.user } : {})
})

export function addScenario(wb: Workbook, sheetId: string, s: ScenarioInput, opts?: CmdOpts): void {
  check(wb, sheetId, s)
  if (scenarioFrozen(wb, sheetId, {})) throw new Error('The sheet is protected. Unprotect it to add a scenario.')
  wb.transact(opts?.label ?? 'Add scenario', () => store(wb, sheetId, [...list(wb, sheetId), clean(s)]), opts?.origin ?? 'user')
}

export function editScenario(wb: Workbook, sheetId: string, name: string, patch: Partial<ScenarioInput>, opts?: CmdOpts): void {
  const old = findScenario(wb, sheetId, name)
  if (!old) throw new Error(`There is no scenario "${name}".`)
  if (scenarioFrozen(wb, sheetId, old)) throw new Error(FROZEN)
  const next = { ...old, ...patch }
  check(wb, sheetId, next, old.name)
  wb.transact(opts?.label ?? 'Edit scenario', () => store(wb, sheetId, list(wb, sheetId).map((s) => (s === old ? clean(next) : s))), opts?.origin ?? 'user')
}

export function deleteScenario(wb: Workbook, sheetId: string, name: string, opts?: CmdOpts): void {
  const old = findScenario(wb, sheetId, name)
  if (!old) throw new Error(`There is no scenario "${name}".`)
  if (scenarioFrozen(wb, sheetId, old)) throw new Error(FROZEN)
  wb.transact(opts?.label ?? 'Delete scenario', () => store(wb, sheetId, list(wb, sheetId).filter((s) => s !== old)), opts?.origin ?? 'user')
}

/** Put the values of a scenario into its cells. One undo step, which brings the old values back. */
export function showScenario(wb: Workbook, sheetId: string, name: string, opts?: CmdOpts): void {
  const s = findScenario(wb, sheetId, name), sheet = wb.getSheet(sheetId)
  if (!s || !sheet) throw new Error(`There is no scenario "${name}".`)
  for (const c of s.cells) {
    if (isCellLocked(wb, sheet, c.row, c.col)) throw new Error('A changing cell is locked and the sheet is protected. Unprotect the sheet to show this scenario.')
    assertCellEditable(sheet, c.row, c.col)
  }
  wb.transact(opts?.label ?? 'Show scenario', () => {
    for (const c of s.cells) {
      const old = sheet.getCell(c.row, c.col), data: CellData = { ...(old ? toCellData(old) : {}), value: c.value }
      delete data.formula
      delete data.arrayRange
      wb.setCell(sheetId, c.row, c.col, data)
    }
  }, opts?.origin ?? 'user')
}

/** Copy the scenarios of another sheet to this one. Names in use get a number, as nothing may be lost. */
export function mergeScenarios(wb: Workbook, sheetId: string, fromSheetId: string, opts?: CmdOpts): number {
  const from = list(wb, fromSheetId)
  if (sheetId === fromSheetId) throw new Error('Choose another sheet to merge scenarios from.')
  if (!from.length) throw new Error('There are no scenarios on that sheet.')
  if (scenarioFrozen(wb, sheetId, {})) throw new Error('The sheet is protected. Unprotect it to add scenarios.')
  const next = [...list(wb, sheetId)]
  const before = next.length
  for (const s of from) {
    const twin = next.find((x) => same(x.name, s.name))
    if (twin && JSON.stringify(twin.cells) === JSON.stringify(s.cells)) continue
    let name = s.name
    for (let i = 2; next.some((x) => same(x.name, name)); i++) name = `${s.name} (${i})`
    next.push({ ...structuredClone(s), name })
  }
  if (next.length !== before) wb.transact(opts?.label ?? 'Merge scenarios', () => store(wb, sheetId, next), opts?.origin ?? 'user')
  return next.length - before
}

/** What the result cells show with other values in some cells, without changing anything. */
function trials(wb: Workbook, sheetId: string, cells: CellAddress[]) {
  if (!wb.engine) throw new Error('Formulas are not available.')
  const sub = new Substitution(wb.engine as ConstructorParameters<typeof Substitution>[0], cells.map((c) => ({ sheetId, row: c.row, col: c.col })))
  return (values: CellValue[], results: CellAddress[]): CellValue[] => {
    sub.set(values as Scalar[])
    return results.map((r) => sub.value({ sheetId, row: r.row, col: r.col }) as CellValue)
  }
}

const shownScenarios = (wb: Workbook, sheetId: string) => {
  const all = list(wb, sheetId).filter((s) => !(s.hidden && !permits(protectionOf(wb.getSheet(sheetId)), 'allowEditScenarios')))
  if (!all.length) throw new Error('There are no scenarios on this sheet. Add one first.')
  return all
}

function resultCells(ranges: RangeAddress[]): CellAddress[] {
  const out = ranges.flatMap((r) => [...iterateRange(r)]).map((c) => ({ row: c.row, col: c.col }))
  if (out.length > 1000) throw new Error('Choose fewer result cells.')
  return out
}

const C = { title: '#800080', label: '#C0C0C0', navy: '#000080' }

/** Scenario Summary: a new sheet, laid out as Excel's, with its outline. Returns the sheet's id. */
export function scenarioSummary(wb: Workbook, sheetId: string, results: RangeAddress[], opts?: CmdOpts): string {
  const scenarios = shownScenarios(wb, sheetId), sheet = wb.getSheet(sheetId)!
  const cells = new Map<number, CellAddress>()
  for (const s of scenarios) for (const c of s.cells) cells.set(cellKey(c.row, c.col), { row: c.row, col: c.col })
  const inputs = [...cells.values()], outputs = resultCells(results)
  const current = inputs.map((c) => sheet.getValue(c.row, c.col))
  const run = trials(wb, sheetId, inputs)
  const values = scenarios.map((s) => inputs.map((c, i) => { const x = s.cells.find((k) => k.row === c.row && k.col === c.col); return x ? x.value : current[i] }))
  const shown = [outputs.map((c) => sheet.getValue(c.row, c.col)), ...values.map((v) => run(v, outputs))]
  const format = (c: CellAddress): CellStyle => { const f = wb.styles.get(sheet.styleIdAt(c.row, c.col)).numberFormat; return f ? { numberFormat: f } : {} }

  return wb.transact(opts?.label ?? 'Scenario summary', () => {
    const id = addSheet(wb, reportSheetName(wb, 'Scenario Summary'), wb.sheetIndex(sheetId)).id
    wb.setSheetProp(id, 'showGridlines', false)
    wb.setSheetProp(id, 'summaryAbove', true)
    const r = new Report(wb, id), last = 3 + scenarios.length
    const band: CellStyle = { fill: { color: C.title }, font: { bold: true, size: 12, color: '#FFFFFF' }, alignment: { horizontal: 'left' } }
    const head: CellStyle = { fill: { color: C.title }, font: { color: '#FFFFFF', size: 10 }, alignment: { horizontal: 'right' } }
    r.style(1, 1, 1, 2, { ...band, border: { top: REPORT.medium } }).style(1, 3, 1, last, { ...head, border: { top: REPORT.medium } })
    r.style(2, 1, 2, 2, { ...band, border: { bottom: REPORT.thin } }).put(1, 1, 'Scenario Summary', undefined, false)
    r.row(2, 3, ['Current Values:', ...scenarios.map((s) => s.name)], { ...head, border: { bottom: REPORT.thin } })
    const label: CellStyle = { fill: { color: C.label }, font: { bold: true, color: '#000000' }, alignment: { horizontal: 'left' } }
    const section = (row: number, text: string) => {
      const line = { top: REPORT.thin, bottom: REPORT.thin }
      r.style(row, 1, row, 2, { ...label, font: { bold: true, color: C.navy }, border: line }).style(row, 3, row, last, { border: line }).put(row, 1, text, undefined, false)
    }
    // Comments, hidden until the outline is opened.
    r.style(3, 1, 3, 2, label)
    scenarios.forEach((s, i) => r.put(3, 4 + i, s.comment ?? '', { font: { size: 8 }, alignment: { vertical: 'top', wrapText: true } }, false))
    section(4, 'Changing Cells:')
    inputs.forEach((c, i) => {
      const row = 5 + i
      r.style(row, 1, row, 2, label).put(row, 2, cellLabel(wb, sheetId, c)).put(row, 3, current[i], format(c))
      scenarios.forEach((s, k) => r.put(row, 4 + k, values[k][i], { ...format(c), ...(s.cells.some((x) => x.row === c.row && x.col === c.col) ? { fill: { color: C.label } } : {}) }))
    })
    let row = 5 + inputs.length
    const groups: [number, number][] = [[3, 3], [5, row - 1]]
    if (outputs.length) {
      section(row, 'Result Cells:')
      groups.push([row + 1, row + outputs.length])
      outputs.forEach((c, i) => {
        row++
        r.style(row, 1, row, 2, label).put(row, 2, cellLabel(wb, sheetId, c))
        shown.forEach((v, k) => r.put(row, 3 + k, v[i], format(c)))
      })
      row++
    }
    r.style(row - 1, 1, row - 1, last, { border: { bottom: REPORT.medium } })
    for (const t of ['Notes:  Current Values column represents values of changing cells at', 'time Scenario Summary Report was created.  Changing cells for each', 'scenario are highlighted in gray.']) r.put(row++, 1, t, undefined, false)
    r.fit()
    wb.setColWidth(id, 1, 16)
    wb.setColWidth(id, 2, Math.max(90, wb.getSheet(id)!.colWidth(2))) // the bold section titles start in column B
    const at = wb.getSheet(id)!
    setOutlineLevels(wb, at, 'row', new Map(groups.flatMap(([a, b]) => Array.from({ length: b - a + 1 }, (_, i) => [a + i, 1] as const))))
    setOutlineLevels(wb, at, 'col', new Map(Array.from({ length: last - 2 }, (_, i) => [3 + i, 1] as const)))
    wb.setSheetProp(id, 'rowGroups', at.props.rowGroups.map((g) => (g.start === 3 && g.end === 3 ? { ...g, collapsed: true } : g)))
    wb.setRowHidden(id, 3, true)
    return id
  }, opts?.origin ?? 'user')
}

/**
 * Scenario PivotTable report. Scenarios with the same changing cells are one field; with several
 * such fields the report has every combination. Excel hides the data behind it in the PivotTable; here it
 * is a sheet of its own, so that the report can be refreshed and laid out like any other PivotTable.
 */
export function scenarioPivot(wb: Workbook, sheetId: string, results: RangeAddress[], opts?: CmdOpts): PivotLocation {
  const scenarios = shownScenarios(wb, sheetId), sheet = wb.getSheet(sheetId)!
  const outputs = resultCells(results)
  if (!outputs.length) throw new Error('A scenario PivotTable needs at least one result cell.')
  const groups = new Map<string, Scenario[]>()
  for (const s of scenarios) { const k = cellsText(s.cells, true); groups.set(k, [...(groups.get(k) ?? []), s]) }
  const fields = [...groups]
  const count = fields.reduce((n, [, g]) => n * g.length, 1)
  if (count > 5000) throw new Error('These scenarios have too many combinations for a PivotTable report.')
  const inputs = changingCells(scenarios.flatMap((s) => s.cells.map((c) => ({ start: c, end: c }))).slice(0, 100000))
  const current = inputs.map((c) => sheet.getValue(c.row, c.col))
  const run = trials(wb, sheetId, inputs)
  const names = outputs.map((c) => cellLabel(wb, sheetId, c))
  const rows: ReportValue[][] = []
  for (let i = 0; i < count; i++) {
    let k = i
    const pick = [...fields].reverse().map(([, g]) => { const s = g[k % g.length]; k = Math.floor(k / g.length); return s }).reverse()
    const v = inputs.map((c, n) => { for (const s of [...pick].reverse()) { const x = s.cells.find((q) => q.row === c.row && q.col === c.col); if (x) return x.value } return current[n] })
    rows.push([...pick.map((s) => s.name), ...run(v, outputs)])
  }
  return wb.transact(opts?.label ?? 'Scenario PivotTable report', () => {
    const at = wb.sheetIndex(sheetId)
    const data = addSheet(wb, reportSheetName(wb, 'Scenario Data'), at).id
    const report = addSheet(wb, reportSheetName(wb, 'Scenario PivotTable'), at).id
    const w = new Report(wb, data)
    w.row(0, 0, [...fields.map(([k]) => k), ...names], { font: { bold: true } })
    rows.forEach((v, i) => w.row(i + 1, 0, v))
    w.fit()
    return createPivot(wb, {
      source: { sheetId: data, range: { start: { row: 0, col: 0 }, end: { row: rows.length, col: fields.length + names.length - 1 } } },
      sheetId: report, location: { row: 2, col: 0 }, style: 'PivotStyleLight16',
      rows: fields.map(([k]) => ({ field: k })), values: names.map((n) => ({ field: n, agg: 'sum' as const })),
      more: { rowGrandTotals: false, subtotals: fields.length > 1 ? 'none' : undefined }
    })
  }, opts?.origin ?? 'user')
}

/** Scenarios follow inserted and deleted lines; a cell that is gone leaves its scenarios. */
export function movedScenarios(scenarios: Scenario[], move: (c: CellAddress) => CellAddress | null): Scenario[] | undefined {
  const next = scenarios.flatMap((s) => {
    const cells = s.cells.flatMap((c) => { const to = move(c); return to ? [{ ...c, row: to.row, col: to.col }] : [] })
    return cells.length ? [{ ...s, cells }] : []
  })
  return next.length ? next : undefined
}

/** Changing cells travel with a cut on their sheet. Cut to another sheet they stay behind: a scenario is of one sheet. */
export function moveScenarios(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, dRow: number, dCol: number): void {
  const s = wb.getSheet(fromSheetId)?.props.scenarios
  if (!s || fromSheetId !== toSheetId || !s.some((x) => x.cells.some((c) => rangeContains(from, c)))) return
  wb.setSheetProp(fromSheetId, 'scenarios', movedScenarios(s, (c) => (rangeContains(from, c) ? { row: c.row + dRow, col: c.col + dCol } : c)))
}

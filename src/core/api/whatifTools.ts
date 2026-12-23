/** Claude's What-If, Solver, forecast, Consolidate and Data Analysis tools: thin wrappers over the same commands the app uses. */
import * as cmd from '../commands'
import { formatAddress, formatRange, quoteSheetName, type RangeAddress } from '../model/address'
import { isError, type CellValue } from '../model/types'
import { need, sheetFor, type ToolContext, type ToolResult } from './index'
import type { whatifRegistry } from './whatifSchemas'

type Args<K extends keyof typeof whatifRegistry> = ReturnType<(typeof whatifRegistry)[K]['schema']['parse']>
/**
 * One undo step of Claude's. These tools read results of formulas, which are calculated when a
 * transaction ends, so they work outside of one and only write inside.
 */
export type Commit = <T>(write: () => T) => T
const opts = { origin: 'claude' as const }
const plain = (v: CellValue) => (isError(v) ? v.code : v)
const nameOf = (ctx: ToolContext, id: string) => ctx.wb.getSheet(id)?.name ?? '?'
const where = (ctx: ToolContext, id: string, r: RangeAddress) => `${quoteSheetName(nameOf(ctx, id))}!${formatRange(r)}`

function oneCell(ctx: ToolContext, sheetId: string, text: string, what: string) {
  const p = cmd.onePlace(ctx.wb, sheetId, text, what), { start, end } = p.range
  if (start.row !== end.row || start.col !== end.col) throw new Error(`${what} must be one cell.`)
  return { sheetId: p.sheetId, row: start.row, col: start.col }
}

export function goalSeekTool(ctx: ToolContext, a: Args<'goal_seek'>, commit: Commit): ToolResult {
  const wb = ctx.wb, s = sheetFor(ctx, a.sheet), set = oneCell(ctx, s.id, a.cell, 'cell'), by = oneCell(ctx, s.id, a.changing, 'changing')
  const req: cmd.GoalSeekRequest = { sheetId: set.sheetId, setCell: set, target: a.target, changingSheetId: by.sheetId, changingCell: by, maxIterations: a.maxIterations, maxChange: a.maxChange }
  const r = cmd.goalSeek(wb, req)
  cmd.revertGoalSeek(wb, req, r)
  if (r.found) commit(() => wb.setCell(by.sheetId, by.row, by.col, { ...(r.original ?? { value: null }), value: r.value }))
  return { found: r.found, message: r.message + (r.found ? '' : ' Nothing was changed.'), changing: formatAddress(by), value: r.value, result: plain(r.result), before: r.original ? plain(r.original.value) : null, iterations: r.iterations }
}

export function dataTableTool(ctx: ToolContext, a: Args<'data_table'>): ToolResult {
  const s = sheetFor(ctx, a.sheet), wb = ctx.wb
  if (a.action === 'list') {
    const cell = (c: { row: number; col: number } | 'deleted' | null) => (c === null ? null : c === 'deleted' ? '#REF!' : formatAddress(c))
    return { sheet: s.name, tables: cmd.dataTables(wb, s.id).map((t) => ({ range: formatRange(t.range), results: formatRange(t.box), rowInput: cell(t.row), columnInput: cell(t.col) })) }
  }
  const at = cmd.onePlace(wb, s.id, need(a.range, 'range'))
  const box = cmd.dataTableFromText(wb, at.sheetId, at.range, a.rowInput ?? '', a.columnInput ?? '', opts)
  return { message: 'Created data table', sheet: nameOf(ctx, at.sheetId), results: formatRange(box) }
}

export function scenarioTool(ctx: ToolContext, a: Args<'scenario'>, commit: Commit): ToolResult {
  const wb = ctx.wb, s = sheetFor(ctx, a.sheet), hide = !!s.props.protection?.enabled
  if (a.action === 'list') return { sheet: s.name, scenarios: (s.props.scenarios ?? []).filter((x) => !(hide && x.hidden)).map((x) => ({ name: x.name, cells: x.cells.map((c) => ({ cell: formatAddress(c), value: plain(c.value) })), ...(x.comment ? { comment: x.comment } : {}), locked: x.locked !== false, hidden: !!x.hidden })) }
  if (a.action === 'summary' || a.action === 'pivot') {
    const kind = a.action, id = commit(() => cmd.scenarioReport(wb, s.id, kind, a.results ?? '', opts))
    return { message: kind === 'pivot' ? 'Created scenario PivotTable' : 'Created scenario summary', sheet: nameOf(ctx, id) }
  }
  if (a.action === 'merge') {
    const from = sheetFor(ctx, need(a.from, 'from'))
    return { message: 'Merged scenarios', sheet: s.name, merged: commit(() => cmd.mergeScenarios(wb, s.id, from.id, opts)) }
  }
  const name = need(a.name, 'name')
  if (a.action === 'show') { commit(() => cmd.showScenario(wb, s.id, name, opts)); return { message: `Showing ${name}`, sheet: s.name } }
  if (a.action === 'remove') { commit(() => cmd.deleteScenario(wb, s.id, name, opts)); return { message: `Removed ${name}`, sheet: s.name } }
  const old = a.action === 'update' ? cmd.findScenario(wb, s.id, name) : undefined
  if (a.action === 'update' && !old) throw new Error(`There is no scenario called "${name}" on ${s.name}.`)
  const text = (v: CellValue) => (v === null ? '' : isError(v) ? v.code : typeof v === 'boolean' ? String(v).toUpperCase() : String(v))
  const flags = { name: a.newName ?? name, comment: a.comment ?? old?.comment, locked: a.locked ?? old?.locked, hidden: a.hidden ?? old?.hidden }
  if (old && !a.cells && !a.values) commit(() => cmd.editScenario(wb, s.id, old.name, flags, opts))
  else {
    const cells = old && !a.cells ? cmd.cellsText(old.cells) : need(a.cells, 'cells')
    // Without values it keeps what the cells show now, as the dialog does.
    const values = a.values?.map(text) ?? cmd.scenarioFields(wb, s.id, cells).map((f) => f.value)
    commit(() => cmd.saveScenario(wb, s.id, old ? old.name : null, { ...flags, cells, values }, opts))
  }
  return { message: `${old ? 'Updated' : 'Added'} ${a.newName ?? name}`, sheet: s.name }
}

export function solverTool(ctx: ToolContext, a: Args<'solver'>, commit: Commit): ToolResult {
  const wb = ctx.wb, s = sheetFor(ctx, a.sheet), saved = cmd.solverModel(wb, s.id)
  const text = (m: cmd.SolverModel) => ({ objective: m.objective, sense: m.sense, ...(m.sense === 'value' ? { target: m.target } : {}), changing: m.changing, constraints: m.constraints.map((c) => `${c.lhs} ${cmd.CONSTRAINT_SIGN[c.kind]}${c.kind < 4 ? ` ${c.rhs}` : ''}`), nonNegative: m.nonNegative, method: m.options.engine })
  if (a.action === 'model') return { sheet: s.name, model: saved ? text(saved) : null }
  let model: cmd.SolverModel
  if (a.objective === undefined) {
    if (!saved) throw new Error('objective is required: this sheet has no saved Solver model.')
    model = saved
  } else {
    const base = cmd.emptyModel()
    const kinds = Object.fromEntries(Object.entries(cmd.CONSTRAINT_SIGN).map(([k, sign]) => [sign, +k as cmd.ConstraintKind]))
    model = {
      objective: a.objective, sense: a.sense, target: a.sense === 'value' ? need(a.target, 'target') : 0, changing: need(a.changing, 'changing'), nonNegative: a.nonNegative,
      constraints: (a.constraints ?? []).map((c) => { const kind = kinds[c.relation]; return kind > 3 ? { lhs: c.cells, kind } : { lhs: c.cells, kind, rhs: String(need(c.value, 'value of the constraint')) } }),
      options: { ...base.options, ...a.options, engine: a.method }
    }
  }
  const r = cmd.solveNow(wb, s.id, model, a.maxSeconds)
  const write = a.keep && !!r.feasible
  let sheets: string[] = []
  if (r.feasible && (a.keep || a.reports?.length || a.scenario)) sheets = commit(() => {
    const ids = cmd.finishSolver(wb, { keep: a.keep, reports: a.reports, scenario: a.scenario }, opts)
    cmd.setSolverModel(wb, s.id, model, opts)
    return ids
  })
  else cmd.cancelSolver(wb)
  return {
    message: r.message + (r.feasible ? '' : ' Nothing was changed.'), code: r.code, feasible: !!r.feasible, written: write, objective: r.objective && { cell: r.objective.cell, name: r.objective.name, before: plain(r.objective.before), after: plain(r.objective.after) },
    cells: (r.cells ?? []).slice(0, 200).map((c) => ({ cell: c.cell, name: c.name, before: plain(c.before), after: c.after })), seconds: Math.round(r.seconds * 100) / 100, ...(sheets.length ? { reports: sheets.map((id) => nameOf(ctx, id)) } : {})
  }
}

export function forecastTool(ctx: ToolContext, a: Args<'forecast_sheet'>, commit: Commit): ToolResult {
  const wb = ctx.wb, s = sheetFor(ctx, a.sheet)
  let setup: cmd.ForecastSetup
  if (a.timeline || a.values) setup = cmd.forecastFacts(wb, s.id, need(a.timeline, 'timeline'), need(a.values, 'values'))
  else { const p = cmd.onePlace(wb, s.id, need(a.range, 'range, or timeline and values,')); setup = cmd.forecastSetup(wb, p.sheetId, p.range) }
  const time = (v: string | number | undefined, what: string): number | undefined => {
    if (v === undefined || typeof v === 'number') return v
    const n = cmd.scenarioValue(wb, s.id, v)
    if (typeof n !== 'number') throw new Error(`${what}: "${v}" is not a date or number.`)
    return n
  }
  const id = commit(() => cmd.createForecastSheet(wb, s.id, {
    timeline: setup.timeline, values: setup.values, end: time(a.end, 'end'), start: time(a.start, 'start'), confidence: a.confidence, season: a.seasonality === undefined ? 'auto' : a.seasonality, missing: a.missing,
    aggregate: a.duplicates === undefined ? undefined : cmd.FORECAST_AGGREGATES.findIndex((x) => x.toLowerCase() === a.duplicates), statistics: a.statistics, chart: a.chart
  }, opts))
  const made = wb.getSheet(id)!
  return { message: 'Created forecast sheet', sheet: made.name, table: formatRange(made.props.tables[0].range), seasonality: a.seasonality ?? setup.season }
}

export function consolidateTool(ctx: ToolContext, a: Args<'consolidate'>, commit: Commit): ToolResult {
  const s = sheetFor(ctx, a.sheet), at = oneCell(ctx, s.id, a.at, 'at')
  const r = commit(() => cmd.consolidate(ctx.wb, at.sheetId, at, { fn: a.function, refs: a.sources, topLabels: a.topLabels, leftLabels: a.leftLabels, link: a.links, onlyEmpty: !a.overwrite }, opts))
  return { message: 'Consolidated', range: where(ctx, at.sheetId, r) }
}

export function analysisTool(ctx: ToolContext, a: Args<'analysis_tool'>, commit: Commit): ToolResult {
  const { sheet, ...r } = a, s = sheetFor(ctx, sheet)
  try {
    const out = commit(() => cmd.runAnalysis(ctx.wb, s.id, { ...r, ...(a.tool === 'descriptive' && a.summary === undefined ? { summary: true } : {}) }, opts))
    return { message: cmd.ANALYSIS_TOOLS.find((t) => t.id === a.tool)!.label, range: where(ctx, out.sheetId, out.range) }
  } catch (e) {
    if (cmd.isOutputInUse(e)) throw new Error(`${(e as Error).message} Ask the user, then use overwrite: true, or choose another place.`)
    throw e
  }
}

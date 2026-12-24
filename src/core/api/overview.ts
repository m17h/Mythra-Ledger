/**
 * What is in this workbook, for Claude's get_workbook_overview: every kind of thing a user can have
 * put into it, by name or number, so that Claude knows which tool shows the rest. What is absent is
 * left out: the overview is read often and has to stay short.
 */
import { dataTables, paneLines, queryTable } from '../commands'
import { showLinks } from '../links'
import { US, userRegion } from '../locale/region'
import { formatRange, type RangeAddress } from '../model/address'
import { hasPassword } from '../model/protection'
import type { Sheet } from '../model/sheet'
import { findTable } from '../model/tables'
import { connectedPivots, slicerCache, slicerTitle } from '../slicers/state'
import { isError, type RowColGroup } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { ToolResult } from './index'
import { lockInfo, shownTables } from './protectionTool'

/** Cells looked at for the number of formulas and errors, in the whole workbook. */
const SCAN = 300_000
const MANY = 100

/** `v` under this name, unless there is nothing to say. */
const some = (name: string, v: unknown): ToolResult => (v === undefined || v === null || v === false || v === 0 || (Array.isArray(v) && !v.length) ? {} : { [name]: Array.isArray(v) && v.length > MANY ? [...v.slice(0, MANY), `and ${v.length - MANY} more`] : v })
const at = (r: RangeAddress): string => formatRange(r)
const levels = (g: readonly RowColGroup[]): number => g.reduce((n, x) => Math.max(n, x.level), 0)

function sheetOverview(wb: Workbook, s: Sheet, counted: boolean): ToolResult {
  const p = s.props, used = s.usedRange(), hide = !!p.protection?.enabled, count = { formulas: 0, errors: 0 }, kinds = new Map<string, number>()
  if (counted) s.cells.forEach((c) => { if (c.formula !== undefined) count.formulas++; if (isError(c.value)) count.errors++ })
  const slicers = (p.shapes ?? []).filter((x) => x.slicer)
  for (const x of p.shapes ?? []) if (!x.slicer) { const kind = x.kind === 'control' ? x.control?.type ?? 'control' : x.kind; kinds.set(kind, (kinds.get(kind) ?? 0) + 1) }
  const filter = p.autoFilter ?? p.advancedFilter
  return {
    id: s.id, name: s.name, hidden: p.hidden ?? false, usedRange: used ? at(used) : null, ...some('chartSheet', p.chartSheet), ...some('formulas', count.formulas), ...some('errors', count.errors), ...lockInfo(s),
    ...some('tables', shownTables(wb, s)),
    ...some('charts', p.charts.map((c) => ({ id: c.id, ...some('name', c.name), type: c.type, ...some('title', c.title) }))),
    ...some('pivots', (p.pivots ?? []).map((v) => ({ id: v.id, name: v.name, source: `${wb.getSheet(v.source.sheetId)?.name ?? '?'}!${at(v.source.range)}`, report: v.output ? at(v.output) : null }))),
    ...some('pictures', p.images.length), ...(kinds.size ? { shapes: Object.fromEntries(kinds) } : {}), 
    ...some('slicers', slicers.map((x) => {
      const c = slicerCache(wb, x.slicer!.cache), table = c?.table === undefined ? undefined : findTable(wb, c.table)?.table.name
      return { name: x.name, ...(c?.kind === 'timeline' ? { timeline: true } : {}), ...(c ? { field: slicerTitle(wb, c), ...(table ? { table } : { pivots: connectedPivots(wb, c).map((v) => v.pivot.name) }) } : { off: true }) }
    })), ...some('comments', s.comments.size), ...some('sparklines', p.sparklines?.length),
    ...some('dataTables', dataTables(wb, s.id).map((t) => at(t.range))), ...some('scenarios', (p.scenarios ?? []).filter((x) => !(hide && x.hidden)).map((x) => x.name)),
    ...(filter ? { filter: `${p.autoFilter ? 'AutoFilter' : 'advanced filter'} on ${at(filter.range)}` } : {}),
    ...(p.rowGroups.length || p.colGroups.length ? { outline: { ...some('rowLevels', levels(p.rowGroups)), ...some('columnLevels', levels(p.colGroups)), ...some('symbolsHidden', p.hideOutline) } } : {}),
    ...some('conditionalFormats', p.conditionalFormats.length), ...some('dataValidations', p.dataValidations.length), ...some('merges', p.merges.map(at)), ...some('layout', p.view), ...some('freeze', p.freeze), ...(p.split ? { split: (({ rows, cols }) => ({ rows, cols }))(paneLines(s, p.split, p)) } : {}),
    ...(p.print?.printArea ? { printArea: [p.print.printArea, ...(p.print.extraPrintAreas ?? [])].map(at).join(',') } : {})
  }
}

export function workbookOverview(wb: Workbook): ToolResult {
  const p = wb.props, all = wb.sheets.reduce((n, s) => n + s.cells.size, 0)
  return {
    names: wb.names.filter((n) => !n.hidden).map((n) => ({ ...n, formula: showLinks(wb.links, n.formula) })),
    ...some('structureProtected', p.protection?.structure && (hasPassword(p.protection) ? 'with a password' : true)), ...some('markedAsFinal', p.final),
    ...(p.calcMode === 'automatic' ? {} : { calculation: p.calcMode === 'manual' ? 'manual' : 'automatic except data tables' }), ...some('iterativeCalculation', p.iterativeCalc?.enabled),
    ...some('theme', p.theme?.name), ...some('ownCellStyles', (p.cellStyles ?? []).filter((x) => x.builtinId === undefined && !x.hidden).map((x) => x.name)),
    ...some('ownTableStyles', (p.tableStyles ?? []).filter((x) => x.table).map((x) => x.name)), ...some('ownPivotStyles', (p.tableStyles ?? []).filter((x) => x.pivot).map((x) => x.name)),
    ...some('queries', (p.queries ?? []).map((q) => { const t = queryTable(wb, q); return { name: q.name, ...(t ? { table: t.table.name } : { connectionOnly: true }) } })),
    ...some('links', wb.links.map((l) => l.path)), ...some('actions', (p.actions ?? []).map((a) => a.name)), ...some('customViews', (p.customViews ?? []).map((v) => v.name)),
    ...(userRegion() === US ? {} : { userRegion: `${userRegion().tag}: the user sees and types numbers, dates and formulas like that; the tools take and give the US form` }),
    sheets: wb.sheets.map((s) => sheetOverview(wb, s, all <= SCAN))
  }
}

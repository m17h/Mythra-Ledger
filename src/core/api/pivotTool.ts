/** Claude's PivotTable tool: a thin wrapper over the commands the ribbon and the Fields pane use. */
import * as cmd from '../commands'
import type { PivotEdit } from '../commands'
import { parseInput } from '../commands/input'
import { formatRange } from '../model/address'
import { findTable, tableAt } from '../model/tables'
import { isModern } from '../pivot/getPivotData'
import { newPivotStyle, pivotStyle } from '../pivot/styles'
import type { PivotAxisField, PivotDef, PivotFilterField, PivotLabelFilter } from '../pivot/types'
import { need, target, type ToolContext, type ToolResult } from './index'
import type { pivotRegistry } from './pivotSchemas'

const opts = { origin: 'claude' as const }
type PivotArgs = ReturnType<typeof pivotRegistry.pivot_table.schema.parse>
type AxisArg = Exclude<NonNullable<PivotArgs['rows']>[number], string>
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()
/** Most items a field lists in one answer. */
const ITEM_CAP = 200

/** "2024-03-14" as the serial number a date is stored as. */
function serial(v: string | number): number {
  const n = typeof v === 'number' ? v : parseInput(v).value
  if (typeof n !== 'number') throw new Error(`Not a date or number: ${v}`)
  return n
}
function axisField<T extends Partial<AxisArg>>(x: T): Omit<T, 'labelFilter'> & { labelFilter?: PivotLabelFilter } {
  const f = x.labelFilter
  if (!f?.date || f.op === 'period') return x as never
  return { ...x, labelFilter: { ...f, value: serial(f.value), ...(f.value2 === undefined ? {} : { value2: serial(f.value2) }) } }
}

export function pivotTool(ctx: ToolContext, a: PivotArgs): ToolResult {
  const wb = ctx.wb
  const sourceText = (p: PivotDef) => {
    if (p.source.table !== undefined) return findTable(wb, p.source.table)?.table.name ?? null
    return p.source.name ?? `${wb.getSheet(p.source.sheetId)?.name ?? '?'}!${formatRange(p.source.range)}`
  }
  const describe = (sheetId: string, p: PivotDef) => ({
    id: p.id, name: p.name, sheet: wb.getSheet(sheetId)?.name, source: sourceText(p), report: p.output ? formatRange(p.output) : null,
    ...(p.readOnly ? { readOnly: p.readOnly } : {}),
    rows: p.rows, cols: p.cols, values: p.values, filters: p.filters, layout: p.layout ?? 'compact',
    ...Object.fromEntries((['valuesOn', 'valuesAt', 'style', 'groups', 'calcFields', 'calcItems', 'options'] as const).filter((k) => p[k] !== undefined).map((k) => [k, p[k]]))
  })
  /** A table or defined name, else a range (a range that is a whole table follows that table). */
  const source = (text: string): PivotDef['source'] => {
    const name = text.trim().replace(/^=/, '')
    const hit = findTable(wb, name)
    if (hit) return { sheetId: hit.sheet.id, range: hit.table.range, table: hit.table.id }
    if (wb.names.some((n) => same(n.name, name))) {
      const src = cmd.resolvePivotSource(wb, { sheetId: ctx.activeSheetId, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, name })
      if (src.broken) throw new Error(`The name ${name} does not refer to a range.`)
      return src
    }
    const { s, r } = target(ctx, text)
    const t = tableAt(s, r.start.row, r.start.col)
    return t && t.headerRow && formatRange(t.range) === formatRange(r) ? { sheetId: s.id, range: r, table: t.id } : { sheetId: s.id, range: r }
  }
  const axis = (xs: PivotArgs['rows']): PivotAxisField[] | undefined => xs?.map((x) => (typeof x === 'string' ? { field: x } : axisField(x)))
  const isCalc = (def: PivotDef, field: string) => !!def.calcFields?.some((c) => same(c.name, field)) || !!a.edits?.some((e) => e.op === 'calcField' && same(e.name, field))
  /** Everything given besides `edits`, as a change of `def`. */
  const settings = (def: PivotDef): Partial<PivotDef> => {
    const out: Partial<PivotDef> = {}
    if (a.source !== undefined && a.action === 'update') out.source = source(a.source)
    const now = { ...def, ...out }
    if (a.rows) out.rows = axis(a.rows)
    if (a.cols) out.cols = axis(a.cols)
    if (a.filters) out.filters = a.filters.map((x): PivotFilterField => (typeof x === 'string' ? { field: x } : x))
    if (a.values) out.values = a.values.map((x) => { const v = typeof x === 'string' ? { field: x } : x; return { ...v, agg: v.agg ?? (isCalc(def, v.field) ? 'sum' : cmd.suggestValueField(wb, now, v.field).agg) } })
    for (const k of ['layout', 'subtotals', 'rowGrandTotals', 'colGrandTotals', 'autoRefresh', 'valuesOn', 'valuesAt'] as const) if (a[k] !== undefined) (out as Record<string, unknown>)[k] = a[k]
    if (a.style !== undefined) {
      if (a.style && !pivotStyle(a.style, undefined, wb.props.tableStyles)) throw new Error(`Unknown PivotTable style "${a.style}". Use PivotStyleLight1-28, PivotStyleMedium1-28, PivotStyleDark1-28 or null.`)
      out.style = a.style ?? ''
    }
    if (a.styleOptions) out.styleOptions = { ...def.styleOptions, ...a.styleOptions }
    if (a.options) out.options = { ...def.options, ...a.options }
    if (a.newName !== undefined || (a.name && a.action === 'update')) out.name = a.newName ?? a.name
    return out
  }
  const edits = (a.edits ?? []).map((e): PivotEdit => {
    if (e.op === 'group') return { ...e, start: e.start === undefined ? undefined : serial(e.start), end: e.end === undefined ? undefined : serial(e.end) }
    return e.op === 'field' ? { ...e, patch: axisField(e.patch) } : e
  })
  const find = () => {
    const key = a.id ?? a.name
    if (!key) throw new Error('id or name is required')
    const hit = cmd.findPivot(wb, key)
    if (!hit) throw new Error(`PivotTable not found: ${key}. Use action "list".`)
    return hit
  }
  const change = (sheetId: string, def: PivotDef) => {
    const look = isModern(def) ? {} : { style: newPivotStyle(wb) }
    const patch = settings(def)
    const all: PivotEdit[] = [{ op: 'set', patch: { ...look, ...patch } }, ...edits]
    // A refresh leaves out fields that are gone; a name given here must exist.
    const fields = cmd.pivotFields(wb, def.readOnly ? def : cmd.applyPivotEdits(wb, def, all))
    for (const f of [...(patch.rows ?? []), ...(patch.cols ?? []), ...(patch.filters ?? []), ...(patch.values ?? [])]) {
      if (!def.readOnly && !fields.some((x) => same(x.name, f.field))) throw new Error(`“${f.field}” is not in the PivotTable source. Fields: ${fields.map((x) => x.name).join(', ')}`)
    }
    return cmd.editPivot(wb, sheetId, def.id, all, { ...opts, force: a.overwrite })
  }
  const place = () => {
    const dest = a.destination?.trim() ?? 'new'
    if (dest.toLowerCase() === 'new') return { newSheet: true }
    const { s, r } = target(ctx, dest)
    return { sheetId: s.id, location: r.start }
  }
  try {
    switch (a.action) {
      case 'list': return { pivots: cmd.allPivots(wb).map((x) => describe(x.sheetId, x.pivot)) }
      case 'refresh_all': { const errors = cmd.refreshAllPivots(wb, { ...opts, force: a.overwrite }); return { message: Object.keys(errors).length ? 'Refreshed PivotTables; some were skipped (see errors). Ask the user before retrying with overwrite: true.' : 'Refreshed all PivotTables', errors } }
      case 'refresh': { const { sheetId, pivot } = find(); return { message: 'Refreshed PivotTable', ...describe(sheetId, cmd.refreshPivot(wb, sheetId, pivot.id, { ...opts, force: a.overwrite })) } }
      case 'delete': { const { sheetId, pivot } = find(); cmd.deletePivot(wb, sheetId, pivot.id, opts); return { message: `Deleted ${pivot.name}` } }
      case 'update': { const { sheetId, pivot } = find(); return { message: 'Updated PivotTable', ...describe(sheetId, change(sheetId, pivot)) } }
      case 'create': {
        const made = cmd.createPivot(wb, { source: source(need(a.source, 'source')), ...place(), name: a.name, style: newPivotStyle(wb), force: a.overwrite }, opts)
        const final = change(made.sheetId, made.pivot)
        return { message: `Created ${final.name}`, ...describe(made.sheetId, final) }
      }
      case 'fields': {
        const { sheetId, pivot } = find()
        if (pivot.readOnly) return describe(sheetId, pivot)
        return { fields: cmd.pivotFields(wb, pivot, a.itemsOf ?? []).map(({ items, ...f }) => (items ? { ...f, items: items.slice(0, ITEM_CAP).map((x) => x.label), ...(items.length > ITEM_CAP ? { itemCount: items.length } : {}) } : f)) }
      }
      case 'move': { const { sheetId, pivot } = find(); need(a.destination, 'destination'); const to = cmd.movePivot(wb, sheetId, pivot.id, place(), { ...opts, force: a.overwrite }); return { message: `Moved ${pivot.name}`, ...describe(to.sheetId, to.pivot) } }
      case 'details': { const { s, r } = target(ctx, need(a.cell, 'cell')); return { message: 'Listed the source rows on a new sheet', sheet: wb.getSheet(cmd.showPivotDetails(wb, s.id, r.start.row, r.start.col, opts))!.name } }
      case 'filter_pages': { const { sheetId, pivot } = find(); return { message: 'Created one sheet per item', sheets: cmd.showPivotPages(wb, sheetId, pivot.id, need(a.field, 'field'), opts).map((id) => wb.getSheet(id)!.name) } }
      case 'list_formulas': { const { sheetId, pivot } = find(); return { message: 'Listed the formulas on a new sheet', sheet: wb.getSheet(cmd.listPivotFormulas(wb, sheetId, pivot.id, opts))!.name } }
    }
  } catch (e) {
    if (e instanceof cmd.PivotError) throw new Error(e.message)
    throw e
  }
}

/**
 * PivotTable commands: create / update / refresh / delete. Each is one undo step and writes the
 * report as plain cells (bold headers and totals, Excel's light-blue PivotStyleLight16 colours)
 * with the definition stored in SheetProps.pivots of the report's sheet.
 */
import { formatRange, rangeContains, type CellAddress, type RangeAddress } from '../model/address'
import type { StructuralChange } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { Sheet } from '../model/sheet'
import { computePivot, defaultAggregation, isModern, PivotError, type PivotResult, type PivotSource } from '../pivot/compute'
import { areaOf, carryFilters, fieldFilter, fieldLabels, sameFilter, withFieldFilter, type FieldFilter } from '../pivot/fieldFilter'
import { sameName } from '../pivot/fields'
import { pivotAreas } from '../pivot/getPivotData'
import { readPivotSource, resolvePivotSource } from '../pivot/source'
import type { PivotDef } from '../pivot/types'
import type { CmdOpts } from './index'
import { conflictArea, dropLabelMerges, renderPivot as render, settlePivot } from './pivotRender'
import { releasePivotCharts } from './charts'
import { assertPermitted, permits, protectionOf } from '../model/protection'
import { connectedPivots, slicedFields, slicerCaches } from '../slicers/state'

export { PivotError } from '../pivot/compute'
export { PivotConflictError } from './pivotRender'
export { pivotAt } from '../pivot/getPivotData'
export { readPivotSource, resolvePivotSource } from '../pivot/source'

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'

export interface PivotLocation {
  sheetId: string
  pivot: PivotDef
}

/** All pivots in the workbook with the sheet holding each report. */
export function allPivots(wb: Workbook): PivotLocation[] {
  return wb.sheets.flatMap((s) => (s.props.pivots ?? []).map((pivot) => ({ sheetId: s.id, pivot })))
}

export function findPivot(wb: Workbook, idOrName: string): PivotLocation | null {
  const low = idOrName.toLowerCase()
  return allPivots(wb).find((x) => x.pivot.id === idOrName || x.pivot.name.toLowerCase() === low) ?? null
}

export function uniquePivotName(wb: Workbook): string {
  const used = new Set(allPivots(wb).map((p) => p.pivot.name.toLowerCase()))
  for (let i = 1; ; i++) if (!used.has(`pivottable${i}`)) return `PivotTable${i}`
}

/** Compute a definition's report without writing anything (for previews and the Fields pane). */
export function previewPivot(wb: Workbook, def: PivotDef): { source: PivotSource; result: PivotResult } {
  const source = readPivotSource(wb, def.source)
  return { source, result: computePivot(def, source) }
}

function inRange(r: RangeAddress | undefined, row: number, col: number): boolean {
  return !!r && row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col
}

/**
 * Cells a report would overwrite that hold data and are not part of its previous report.
 * Excel asks "There's already data in … Do you want to replace it?" for these.
 */
export function pivotConflicts(wb: Workbook, sheetId: string, def: PivotDef): RangeAddress | null {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return null
  try {
    const source = readPivotSource(wb, def.source)
    const settled = settlePivot(wb, def, source)
    const clash = conflictArea(sheet, settled, computePivot(settled, source), sheet.props.pivots?.find((p) => p.id === def.id) ?? def)
    return clash.pivot ?? clash.data ?? null
  } catch {
    return null
  }
}

function savePivot(wb: Workbook, sheetId: string, def: PivotDef): void {
  const sheet = wb.getSheet(sheetId)!
  const list = sheet.props.pivots ?? []
  const next = list.some((p) => p.id === def.id) ? list.map((p) => (p.id === def.id ? def : p)) : [...list, def]
  wb.setSheetProp(sheetId, 'pivots', next)
}

export interface CreatePivotInput {
  source: PivotDef['source']
  /** Destination: an existing sheet + top-left cell, or `newSheet` to add a sheet (report at A3). */
  sheetId?: string
  location?: CellAddress
  newSheet?: boolean
  name?: string
  rows?: PivotDef['rows']
  cols?: PivotDef['cols']
  values?: PivotDef['values']
  filters?: PivotDef['filters']
  layout?: PivotDef['layout']
  /** PivotTable style name ('' = none). Without it the report gets the fixed look of older versions. */
  style?: string
  /** Everything else a definition can hold. */
  more?: Partial<Omit<PivotDef, 'id' | 'name' | 'source' | 'location' | 'output' | 'cellIndex' | 'report' | 'native'>>
  /** Overwrite existing data in the report area. */
  force?: boolean
}

/** Insert › PivotTable. Returns the new pivot and the sheet it lives on. */
export function createPivot(wb: Workbook, input: CreatePivotInput, opts?: CmdOpts): PivotLocation {
  return wb.transact(opts?.label ?? 'Insert PivotTable', () => {
    // Validate the source first (throws before any change).
    readPivotSource(wb, input.source)
    let sheetId = input.sheetId
    let location = input.location ?? { row: 2, col: 0 }
    if (input.newSheet || !sheetId) {
      const base = 'Sheet'
      const names = new Set(wb.sheets.map((s) => s.name.toLowerCase()))
      let i = wb.sheets.length + 1
      while (names.has(`${base}${i}`.toLowerCase())) i++
      const sheet = new Sheet(newId('sheet'), `${base}${i}`)
      wb.insertSheet(sheet, Math.max(0, wb.sheetIndex(input.source.sheetId)))
      sheetId = sheet.id
      location = input.location ?? { row: 2, col: 0 }
    }
    const def: PivotDef = {
      ...input.more,
      id: newId('pivot'),
      name: input.name ?? uniquePivotName(wb),
      source: input.source,
      location,
      rows: input.rows ?? [],
      cols: input.cols ?? [],
      values: input.values ?? [],
      filters: input.filters ?? [],
      layout: input.layout ?? input.more?.layout
    }
    if (input.style !== undefined) def.style = input.style
    const written = render(wb, sheetId, def, !!input.force)
    savePivot(wb, sheetId, written)
    return { sheetId, pivot: written }
  }, o(opts))
}

/** What PivotTables on one cache have in common. */
const SHARED = ['source', 'groups', 'calcFields', 'calcItems'] as const

/** Write a report and its definition; the permission for PivotTables covers its locked cells. */
function write(wb: Workbook, sheetId: string, def: PivotDef, force: boolean): PivotDef {
  assertPermitted(wb, sheetId, 'allowPivotTables')
  return wb.unguarded(() => {
    const next = render(wb, sheetId, def, force)
    savePivot(wb, sheetId, next)
    return next
  })
}

/** Change a pivot's fields/options and re-render. `patch` is shallow-merged into the definition. */
export function updatePivot(wb: Workbook, sheetId: string, id: string, patch: Partial<Omit<PivotDef, 'id' | 'output'>>, opts?: CmdOpts & { force?: boolean }): PivotDef {
  const sheet = wb.getSheet(sheetId)
  const cur = sheet?.props.pivots?.find((p) => p.id === id)
  if (!cur) throw new PivotError('PivotTable not found.')
  return wb.transact(opts?.label ?? 'Change PivotTable', () => {
    const sliced = slicedFields(wb, id)
    let def: PivotDef = { ...cur, ...patch, id: cur.id, output: cur.output }
    // A field that changes places keeps its filter while a slicer shows it. "Clear All" clears it.
    const placed = 'rows' in patch || 'cols' in patch || 'filters' in patch
    if (placed && (sliced.length || cur.offReport?.length) && def.rows.length + def.cols.length + def.values.length + def.filters.length) def = carryFilters(cur, def, sliced, (f) => labelsOf(wb, def, f))
    const next = write(wb, sheetId, def, opts?.force ?? false)
    for (const field of new Set(sliced)) spreadFilter(wb, cur, next, field, opts?.force ?? false)
    // PivotTables on one cache have the same data, groups and calculated fields.
    const shared = SHARED.filter((k) => k in patch)
    if (cur.cache !== undefined && (shared.length || !Object.keys(patch).length)) {
      for (const p of allPivots(wb)) {
        if (p.pivot.id === id || p.pivot.cache !== cur.cache || p.pivot.readOnly) continue
        write(wb, p.sheetId, { ...p.pivot, ...Object.fromEntries(shared.map((k) => [k, next[k]])) }, opts?.force ?? false)
      }
    }
    return next
  }, o(opts))
}

/** Labels of a field; none when it is not in the data any more. */
function labelsOf(wb: Workbook, def: PivotDef, field: string): string[] {
  try { return fieldLabels(def, readPivotSource(wb, def.source), field) } catch (e) { if (e instanceof PivotError) return []; throw e }
}
/** One slicer, one filter: the other PivotTables its slicers are connected to follow a filter that changed in this one. */
function spreadFilter(wb: Workbook, was: PivotDef, now: PivotDef, field: string, force: boolean): void {
  let names: string[] | undefined
  const labels = () => (names ??= labelsOf(wb, now, field)), filter = fieldFilter(now, field, labels)
  if (sameFilter(fieldFilter(was, field, labels), filter)) return
  const done = new Set([now.id]), queue = [now.id]
  for (let id = queue.pop(); id !== undefined; id = queue.pop()) {
    for (const c of slicerCaches(wb)) {
      if (!c.pivots?.includes(id) || !sameName(c.field ?? '', field)) continue
      for (const { sheet, pivot } of connectedPivots(wb, c)) {
        if (done.has(pivot.id)) continue
        done.add(pivot.id)
        queue.push(pivot.id)
        if (pivot.readOnly || sameFilter(fieldFilter(pivot, field, labels), filter)) continue
        // A text filter has no place among report filters.
        const mine = areaOf(pivot, field) === 'filters' && filter.label && !filter.label.date ? { ...filter, label: undefined } : filter
        write(wb, sheet.id, withFieldFilter(pivot, field, mine, labels), force)
      }
    }
  }
}
/** Filter one field of a PivotTable, wherever it is (slicers, timelines). */
export function writePivotFilter(wb: Workbook, sheetId: string, id: string, field: string, filter: FieldFilter, force = false): PivotDef {
  const cur = wb.getSheet(sheetId)?.props.pivots?.find((p) => p.id === id)
  if (!cur) throw new PivotError('PivotTable not found.')
  const { rows, cols, filters, offReport } = withFieldFilter(cur, field, filter, () => labelsOf(wb, cur, field))
  return updatePivot(wb, sheetId, id, { rows, cols, filters, offReport }, { label: 'Filter', force })
}

/**
 * Re-read the source and rewrite the report. When the report grows over cells holding data this
 * throws PivotConflictError unless `force` (the user confirmed "replace contents").
 */
export function refreshPivot(wb: Workbook, sheetId: string, id: string, opts?: CmdOpts & { force?: boolean }): PivotDef {
  return updatePivot(wb, sheetId, id, {}, { ...opts, label: opts?.label ?? 'Refresh PivotTable', force: opts?.force ?? false })
}

/** Pivots whose refresh would overwrite cells holding data (the "replace contents?" prompt). */
export function refreshConflicts(wb: Workbook): (PivotLocation & { area: RangeAddress })[] {
  const out: (PivotLocation & { area: RangeAddress })[] = []
  for (const p of allPivots(wb)) {
    if (p.pivot.readOnly) continue
    const area = pivotConflicts(wb, p.sheetId, p.pivot)
    if (area) out.push({ ...p, area })
  }
  return out
}

/**
 * Data › Refresh All: every pivot in the workbook, one undo step. Returns error messages per pivot
 * name; a pivot that would overwrite data is skipped (and reported) unless `force`.
 */
export function refreshAllPivots(wb: Workbook, opts?: CmdOpts & { force?: boolean }): Record<string, string> {
  const errors: Record<string, string> = {}
  const all = allPivots(wb).filter((p) => !p.pivot.readOnly)
  if (!all.length) return errors
  wb.transact(opts?.label ?? 'Refresh All', () => {
    for (const { sheetId, pivot } of all) {
      try {
        write(wb, sheetId, pivot, opts?.force ?? false)
      } catch (e) {
        if (e instanceof PivotError) errors[pivot.name] = e.message
        else throw e
      }
    }
  }, o(opts))
  return errors
}

/**
 * Auto-refresh (PivotTable Options › Refresh on change): refresh `ids` as part of the undo step
 * identified by `token` (the source edit that triggered it), so one Undo reverts both. Never
 * overwrites data: a pivot that would grow over occupied cells is left as is and reported.
 */
export function autoRefreshPivots(wb: Workbook, token: object, ids: { sheetId: string; id: string }[]): Record<string, string> {
  const problems: Record<string, string> = {}
  const live = ids.filter(({ sheetId, id }) => permits(protectionOf(wb.getSheet(sheetId)), 'allowPivotTables') && wb.getSheet(sheetId)?.props.pivots?.some((p) => p.id === id))
  if (!live.length) return problems
  wb.transactInto(token, 'Refresh PivotTable', () => {
    for (const { sheetId, id } of live) {
      const pivot = wb.getSheet(sheetId)!.props.pivots!.find((p) => p.id === id)!
      try {
        savePivot(wb, sheetId, render(wb, sheetId, pivot, false))
      } catch (e) {
        if (e instanceof PivotError) problems[pivot.name] = e.message
        else throw e
      }
    }
  }, 'system')
  return problems
}

/** Copies of a sheet's pivots for a duplicated sheet: fresh ids and workbook-unique names. */
export function duplicatePivots(wb: Workbook, list: PivotDef[] | undefined): PivotDef[] | undefined {
  if (!list?.length) return list
  const used = new Set(allPivots(wb).map((p) => p.pivot.name.toLowerCase()))
  return list.map((p) => {
    let name = p.name
    for (let i = 2; used.has(name.toLowerCase()); i++) name = /\d+$/.test(p.name) ? p.name.replace(/\d+$/, '') + (Number(/\d+$/.exec(p.name)![0]) + i - 1) : `${p.name} ${i}`
    used.add(name.toLowerCase())
    const id = newId('pivot'), kept = wb.pivotData.get(p.id)
    if (kept) wb.pivotData.set(id, kept)
    return { ...JSON.parse(JSON.stringify(p)), id, name, ...(p.native ? { native: { ...p.native, copy: true } } : {}) } as PivotDef
  })
}

/** Deleting the source sheet leaves its pivots with an invalid reference (#REF!-style refresh error). */
export function breakPivotSources(wb: Workbook, deletedSheetId: string): void {
  for (const sheet of wb.sheets) {
    if (sheet.id === deletedSheetId) continue
    const list = sheet.props.pivots
    if (!list?.some((p) => p.source.sheetId === deletedSheetId && !p.source.broken)) continue
    wb.setSheetProp(sheet.id, 'pivots', list.map((p) => (p.source.sheetId === deletedSheetId ? { ...p, source: { ...p.source, broken: true } } : p)))
  }
}

/** Cut/move: a source range moved as a whole follows the cells, like Excel. */
export function adjustPivotsForMove(wb: Workbook, change: StructuralChange, moved: PivotDef[] = []): void {
  if (change.kind !== 'moveRange') return
  const within = (r: RangeAddress) => r.start.row >= change.from.start.row && r.end.row <= change.from.end.row && r.start.col >= change.from.start.col && r.end.col <= change.from.end.col
  const shift = (r: RangeAddress): RangeAddress => ({ start: { row: r.start.row + change.dRow, col: r.start.col + change.dCol }, end: { row: r.end.row + change.dRow, col: r.end.col + change.dCol } })
  // Reports moved as a whole stay PivotTables at their new place.
  if (moved.length) {
    const to = wb.getSheet(change.toSheetId)!
    wb.setSheetProp(to.id, 'pivots', [...(to.props.pivots ?? []), ...moved.map((p) => ({ ...p, location: { row: p.location.row + change.dRow, col: p.location.col + change.dCol }, output: shift(p.output!) }))])
  }
  for (const sheet of wb.sheets) {
    const list = sheet.props.pivots
    if (!list?.length) continue
    let changed = false
    const next = list.map((p) => {
      if (p.source.sheetId === change.sheetId && !p.source.broken && p.source.table === undefined && p.source.name === undefined && within(p.source.range)) {
        changed = true
        return { ...p, source: { ...p.source, sheetId: change.toSheetId, range: shift(p.source.range) } }
      }
      return p
    })
    if (changed) wb.setSheetProp(sheet.id, 'pivots', next)
  }
}

/** Take the pivots whose reports lie inside `range` off their sheet (their cells are the caller's). */
export function dropPivotsIn(wb: Workbook, sheetId: string, range: RangeAddress, moving = false): PivotDef[] {
  const list = wb.getSheet(sheetId)?.props.pivots ?? []
  const gone = list.filter((p) => isModern(p) && p.output && rangeContains(range, p.output.start) && rangeContains(range, p.output.end))
  // Moved reports keep their charts.
  if (!moving) releasePivotCharts(wb, gone)
  if (gone.length) wb.setSheetProp(sheetId, 'pivots', list.filter((p) => !gone.includes(p)))
  return gone
}

/** Delete a pivot: removes its definition and (by default) clears the report cells. */
export function deletePivot(wb: Workbook, sheetId: string, id: string, opts?: CmdOpts & { keepValues?: boolean }): void {
  const sheet = wb.getSheet(sheetId)
  const cur = sheet?.props.pivots?.find((p) => p.id === id)
  if (!sheet || !cur) throw new PivotError('PivotTable not found.')
  wb.transact(opts?.label ?? 'Delete PivotTable', () => {
    assertPermitted(wb, sheetId, 'allowPivotTables')
    wb.unguarded(() => {
    releasePivotCharts(wb, [cur], opts?.keepValues)
    if (!opts?.keepValues) dropLabelMerges(wb, sheet, cur)
    if (!opts?.keepValues) for (const area of isModern(cur) ? pivotAreas(cur) : cur.output ? [cur.output] : []) for (const [addr] of [...sheet.cellsInRange(area)]) wb.setCell(sheetId, addr.row, addr.col, undefined)
    wb.setSheetProp(sheetId, 'pivots', (sheet.props.pivots ?? []).filter((p) => p.id !== id))
    })
  }, o(opts))
}

/** A value field for `field` with the aggregation Excel would pick (Sum for numbers, else Count). */
export function suggestValueField(wb: Workbook, def: PivotDef, field: string): PivotDef['values'][number] {
  const source = readPivotSource(wb, def.source)
  return { field, agg: defaultAggregation(source, field) }
}

/** Pivots (with autoRefresh) whose source intersects changed cells on `sheetId`. */
export function pivotsReading(wb: Workbook, sheetId: string, cells: Iterable<CellAddress>): PivotLocation[] {
  const list = allPivots(wb).filter((p) => resolvePivotSource(wb, p.pivot.source).sheetId === sheetId)
  if (!list.length) return []
  const pts = [...cells]
  return list.filter(({ pivot }) => {
    const r = resolvePivotSource(wb, pivot.source).range
    // Changes inside the report itself never trigger a refresh of that report.
    return pts.some((a) => a.row >= r.start.row && a.row <= r.end.row && a.col >= r.start.col && a.col <= r.end.col && !inRange(pivot.output, a.row, a.col))
  })
}

/**
 * Keep pivot sources and report locations in step with inserted/deleted rows/columns.
 * Called from the structural commands (inside their transaction).
 */
export function adjustPivotsForBand(wb: Workbook, change: StructuralChange, adjust: (r: RangeAddress) => RangeAddress | null): void {
  if (change.kind !== 'insertRows' && change.kind !== 'deleteRows' && change.kind !== 'insertCols' && change.kind !== 'deleteCols') return
  for (const sheet of wb.sheets) {
    const list = sheet.props.pivots
    if (!list?.length) continue
    let changed = false
    // Lines holding a whole report were deleted: the PivotTable is gone with them.
    const next = list.filter((p) => !(sheet.id === change.sheetId && isModern(p) && p.output && !adjust(p.output))).map((p) => {
      let q = p
      if (p.source.sheetId === change.sheetId && !p.source.broken && p.source.table === undefined && p.source.name === undefined) {
        const range = adjust(p.source.range)
        if (!range) q = { ...q, source: { ...q.source, broken: true } }
        else if (formatRange(range) !== formatRange(p.source.range)) q = { ...q, source: { ...q.source, range } }
      }
      if (sheet.id === change.sheetId) {
        const loc = adjust({ start: p.location, end: p.location })
        const out = p.output ? adjust(p.output) : undefined
        if (loc && (loc.start.row !== p.location.row || loc.start.col !== p.location.col)) q = { ...q, location: loc.start }
        if (out !== undefined && (out === null || formatRange(out) !== formatRange(p.output!))) q = { ...q, output: out ?? undefined }
      }
      if (q !== p) changed = true
      return q
    })
    if (next.length !== list.length) changed = true
    if (changed) wb.setSheetProp(sheet.id, 'pivots', next)
  }
}

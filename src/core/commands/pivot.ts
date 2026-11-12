/**
 * PivotTable commands: create / update / refresh / delete. Each is one undo step and writes the
 * report as plain cells (bold headers and totals, Excel's light-blue PivotStyleLight16 colours)
 * with the definition stored in SheetProps.pivots of the report's sheet.
 */
import { MAX_COLS, MAX_ROWS, formatRange, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import type { CellStyle, CellValue, StructuralChange } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { Sheet } from '../model/sheet'
import { computePivot, defaultAggregation, PivotError, type PivotResult, type PivotSource } from '../pivot/compute'
import type { PivotDef } from '../pivot/types'
import type { CmdOpts } from './index'

export { PivotError } from '../pivot/compute'

/** The report would overwrite cells that hold data; retry with `force` after the user confirms. */
export class PivotConflictError extends PivotError {
  constructor(readonly pivotName: string, readonly area: RangeAddress) {
    super(`There’s already data in ${formatRange(area)}. Do you want to replace it?`)
  }
}

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'

const HEADER_FILL = '#DDEBF7'
const LINE = '#8EA9DB'

export interface PivotLocation {
  sheetId: string
  pivot: PivotDef
}

/** All pivots in the workbook with the sheet holding each report. */
export function allPivots(wb: Workbook): PivotLocation[] {
  return wb.sheets.flatMap((s) => (s.props.pivots ?? []).map((pivot) => ({ sheetId: s.id, pivot })))
}

/** The pivot whose report covers a cell (null when none). */
export function pivotAt(wb: Workbook, sheetId: string, row: number, col: number): PivotDef | null {
  const s = wb.getSheet(sheetId)
  for (const p of s?.props.pivots ?? []) {
    const r = p.output
    if (r && row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col) return p
  }
  return null
}

export function findPivot(wb: Workbook, idOrName: string): PivotLocation | null {
  const low = idOrName.toLowerCase()
  return allPivots(wb).find((x) => x.pivot.id === idOrName || x.pivot.name.toLowerCase() === low) ?? null
}

export function uniquePivotName(wb: Workbook): string {
  const used = new Set(allPivots(wb).map((p) => p.pivot.name.toLowerCase()))
  for (let i = 1; ; i++) if (!used.has(`pivottable${i}`)) return `PivotTable${i}`
}

/** Read a pivot source range: first row = field names (unique, non-blank), trailing blank rows dropped. */
export function readPivotSource(wb: Workbook, src: PivotDef['source']): PivotSource {
  if (src.broken) throw new PivotError('Reference isn’t valid: the PivotTable’s source data was deleted. Use Change Data Source.')
  const sheet = wb.getSheet(src.sheetId)
  if (!sheet) throw new PivotError('Reference isn’t valid: the source sheet no longer exists.')
  const used = sheet.usedRange()
  const r1 = src.range.start.row
  const c1 = src.range.start.col
  const c2 = Math.min(src.range.end.col, used ? used.end.col : c1)
  let r2 = Math.min(src.range.end.row, used ? used.end.row : r1)
  if (c2 < c1) throw new PivotError('Reference isn’t valid.')
  const value = (r: number, c: number): CellValue => sheet.getValue(r, c)
  // Whole-column sources stop at the last non-empty row.
  while (r2 > r1 && [...Array(c2 - c1 + 1).keys()].every((i) => { const v = value(r2, c1 + i); return v === null || v === '' })) r2--
  const headers: string[] = []
  const seen = new Map<string, number>()
  for (let c = c1; c <= c2; c++) {
    const h = value(r1, c)
    if (h === null || h === '') throw new PivotError('The PivotTable field name is not valid. To create a PivotTable report, you must use data that is organized as a list with labeled columns.')
    let name = typeof h === 'object' ? h.code : String(h)
    const k = name.toLowerCase()
    const n = (seen.get(k) ?? 0) + 1
    seen.set(k, n)
    if (n > 1) name = `${name}${n}`
    headers.push(name)
  }
  const rows: CellValue[][] = []
  for (let r = r1 + 1; r <= r2; r++) {
    const row: CellValue[] = []
    for (let c = c1; c <= c2; c++) row.push(value(r, c))
    rows.push(row)
  }
  return { headers, rows }
}

/** Compute a definition's report without writing anything (for previews and the Fields pane). */
export function previewPivot(wb: Workbook, def: PivotDef): { source: PivotSource; result: PivotResult } {
  const source = readPivotSource(wb, def.source)
  return { source, result: computePivot(def, source) }
}

function styleFor(wb: Workbook, info: PivotResult['info'][number][number]): number {
  if (!info) return 0
  const s: CellStyle = {}
  switch (info.role) {
    case 'caption':
    case 'header':
    case 'colLabel':
      s.font = { bold: true }
      s.fill = { color: HEADER_FILL }
      s.border = { bottom: { style: 'thin', color: LINE } }
      break
    case 'filterLabel':
      s.font = { bold: true }
      break
    case 'subtotalLabel':
    case 'subtotal':
      s.font = { bold: true }
      break
    case 'grandLabel':
    case 'grand':
      s.font = { bold: true }
      s.fill = { color: HEADER_FILL }
      s.border = { top: { style: 'thin', color: LINE } }
      break
  }
  if (info.indent) s.alignment = { horizontal: 'left', indent: info.indent }
  if (info.numberFormat) s.numberFormat = info.numberFormat
  return Object.keys(s).length ? wb.styles.intern(s) : 0
}

function reportRange(loc: CellAddress, res: PivotResult): RangeAddress {
  return { start: { ...loc }, end: { row: loc.row + Math.max(1, res.rows) - 1, col: loc.col + Math.max(1, res.cols) - 1 } }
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
  let res: PivotResult
  try {
    res = previewPivot(wb, def).result
  } catch {
    return null
  }
  const area = reportRange(def.location, res)
  for (const p of sheet.props.pivots ?? []) {
    if (p.id !== def.id && p.output && rangesIntersect(p.output, area)) return p.output
  }
  for (const [addr, cell] of sheet.cellsInRange(area)) {
    if (inRange(def.output, addr.row, addr.col)) continue
    if (cell.value !== null || cell.formula !== undefined) return area
  }
  return null
}

/** Write a report (inside a transaction): clears the previous output, writes cells and styles. */
function render(wb: Workbook, sheetId: string, def: PivotDef, force: boolean): PivotDef {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new PivotError('The PivotTable sheet no longer exists.')
  const source = readPivotSource(wb, def.source)
  const res = computePivot(def, source)
  const area = reportRange(def.location, res)
  if (area.end.row >= MAX_ROWS || area.end.col >= MAX_COLS) throw new PivotError('The PivotTable report does not fit on the sheet.')
  for (const p of sheet.props.pivots ?? []) {
    if (p.id !== def.id && p.output && rangesIntersect(p.output, area)) throw new PivotError('A PivotTable report cannot overlap another PivotTable report.')
  }
  if (!force) {
    // Every newly occupied cell is checked, on create and on each refresh/update.
    for (const [addr, cell] of sheet.cellsInRange(area)) {
      if (inRange(def.output, addr.row, addr.col)) continue
      if (cell.value !== null || cell.formula !== undefined) throw new PivotConflictError(def.name, area)
    }
  }
  // Clear the old report.
  if (def.output) for (const [addr] of [...sheet.cellsInRange(def.output)]) wb.setCell(sheetId, addr.row, addr.col, undefined)
  for (const [addr] of [...sheet.cellsInRange(area)]) wb.setCell(sheetId, addr.row, addr.col, undefined)
  for (let r = 0; r < res.rows; r++) {
    for (let c = 0; c < res.cols; c++) {
      // A blank label is no cell (an empty-text cell would be data).
      const v = res.cells[r][c] === '' ? null : res.cells[r][c]
      const styleId = styleFor(wb, res.info[r][c])
      if (v === null && !styleId) continue
      wb.setCell(sheetId, def.location.row + r, def.location.col + c, styleId ? { value: v, styleId } : { value: v })
    }
  }
  // Approximate AutoFit for the report's columns (Excel autofits on update by default).
  for (let c = 0; c < res.cols; c++) {
    let chars = 0
    for (let r = 0; r < res.rows; r++) {
      const v = res.cells[r][c]
      if (v === null) continue
      const indent = res.info[r][c]?.indent ?? 0
      const len = typeof v === 'number' ? Math.min(12, String(Math.round(v * 100) / 100).length + 2) : String(typeof v === 'object' ? v.code : v).length
      chars = Math.max(chars, len + indent * 2)
    }
    const want = Math.min(320, Math.ceil(chars * 7 + 14))
    const col = def.location.col + c
    if (want > sheet.colWidth(col) && !sheet.hiddenCols.has(col)) wb.setColWidth(sheetId, col, want)
  }
  return { ...def, output: area, cellIndex: res.index }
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
      id: newId('pivot'),
      name: input.name ?? uniquePivotName(wb),
      source: input.source,
      location,
      rows: input.rows ?? [],
      cols: input.cols ?? [],
      values: input.values ?? [],
      filters: input.filters ?? [],
      layout: input.layout
    }
    const written = render(wb, sheetId, def, !!input.force)
    savePivot(wb, sheetId, written)
    return { sheetId, pivot: written }
  }, o(opts))
}

/** Change a pivot's fields/options and re-render. `patch` is shallow-merged into the definition. */
export function updatePivot(wb: Workbook, sheetId: string, id: string, patch: Partial<Omit<PivotDef, 'id' | 'output'>>, opts?: CmdOpts & { force?: boolean }): PivotDef {
  const sheet = wb.getSheet(sheetId)
  const cur = sheet?.props.pivots?.find((p) => p.id === id)
  if (!cur) throw new PivotError('PivotTable not found.')
  return wb.transact(opts?.label ?? 'Change PivotTable', () => {
    const next = render(wb, sheetId, { ...cur, ...patch, id: cur.id, output: cur.output }, opts?.force ?? false)
    savePivot(wb, sheetId, next)
    return next
  }, o(opts))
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
  const all = allPivots(wb)
  if (!all.length) return errors
  wb.transact(opts?.label ?? 'Refresh All', () => {
    for (const { sheetId, pivot } of all) {
      try {
        savePivot(wb, sheetId, render(wb, sheetId, pivot, opts?.force ?? false))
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
  const live = ids.filter(({ sheetId, id }) => wb.getSheet(sheetId)?.props.pivots?.some((p) => p.id === id))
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
    return { ...JSON.parse(JSON.stringify(p)), id: newId('pivot'), name } as PivotDef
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
export function adjustPivotsForMove(wb: Workbook, change: StructuralChange): void {
  if (change.kind !== 'moveRange') return
  const within = (r: RangeAddress) => r.start.row >= change.from.start.row && r.end.row <= change.from.end.row && r.start.col >= change.from.start.col && r.end.col <= change.from.end.col
  const shift = (r: RangeAddress): RangeAddress => ({ start: { row: r.start.row + change.dRow, col: r.start.col + change.dCol }, end: { row: r.end.row + change.dRow, col: r.end.col + change.dCol } })
  for (const sheet of wb.sheets) {
    const list = sheet.props.pivots
    if (!list?.length) continue
    let changed = false
    const next = list.map((p) => {
      if (p.source.sheetId === change.sheetId && !p.source.broken && within(p.source.range)) {
        changed = true
        return { ...p, source: { ...p.source, sheetId: change.toSheetId, range: shift(p.source.range) } }
      }
      return p
    })
    if (changed) wb.setSheetProp(sheet.id, 'pivots', next)
  }
}

/** Delete a pivot: removes its definition and (by default) clears the report cells. */
export function deletePivot(wb: Workbook, sheetId: string, id: string, opts?: CmdOpts & { keepValues?: boolean }): void {
  const sheet = wb.getSheet(sheetId)
  const cur = sheet?.props.pivots?.find((p) => p.id === id)
  if (!sheet || !cur) throw new PivotError('PivotTable not found.')
  wb.transact(opts?.label ?? 'Delete PivotTable', () => {
    if (cur.output && !opts?.keepValues) for (const [addr] of [...sheet.cellsInRange(cur.output)]) wb.setCell(sheetId, addr.row, addr.col, undefined)
    wb.setSheetProp(sheetId, 'pivots', (sheet.props.pivots ?? []).filter((p) => p.id !== id))
  }, o(opts))
}

/** A value field for `field` with the aggregation Excel would pick (Sum for numbers, else Count). */
export function suggestValueField(wb: Workbook, def: PivotDef, field: string): PivotDef['values'][number] {
  const source = readPivotSource(wb, def.source)
  return { field, agg: defaultAggregation(source, field) }
}

/** Pivots (with autoRefresh) whose source intersects changed cells on `sheetId`. */
export function pivotsReading(wb: Workbook, sheetId: string, cells: Iterable<CellAddress>): PivotLocation[] {
  const list = allPivots(wb).filter((p) => p.pivot.source.sheetId === sheetId)
  if (!list.length) return []
  const pts = [...cells]
  return list.filter(({ pivot }) => {
    const r = pivot.source.range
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
    const next = list.map((p) => {
      let q = p
      if (p.source.sheetId === change.sheetId && !p.source.broken) {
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
    if (changed) wb.setSheetProp(sheet.id, 'pivots', next)
  }
}

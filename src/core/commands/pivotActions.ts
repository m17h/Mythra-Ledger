/**
 * Everything done to a PivotTable besides creating, refreshing and deleting it: grouping,
 * calculated fields and items, item order, names and details, moving the report, and the sheets
 * made from it (details, one per filter item, the list of formulas). Each is one undo step.
 */
import { type CellAddress, type RangeAddress } from '../model/address'
import { formatValue } from '../format'
import { Sheet } from '../model/sheet'
import type { CellValue } from '../model/types'
import { assertUnprotected } from '../model/protection'
import { newId, type Workbook } from '../model/workbook'
import { computeReport, isModern, valueFieldName, type PivotCellInfo, type PivotLine, type PivotRole } from '../pivot/compute'
import * as edit from '../pivot/edit'
import { orderedItems, pivotFieldNames, PivotFields, sameName, type PivotSource } from '../pivot/fields'
import { pivotAreas, pivotAt } from '../pivot/getPivotData'
import { groupLimits } from '../pivot/groups'
import { PivotError, pivotItemText } from '../pivot/items'
import { readPivotSource, resolvePivotSource } from '../pivot/source'
import type { PivotAxisField, PivotCalcField, PivotCalcItem, PivotDef } from '../pivot/types'
import type { CmdOpts } from './index'
import { allPivots, createPivot, findPivot, pivotConflicts, updatePivot, type PivotLocation } from './pivot'
import { PART_OF_PIVOT } from './pivotGuard'
import { renderPivot } from './pivotRender'
import { createTable } from './tables'

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'

/** One change to a PivotTable (plain data, so it can travel to the document host). */
export type PivotEdit =
  | { op: 'set'; patch: Partial<Omit<PivotDef, 'id' | 'output'>> }
  | ({ op: 'group'; field: string } & edit.PivotGroupSpec)
  /** Group a date field as dropping it into the report does (nothing for other fields). */
  | { op: 'autoGroup'; field: string }
  | { op: 'groupItems'; field: string; items: string[]; name?: string }
  | { op: 'ungroup'; field: string; items?: string[] }
  | ({ op: 'calcField'; was?: string } & PivotCalcField)
  | { op: 'removeCalcField'; name: string }
  | ({ op: 'calcItem'; was?: string } & PivotCalcItem)
  | { op: 'removeCalcItem'; field: string; name: string }
  | { op: 'field'; field: string; patch: Partial<PivotAxisField> }
  /** Expand or collapse an item, or every item of the field. */
  | { op: 'expand'; field: string; open: boolean; item?: string }
  | { op: 'moveItem'; field: string; item: string; to: 'up' | 'down' | 'first' | 'last' | { before: string } | { after: string } }
  | { op: 'renameItem'; field: string; item: string; text: string }
  | { op: 'hideItems'; field: string; items: string[]; only?: boolean }
  | { op: 'clearFilters'; field?: string }
  /** Take every field out of the report. */
  | { op: 'clear' }
  | { op: 'rename'; name: string }

/** The definition after the edits, without writing anything. */
export function applyPivotEdits(wb: Workbook, def: PivotDef, edits: PivotEdit[]): PivotDef {
  let source: PivotSource | null = null
  let next = def
  const data = () => (source ??= readPivotSource(wb, next.source))
  for (const e of edits) {
    next = { ...next, ...patchOf(wb, next, e, data) }
    if (e.op === 'set' && e.patch.source) source = null
  }
  return next
}

function patchOf(wb: Workbook, def: PivotDef, e: PivotEdit, data: () => PivotSource): Partial<PivotDef> {
  switch (e.op) {
    case 'set': return e.patch
    case 'group': return edit.groupField(def, data!(), e.field, e)
    case 'autoGroup': return edit.autoGroup(def, data!(), e.field) ?? {}
    case 'groupItems': return edit.groupItems(def, data!(), e.field, e.items, e.name)
    case 'ungroup': return edit.ungroupField(def, e.field, e.items)
    case 'calcField': return edit.setCalcField(def, data!(), { name: e.name, formula: e.formula }, e.was)
    case 'removeCalcField': return edit.removeCalcField(def, e.name)
    case 'calcItem': return edit.setCalcItem(def, data!(), { field: e.field, name: e.name, formula: e.formula }, e.was)
    case 'removeCalcItem': return edit.removeCalcItem(def, e.field, e.name)
    case 'field': return edit.patchAxisField(def, e.field, e.patch)
    case 'expand': return edit.expandItems(def, data!(), e.field, e.open, e.item)
    case 'moveItem': return edit.moveItem(def, data!(), e.field, e.item, e.to)
    case 'renameItem': return edit.renameItem(def, data!(), e.field, e.item, e.text)
    case 'hideItems': return edit.hideItems(def, data!(), e.field, e.items, !!e.only)
    case 'clearFilters': return edit.clearFilters(def, e.field)
    case 'clear': return { rows: [], cols: [], values: [], filters: [], offReport: undefined, valuesOn: undefined, valuesAt: undefined }
    case 'rename': return { name: checkPivotName(wb, def.id, e.name) }
  }
}

function checkPivotName(wb: Workbook, id: string, name: string): string {
  const n = name.trim()
  if (!n) throw new PivotError('Type a name for the PivotTable.')
  if (n.length > 255) throw new PivotError('A PivotTable name can have up to 255 characters.')
  if (allPivots(wb).some((p) => p.pivot.id !== id && sameName(p.pivot.name, n))) throw new PivotError(`A PivotTable named “${n}” already exists.`)
  return n
}

const at = (wb: Workbook, sheetId: string, id: string): PivotDef => {
  const p = wb.getSheet(sheetId)?.props.pivots?.find((x) => x.id === id)
  if (!p) throw new PivotError('PivotTable not found.')
  return p
}

/** Apply one or more edits to a PivotTable and write its report again. */
export function editPivot(wb: Workbook, sheetId: string, id: string, edits: PivotEdit[], opts?: CmdOpts & { force?: boolean }): PivotDef {
  return wb.transact(opts?.label ?? 'Change PivotTable', () => writeEdits(wb, sheetId, id, edits, opts), o(opts))
}

function writeEdits(wb: Workbook, sheetId: string, id: string, edits: PivotEdit[], opts?: CmdOpts & { force?: boolean }): PivotDef {
  const cur = at(wb, sheetId, id)
  if (cur.readOnly) throw new PivotError(cur.readOnly)
  const next = applyPivotEdits(wb, cur, edits)
  const patch: Record<string, unknown> = {}
  for (const k of new Set([...Object.keys(cur), ...Object.keys(next)])) {
    const key = k as keyof PivotDef
    if (next[key] !== cur[key]) patch[k] = next[key]
  }
  // A name alone leaves the report (and hand-set widths) as it is.
  if (Object.keys(patch).length === 1 && 'name' in patch) {
    const def = { ...cur, name: next.name, ...(cur.native ? { native: { ...cur.native, edited: true } } : {}) }
    wb.setSheetProp(sheetId, 'pivots', wb.getSheet(sheetId)!.props.pivots!.map((p) => (p.id === id ? def : p)))
    return def
  }
  return updatePivot(wb, sheetId, id, patch as Partial<PivotDef>, opts)
}

/** Where a report's next version would overwrite data (see pivotConflicts). */
export const pivotEditConflicts = (wb: Workbook, sheetId: string, id: string, edits: PivotEdit[]): RangeAddress | null => pivotConflicts(wb, sheetId, applyPivotEdits(wb, at(wb, sheetId, id), edits))

// ---------------------------------------------------------------------------
// What is there: fields for the pane and dialogs, and what a report cell stands for
// ---------------------------------------------------------------------------

export interface PivotFieldInfo {
  name: string
  kind: 'source' | 'group' | 'calc'
  /** What its items are, which decides how it can be grouped. */
  type: 'text' | 'number' | 'date'
  /** Unit or kind of a grouped field. */
  by?: string
  /** Field it was grouped from. */
  base?: string
  formula?: string
  /** Only for the fields asked for: items in ascending order. */
  items?: { label: string; text: string; calc?: boolean }[]
}

/** Fields of a definition; `items` names the fields whose items are wanted too ('*' = all). */
export function pivotFields(wb: Workbook, def: Pick<PivotDef, 'source' | 'groups' | 'calcFields' | 'calcItems'>, items: string[] = []): PivotFieldInfo[] {
  const source = readPivotSource(wb, def.source)
  const all = new PivotFields(def, source)
  return pivotFieldNames(def, source).map((name): PivotFieldInfo => {
    const calc = def.calcFields?.find((c) => sameName(c.name, name))
    if (calc) return { name, kind: 'calc', type: 'number', formula: calc.formula }
    const g = def.groups?.find((x) => sameName(x.name, name))
    const out: PivotFieldInfo = { name, kind: g && !sameName(g.name, g.base) ? 'group' : 'source', type: g?.by === 'items' ? 'text' : edit.groupKind(def as PivotDef, source, name) }
    if (g) { out.by = g.by; out.base = g.base }
    if (items.includes('*') || items.some((x) => sameName(x, name))) {
      const data = all.get(name)
      out.items = orderedItems(data, { sort: undefined }, true).map((i) => {
        const x = data.items[i]
        return { label: x.label, text: pivotItemText(x.value, data.format), ...(x.calc === undefined ? {} : { calc: true }) }
      })
    }
    return out
  })
}

/** First and last value of a field, as the Grouping dialog shows them. */
export function pivotGroupLimits(wb: Workbook, def: PivotDef, field: string): { kind: 'date' | 'number' | 'text'; start: number; end: number; base: string } {
  const source = readPivotSource(wb, def.source)
  const base = edit.groupBase(def, field)
  const kind = edit.groupKind(def, source, base)
  if (kind === 'text') return { kind, start: 0, end: 0, base }
  const i = source.headers.findIndex((h) => sameName(h, base))
  return { kind, base, ...groupLimits(kind === 'date' ? { name: base, base, by: 'months' } : { name: base, base, by: 'number', step: 1 }, source.rows.map((r) => r[i] ?? null)) }
}

export interface PivotPlace {
  sheetId: string
  id: string
  role: PivotRole | 'empty'
  /** The axis (and level) of a label, or the filter area. */
  area?: 'rows' | 'cols' | 'filters'
  field?: string
  item?: string
  /** Shown text of the item when it differs from its label. */
  text?: string
  /** Value field index of a value or its caption. */
  value?: number
  /** This label's group can be opened (false) or closed (true). */
  open?: boolean
  /** Items the cell's row and column stand for, outermost first. */
  rowItems: { field: string; item: string }[]
  colItems: { field: string; item: string }[]
}

interface Read { def: PivotDef; info: PivotCellInfo | null; row: PivotLine | null; col: PivotLine | null; report: ReturnType<typeof computeReport> }

const STALE = 'The source data has changed since this PivotTable was last refreshed. Refresh it first.'

/** Recompute the report and find the cell in it; fails when the sheet shows an older state. */
function readCell(wb: Workbook, sheetId: string, row: number, col: number): Read | null {
  const def = pivotAt(wb, sheetId, row, col)
  if (!def) return null
  if (def.readOnly) throw new PivotError(def.readOnly)
  const report = computeReport(def, readPivotSource(wb, def.source))
  const { result, detail } = report
  const [r, c] = [row - def.location.row, col - def.location.col]
  const map = def.report
  if ((map && (map.rows !== result.report.rows || map.cols !== result.report.cols)) || (def.output && result.rows !== def.output.end.row - def.location.row + 1)) throw new PivotError(STALE)
  return {
    def, report, info: result.info[r]?.[c] ?? null,
    row: r >= result.bodyRow ? (detail.rows.lines[r - result.bodyRow] ?? null) : null,
    col: r >= result.report.filterRows && c >= detail.labelCols ? (detail.cols.lines[c - detail.labelCols] ?? null) : null
  }
}

/** What a report cell stands for (null outside reports). */
export function pivotCell(wb: Workbook, sheetId: string, row: number, col: number): PivotPlace | null {
  const hit = readCell(wb, sheetId, row, col)
  if (!hit) return null
  const { def, info, report } = hit
  const items = (line: PivotLine | null, axis: typeof report.detail.rows) => {
    if (!line) return []
    const levels = axis.levels.filter((l) => l.field)
    return line.path.map((code, i) => ({ field: levels[i].field!.field, item: levels[i].data!.items[code].label }))
  }
  const out: PivotPlace = { sheetId, id: def.id, role: info?.role ?? 'empty', rowItems: items(hit.row, report.detail.rows), colItems: items(hit.col, report.detail.cols) }
  if (!info) return out
  if (info.field !== undefined) {
    out.field = info.field
    out.area = info.role.startsWith('filter') ? 'filters' : def.rows.some((f) => sameName(f.field, info.field!)) ? 'rows' : 'cols'
  }
  if (info.item !== undefined && out.area !== 'filters') {
    out.item = info.item
    const shown = wb.getSheet(sheetId)!.getValue(row, col)
    if (info.role !== 'subtotalLabel' && shown !== info.item) out.text = def[out.area as 'rows'].find((f) => sameName(f.field, info.field!))?.captions?.[info.item] ?? pivotItemText(shown, info.numberFormat)
    const list = def[out.area as 'rows']
    const level = list.findIndex((f) => sameName(f.field, info.field!))
    if (level >= 0 && level < list.length - 1) out.open = !list[level].collapsed?.some((x) => sameName(x, info.item!))
  }
  if (info.value !== undefined) out.value = info.value
  else if ((info.role === 'header' || info.role === 'colLabel' || info.role === 'caption') && info.item === undefined) {
    // A value field's caption.
    const shown = wb.getSheet(sheetId)!.getValue(row, col)
    const v = def.values.findIndex((x) => valueFieldName(x) === shown)
    if (v >= 0) out.value = v
  } else if (info.item === undefined && hit.row && hit.row.value >= 0) out.value = hit.row.value
  return out
}

/** The items of the active label's field among the selected cells (for grouping, hiding, keeping). */
export function pivotItemsIn(wb: Workbook, sheetId: string, active: CellAddress, ranges: RangeAddress[]): { place: PivotPlace; items: string[] } | null {
  const place = pivotCell(wb, sheetId, active.row, active.col)
  if (!place?.field || place.item === undefined) return null
  const { def, report } = readCell(wb, sheetId, active.row, active.col)!
  const { info } = report.result
  const items = new Map([[place.item.toLowerCase(), place.item]])
  for (const g of ranges) {
    for (let r = Math.max(0, g.start.row - def.location.row); r <= Math.min(info.length - 1, g.end.row - def.location.row); r++) {
      for (let c = Math.max(0, g.start.col - def.location.col); c <= Math.min(info[r].length - 1, g.end.col - def.location.col); c++) {
        const i = info[r][c]
        if (i?.item !== undefined && sameName(i.field!, place.field)) items.set(i.item.toLowerCase(), i.item)
      }
    }
  }
  return { place, items: [...items.values()] }
}

/** The +/- button: open or close the group labelled in a cell. */
export function togglePivotItem(wb: Workbook, sheetId: string, row: number, col: number, opts?: CmdOpts & { force?: boolean }): PivotDef {
  return wb.transact(opts?.label ?? 'Expand/Collapse', () => {
    const place = pivotCell(wb, sheetId, row, col)
    if (!place || place.open === undefined || place.item === undefined) throw new PivotError('Select an item that has details to show or hide.')
    return editPivot(wb, sheetId, place.id, [{ op: 'expand', field: place.field!, item: place.item, open: !place.open }], opts)
  }, o(opts))
}

/** Typing over a label renames its item or field, over a value caption the value field. */
export function renamePivotCell(wb: Workbook, sheetId: string, row: number, col: number, text: string, opts?: CmdOpts): PivotDef {
  return wb.transact(opts?.label ?? 'Rename', () => rename(wb, sheetId, row, col, text, opts), o(opts))
}

function rename(wb: Workbook, sheetId: string, row: number, col: number, text: string, opts?: CmdOpts): PivotDef {
  const place = pivotCell(wb, sheetId, row, col)
  if (!place) throw new PivotError('PivotTable not found.')
  const def = at(wb, sheetId, place.id)
  const t = text.trim()
  const no = () => new PivotError(PART_OF_PIVOT)
  const now = wb.getSheet(sheetId)!.getCell(row, col)
  if (t === pivotItemText(now?.value ?? null) || (now?.styleId && t === pivotItemText(now.value, wb.styles.get(now.styleId).numberFormat))) return def
  if (place.role === 'subtotalLabel' && place.item !== undefined && wb.getSheet(sheetId)!.getValue(row, col) !== place.item && !/^[gc]/.test(rowCode(def, row))) throw no()
  if (place.item !== undefined && place.field) {
    // The name of another item: that one comes here, as in Excel.
    const other = pivotFields(wb, def, [place.field]).find((f) => sameName(f.name, place.field!))?.items?.find((x) => !sameName(x.label, place.item!) && (sameName(x.label, t) || sameName(x.text, t)))
    if (other) return editPivot(wb, sheetId, place.id, [{ op: 'moveItem', field: place.field, item: other.label, to: { before: place.item } }], opts)
    return editPivot(wb, sheetId, place.id, [{ op: 'renameItem', field: place.field, item: place.item, text: t }], { label: 'Rename item', ...opts })
  }
  if (!t) throw no()
  if (place.role === 'header' || place.role === 'colLabel' || place.role === 'caption') {
    if (place.value !== undefined) {
      const patch = edit.renameValue(def, readPivotSource(wb, def.source), place.value, t)
      return updatePivot(wb, sheetId, place.id, patch, { label: 'Rename field', ...opts })
    }
    const shown = wb.getSheet(sheetId)!.getValue(row, col)
    const c = col - def.location.col
    const compact = (def.layout ?? 'compact') === 'compact'
    if (compact && shown === (def.options?.rowCaption ?? 'Row Labels') && c === 0) return updatePivot(wb, sheetId, place.id, { options: { ...def.options, rowCaption: t } }, { label: 'Rename field', ...opts })
    if (compact && shown === (def.options?.colCaption ?? 'Column Labels')) return updatePivot(wb, sheetId, place.id, { options: { ...def.options, colCaption: t } }, { label: 'Rename field', ...opts })
    const area = (['rows', 'cols'] as const).find((a) => def[a].some((f) => (f.name ?? f.field).toLowerCase() === String(shown).toLowerCase()))
    if (area) return updatePivot(wb, sheetId, place.id, { [area]: def[area].map((f) => ((f.name ?? f.field).toLowerCase() === String(shown).toLowerCase() ? { ...f, name: t } : f)) }, { label: 'Rename field', ...opts })
  }
  if (place.role === 'filterLabel') return updatePivot(wb, sheetId, place.id, { filters: def.filters.map((f) => (sameName(f.field, place.field!) ? { ...f, name: t } : f)) }, { label: 'Rename field', ...opts })
  if (place.role === 'filterValue') {
    // Typing an item (or "(All)") selects it.
    if (/^\(all\)$/i.test(t)) return updatePivot(wb, sheetId, place.id, { filters: def.filters.map((f) => (sameName(f.field, place.field!) ? { ...f, selected: undefined } : f)) }, { label: 'Filter', ...opts })
    const hit = pivotFields(wb, def, [place.field!]).find((f) => sameName(f.name, place.field!))?.items?.find((x) => sameName(x.label, t) || sameName(x.text, t))
    if (!hit) throw new PivotError(`“${t}” is not an item of ${place.field}.`)
    return updatePivot(wb, sheetId, place.id, { filters: def.filters.map((f) => (sameName(f.field, place.field!) ? { ...f, selected: [hit.label] } : f)) }, { label: 'Filter', ...opts })
  }
  if (place.role === 'grandLabel' && def.values.length < 2) return updatePivot(wb, sheetId, place.id, { options: { ...def.options, grandTotalCaption: t } }, { label: 'Rename', ...opts })
  throw no()
}
const rowCode = (def: PivotDef, row: number) => def.report?.rows.slice((row - def.location.row - def.report.filterRows - def.report.headerRows) * 3) ?? ''

// ---------------------------------------------------------------------------
// New sheets and places
// ---------------------------------------------------------------------------

function freeSheetName(wb: Workbook, want?: string): string {
  const used = new Set(wb.sheets.map((s) => s.name.toLowerCase()))
  if (want !== undefined) {
    const clean = want.replace(/[\\/?*[\]:]/g, '_').replace(/^'|'$/g, '_').slice(0, 31) || '(blank)'
    for (let i = 1, name = clean; ; name = `${clean.slice(0, 31 - String(++i).length - 3)} (${i})`) if (!used.has(name.toLowerCase())) return name
  }
  for (let i = wb.sheets.length + 1; ; i++) if (!used.has(`sheet${i}`)) return `Sheet${i}`
}

function addSheetBefore(wb: Workbook, before: string, name?: string): Sheet {
  const sheet = new Sheet(newId('sheet'), freeSheetName(wb, name))
  wb.insertSheet(sheet, Math.max(0, wb.sheetIndex(before)))
  return sheet
}

/** Show Details: the source rows behind a value cell, as a table on a new sheet. Returns the sheet's id. */
export function showPivotDetails(wb: Workbook, sheetId: string, row: number, col: number, opts?: CmdOpts): string {
  const hit = readCell(wb, sheetId, row, col)
  if (!hit?.row || !hit.col || hit.info?.rowKey === undefined) throw new PivotError('Select a value of the PivotTable to show its details.')
  if (hit.def.options?.showDetails === false) throw new PivotError('Showing details is turned off in the PivotTable Options.')
  const calc = (line: PivotLine, axis: typeof hit.report.detail.rows) => {
    const levels = axis.levels.filter((l) => l.field)
    return line.path.some((code, i) => levels[i].data!.items[code].calc !== undefined)
  }
  if (calc(hit.row, hit.report.detail.rows) || calc(hit.col, hit.report.detail.cols)) throw new PivotError('Details cannot be shown for a calculated item.')
  const src = resolvePivotSource(wb, hit.def.source)
  const source = readPivotSource(wb, src)
  const list = hit.report.detail.records(hit.row, hit.col)
  const from = wb.getSheet(src.sheetId)!
  return wb.transact(opts?.label ?? 'Show Details', () => {
    const sheet = addSheetBefore(wb, sheetId)
    const width = source.headers.length
    source.headers.forEach((h, c) => wb.setCell(sheet.id, 0, c, { value: h }))
    // Dates and amounts keep their number formats, nothing else of the look.
    const styles = new Map<number, number>()
    list.forEach((r, i) => {
      for (let c = 0; c < width; c++) {
        const value = source.rows[r][c]
        if (value === null) continue
        const old = from.styleIdAt(src.range.start.row + 1 + r, src.range.start.col + c)
        let styleId = styles.get(old)
        if (styleId === undefined) {
          const numberFormat = old ? wb.styles.get(old).numberFormat : undefined
          styles.set(old, (styleId = numberFormat ? wb.styles.intern({ numberFormat }) : 0))
        }
        wb.setCell(sheet.id, i + 1, c, styleId ? { value, styleId } : { value })
      }
    })
    // Wide enough for the header and the first rows as they are shown.
    source.headers.forEach((h, c) => {
      let chars = h.length + 3
      for (let r = 0; r < Math.min(list.length, 200); r++) {
        const cell = sheet.getCell(r + 1, c)
        if (cell) chars = Math.max(chars, formatValue(cell.value, wb.styles.get(cell.styleId ?? 0).numberFormat ?? 'General').length + 1)
      }
      wb.setColWidth(sheet.id, c, Math.max(sheet.colWidth(c), Math.min(320, Math.ceil(chars * 7 + 7))))
    })
    createTable(wb, sheet.id, { start: { row: 0, col: 0 }, end: { row: Math.max(1, list.length), col: width - 1 } }, { origin: opts?.origin })
    return sheet.id
  }, o(opts))
}

/** Move PivotTable: to another place, or to a new sheet. */
export function movePivot(wb: Workbook, sheetId: string, id: string, to: { sheetId?: string; location?: CellAddress; newSheet?: boolean }, opts?: CmdOpts & { force?: boolean }): PivotLocation {
  const cur = at(wb, sheetId, id)
  if (cur.readOnly) throw new PivotError(cur.readOnly)
  return wb.transact(opts?.label ?? 'Move PivotTable', () => {
    const target = to.newSheet ? addSheetBefore(wb, sheetId).id : (to.sheetId ?? sheetId)
    if (!wb.getSheet(target)) throw new PivotError('The sheet to move to does not exist.')
    assertUnprotected(wb, sheetId)
    assertUnprotected(wb, target)
    const location = to.location ?? { row: cur.filters.length ? 0 : 2, col: 0 }
    const next = renderPivot(wb, target, { ...cur, location }, !!opts?.force, { sheetId, def: cur })
    if (target === sheetId) wb.setSheetProp(sheetId, 'pivots', wb.getSheet(sheetId)!.props.pivots!.map((p) => (p.id === id ? next : p)))
    else {
      wb.setSheetProp(sheetId, 'pivots', wb.getSheet(sheetId)!.props.pivots!.filter((p) => p.id !== id))
      wb.setSheetProp(target, 'pivots', [...(wb.getSheet(target)!.props.pivots ?? []), next])
    }
    return { sheetId: target, pivot: next }
  }, o(opts))
}

/** Show Report Filter Pages: a sheet with the same report for every item of a report filter. */
export function showPivotPages(wb: Workbook, sheetId: string, id: string, field: string, opts?: CmdOpts): string[] {
  const cur = at(wb, sheetId, id)
  if (cur.readOnly) throw new PivotError(cur.readOnly)
  const filter = cur.filters.find((f) => sameName(f.field, field))
  if (!filter) throw new PivotError(`“${field}” is not a report filter of this PivotTable.`)
  const items = pivotFields(wb, cur, [field]).find((f) => sameName(f.name, field))?.items ?? []
  const wanted = filter.selected ? items.filter((x) => filter.selected!.some((s) => sameName(s, x.label))) : items
  if (wanted.length > 200) throw new PivotError(`${field} has ${wanted.length} items. Filter pages can be made for up to 200 items.`)
  return wb.transact(opts?.label ?? 'Show Report Filter Pages', () => wanted.map((x) => {
    const sheet = addSheetBefore(wb, sheetId, x.text)
    const { id: _i, name: _n, source, location: _l, output: _o, cellIndex: _c, report: _r, native: _x, ...more } = cur
    createPivot(wb, { source, sheetId: sheet.id, location: { row: 0, col: 0 }, rows: cur.rows, cols: cur.cols, values: cur.values, filters: cur.filters.map((f) => (f === filter ? { ...f, selected: [x.label] } : f)), layout: cur.layout, more }, opts)
    return sheet.id
  }), o(opts))
}

/** List Formulas: the calculated fields and items of a PivotTable on a new sheet. */
export function listPivotFormulas(wb: Workbook, sheetId: string, id: string, opts?: CmdOpts): string {
  const cur = at(wb, sheetId, id)
  if (!cur.calcFields?.length && !cur.calcItems?.length) throw new PivotError('This PivotTable has no calculated fields or items.')
  return wb.transact(opts?.label ?? 'List Formulas', () => {
    const sheet = addSheetBefore(wb, sheetId)
    const bold = wb.styles.intern({ font: { bold: true } })
    let row = 0
    const put = (cells: CellValue[], styleId?: number) => { cells.forEach((value, c) => { if (value !== null) wb.setCell(sheet.id, row, c, styleId ? { value, styleId } : { value }) }); row++ }
    put(['Calculated Field'], bold)
    put(['Solve Order', 'Field', 'Formula'], bold)
    cur.calcFields?.forEach((c, i) => put([i + 1, c.name, `=${c.formula}`]))
    row++
    put(['Calculated Item'], bold)
    put(['Solve Order', 'Item', 'Formula'], bold)
    cur.calcItems?.forEach((c, i) => put([i + 1, c.name, `=${c.formula}`]))
    row++
    put([null, 'Note:', 'When a cell is updated by more than one formula, the value is set by the formula with the last solve order.'])
    wb.setColWidth(sheet.id, 0, 110)
    wb.setColWidth(sheet.id, 1, 140)
    wb.setColWidth(sheet.id, 2, 320)
    return sheet.id
  }, o(opts))
}

/** PivotTables whose data comes from the same place, for sharing groups and refreshing together. */
export function pivotsLike(wb: Workbook, idOrName: string): PivotLocation[] {
  const hit = findPivot(wb, idOrName)
  return hit?.pivot.cache === undefined ? (hit ? [hit] : []) : allPivots(wb).filter((p) => p.pivot.cache === hit.pivot.cache)
}

/** Cells of a pivot's report, for selecting and deleting it. */
export const pivotCells = (def: PivotDef): RangeAddress[] => (isModern(def) ? pivotAreas(def) : def.output ? [def.output] : [])

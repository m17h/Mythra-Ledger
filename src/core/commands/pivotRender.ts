/** Writes a PivotTable's report into its sheet. */
import { MAX_COLS, MAX_ROWS, formatRange, rangeContains, rangesIntersect, type RangeAddress } from '../model/address'
import { formatValue } from '../format'
import type { CellStyle, CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import { computePivot, isModern, PivotError, type PivotResult, type PivotSource } from '../pivot/compute'
import { pivotFieldNames, sameName } from '../pivot/fields'
import { pivotAreas } from '../pivot/getPivotData'
import { labelMerges } from '../pivot/mergeLabels'
import { readPivotSource, resolvePivotSource } from '../pivot/source'
import { rememberItems } from '../slicers/deleted'
import type { PivotDef } from '../pivot/types'

/** The report would overwrite cells that hold data; retry with `force` after the user confirms. */
export class PivotConflictError extends PivotError {
  constructor(readonly pivotName: string, readonly area: RangeAddress) {
    super(`There’s already data in ${formatRange(area)}. Do you want to replace it?`)
  }
}

const HEADER_FILL = '#DDEBF7'
const LINE = '#8EA9DB'

/** The look of reports without a style name: written into the cells (older versions of the app). */
function bakedStyle(info: NonNullable<PivotResult['info'][number][number]>): CellStyle {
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
  return s
}

const CENTERED = { horizontal: 'center', vertical: 'middle' } as const
const BUTTON = 'pivotButton="1"'

/** What the report itself puts on a cell; the PivotTable style is painted, not written. */
function ownStyle(info: NonNullable<PivotResult['info'][number][number]>, compact: boolean, centered: boolean): CellStyle {
  const s: CellStyle = {}
  if (centered) s.alignment = { ...CENTERED }
  else if (compact && info.indent !== undefined) s.alignment = info.indent ? { horizontal: 'left', indent: info.indent } : { horizontal: 'left' }
  if (info.numberFormat) s.numberFormat = info.numberFormat
  if (info.button) s.native = { xf: BUTTON }
  return s
}

/** Formatting the user (or the opened file) gave a report cell, without what the report put there. */
function userStyle(style: CellStyle, numberFormat: string | undefined, centered: boolean): CellStyle | null {
  const { alignment, native, ...rest } = style
  const out: CellStyle = { ...rest }
  if (out.numberFormat === numberFormat || out.numberFormat === 'General') delete out.numberFormat
  if (alignment) {
    const { horizontal, vertical, indent: _i, ...others } = alignment, own = centered && horizontal === CENTERED.horizontal && vertical === CENTERED.vertical
    const kept = own ? others : { ...others, ...(vertical ? { vertical } : {}), ...(horizontal && horizontal !== 'left' ? { horizontal } : {}) }
    if (Object.keys(kept).length) out.alignment = kept
  }
  if (native) {
    const xf = native.xf?.replace(BUTTON, '').trim()
    const { xf: _x, align: _a, ...others } = native
    const kept = { ...others, ...(xf ? { xf } : {}) }
    if (Object.keys(kept).length) out.native = kept
  }
  delete out.rich
  return Object.keys(out).length ? out : null
}

/** Names report cells by what they stand for, so formatting finds its place in the next report. */
function cellNames(def: PivotDef): (row: number, col: number) => string | null {
  const { report, cellIndex } = def
  if (!report || !cellIndex) return () => null
  const values = new Map<number, string>()
  const rows = new Map<number, string>()
  const cols = new Map<number, string>()
  for (const key in cellIndex) {
    const [r, c] = cellIndex[key]
    values.set(r * MAX_COLS + c, key)
    if (rows.has(r) && cols.has(c)) continue
    const [v, rk, ck] = key.split('|')
    if (!rows.has(r)) rows.set(r, def.valuesOn === 'rows' ? `${v}|${rk}` : rk)
    if (!cols.has(c)) cols.set(c, def.valuesOn === 'rows' ? ck : `${v}|${ck}`)
  }
  const top = report.filterRows + report.headerRows
  return (r, c) => {
    if (r < report.filterRows) {
      const f = report.filterCells.find((x) => x[0] === r && (x[1] === c || x[1] === c - 1))
      return f ? `f|${def.filters[f[2]]?.field.toLowerCase()}|${c - f[1]}` : null
    }
    if (r < top) return `h|${r - report.filterRows}|${c < report.labelCols ? `L${c}` : (cols.get(c) ?? `C${c}`)}`
    if (c < report.labelCols) return rows.has(r) ? `l|${c}|${report.rows[(r - top) * 3]}|${rows.get(r)}` : null
    return values.get(r * MAX_COLS + c) ?? null
  }
}

interface Carried { byName: Map<string, CellStyle>; byValue: Map<number, CellStyle> }

/** Collect the formatting of the present report. */
function carryFormats(wb: Workbook, sheet: Sheet, def: PivotDef): Carried | null {
  if (!def.output || !def.report || def.options?.keepFormat === false) return null
  const nameOf = cellNames(def)
  const byName = new Map<string, CellStyle>()
  const seen = new Map<number, { id: number; same: boolean }>()
  const users = new Map<string, CellStyle | null>()
  for (const area of pivotAreas(def)) {
    for (const [at, cell] of sheet.cellsInRange(area)) {
      const name = nameOf(at.row - def.location.row, at.col - def.location.col)
      if (!name) continue
      const v = /^\d+\|/.test(name) ? parseInt(name) : -1
      const id = cell.styleId ?? 0
      if (v >= 0) { const s = seen.get(v); if (!s) seen.set(v, { id, same: true }); else if (s.id !== id) s.same = false }
      if (!id) continue
      const format = v >= 0 ? def.values[v]?.numberFormat : undefined
      const key = `${id}|${format ?? ''}`
      let user = users.get(key)
      if (user === undefined) users.set(key, (user = userStyle(wb.styles.get(id) as CellStyle, format ?? (v >= 0 && def.values[v]?.showAs ? '0.00%' : undefined), !!def.options?.mergeLabels)))
      if (user) byName.set(name, user)
    }
  }
  // A look all numbers of a value field share is also that of the numbers to come.
  const byValue = new Map<number, CellStyle>()
  for (const [v, { id, same }] of seen) {
    if (!same || !id) continue
    const user = users.get(`${id}|${def.values[v]?.numberFormat ?? ''}`)
    if (user) byValue.set(v, user)
  }
  return byName.size ? { byName, byValue } : null
}

/** The definition without fields the source no longer has, as Excel drops them on refresh. */
export function settlePivot(wb: Workbook, def: PivotDef, source: PivotSource): PivotDef {
  if (!isModern(def)) return def
  const next: PivotDef = { ...def, source: resolvePivotSource(wb, def.source) }
  if (def.groups) {
    const known = [...source.headers]
    next.groups = def.groups.filter((g) => { const ok = known.some((n) => sameName(n, g.base)); if (ok) known.push(g.name); return ok })
    if (!next.groups.length) delete next.groups
  }
  const names = pivotFieldNames(next, source)
  const has = (f: { field: string }) => names.some((n) => sameName(n, f.field))
  for (const area of ['rows', 'cols', 'filters'] as const) next[area] = next[area].filter(has) as never
  next.values = def.values.filter(has)
  if (next.offReport) { next.offReport = next.offReport.filter(has); if (!next.offReport.length) delete next.offReport }
  if (next.calcItems) { next.calcItems = next.calcItems.filter(has); if (!next.calcItems.length) delete next.calcItems }
  const nv = next.values.length
  if (nv < 2) { delete next.valuesOn; delete next.valuesAt }
  else if (next.valuesAt !== undefined && next.valuesAt >= (next.valuesOn === 'rows' ? next.rows : next.cols).length) delete next.valuesAt
  const settle = (f: PivotDef['rows'][number]) => {
    const { sortByValue, valueFilter, ...rest } = f
    return (sortByValue && sortByValue.value >= nv) || (valueFilter && valueFilter.by >= nv)
      ? { ...rest, ...(sortByValue && sortByValue.value < nv ? { sortByValue } : {}), ...(valueFilter && valueFilter.by < nv ? { valueFilter } : {}) }
      : f
  }
  next.rows = next.rows.map(settle)
  next.cols = next.cols.map(settle)
  return next
}

/** The merged labels of a report go with it. */
export function dropLabelMerges(wb: Workbook, sheet: Sheet, def: PivotDef): void {
  if (!def.options?.mergeLabels || !isModern(def)) return
  const areas = pivotAreas(def), rest = sheet.props.merges.filter((m) => !areas.some((a) => rangeContains(a, m.start) && rangeContains(a, m.end)))
  if (rest.length !== sheet.props.merges.length) wb.setSheetProp(sheet.id, 'merges', rest)
}

/** Areas a report would take at the place of `def`. */
function newAreas(def: PivotDef, res: PivotResult): { areas: RangeAddress[]; output: RangeAddress } {
  const at = def.location
  const output = { start: { ...at }, end: { row: at.row + Math.max(1, res.rows) - 1, col: at.col + Math.max(1, res.cols) - 1 } }
  return { areas: isModern(def) ? pivotAreas({ location: at, output, report: res.report }) : [output], output }
}
const oldAreas = (def: PivotDef): RangeAddress[] => (isModern(def) ? pivotAreas(def) : def.output ? [def.output] : [])

/** Cells of `areas` that hold data and are not the pivot's own; a report in the way counts whole. */
export function conflictArea(sheet: Sheet, def: PivotDef, res: PivotResult, prev: PivotDef = def): { data?: RangeAddress; pivot?: RangeAddress } {
  const { areas, output } = newAreas(def, res)
  const own = oldAreas(prev)
  for (const p of sheet.props.pivots ?? []) if (p.id !== def.id && p.output && oldAreas(p).some((a) => areas.some((b) => rangesIntersect(a, b)))) return { pivot: p.output }
  for (const area of areas) for (const [addr, cell] of sheet.cellsInRange(area)) {
    if (own.some((a) => rangeContains(a, addr))) continue
    if (cell.value !== null || cell.formula !== undefined) return { data: output }
  }
  return {}
}

/**
 * Write a report (inside a transaction): clears the previous output, writes cells and styles.
 * `prev` is the definition the present report was written from (its place can be another sheet).
 */
export function renderPivot(wb: Workbook, sheetId: string, def: PivotDef, force: boolean, prev?: { sheetId: string; def: PivotDef }): PivotDef {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new PivotError('The PivotTable sheet no longer exists.')
  if (def.readOnly) throw new PivotError(def.readOnly)
  const source = readPivotSource(wb, def.source)
  const modern = isModern(def)
  def = settlePivot(wb, def, source)
  const res = computePivot(def, source)
  const { areas, output } = newAreas(def, res)
  if (output.end.row >= MAX_ROWS || output.end.col >= MAX_COLS) throw new PivotError('The PivotTable report does not fit on the sheet.')
  const old = prev?.def ?? sheet.props.pivots?.find((p) => p.id === def.id) ?? def
  const oldSheet = wb.getSheet(prev?.sheetId ?? sheetId)!
  const clash = conflictArea(sheet, def, res, oldSheet === sheet ? old : { ...old, output: undefined })
  if (clash.pivot) throw new PivotError('A PivotTable report cannot overlap another PivotTable report.')
  if (clash.data && !force) throw new PivotConflictError(def.name, output)
  dropLabelMerges(wb, oldSheet, old)
  if (modern && areas.some((a) => sheet.props.merges.some((m) => rangesIntersect(m, a)))) throw new PivotError('The PivotTable report cannot cover merged cells.')
  const formats = modern && isModern(old) ? carryFormats(wb, oldSheet, old) : null

  for (const area of oldAreas(old)) for (const [addr] of [...oldSheet.cellsInRange(area)]) wb.setCell(oldSheet.id, addr.row, addr.col, undefined)
  for (const area of areas) for (const [addr] of [...sheet.cellsInRange(area)]) wb.setCell(sheetId, addr.row, addr.col, undefined)
  const next: PivotDef = { ...def, source: { ...def.source, fields: source.headers }, output, cellIndex: res.index }
  if (modern) next.report = res.report
  const compact = (def.layout ?? 'compact') === 'compact' || def.rows.some((f) => f.layout === 'compact')
  const centers = modern && !!def.options?.mergeLabels, body = res.bodyRow, centerRows = centers && !compact
  if (centers) wb.setSheetProp(sheetId, 'merges', [...sheet.props.merges, ...labelMerges({ ...next, report: res.report })])
  const nameOf = formats ? cellNames(next) : null
  // Many cells share few styles.
  const styles = new Map<string, number>()
  for (let r = 0; r < res.rows; r++) {
    for (let c = 0; c < res.cols; c++) {
      // A blank label is no cell (an empty-text cell would be data).
      const v = res.cells[r][c] === '' ? null : res.cells[r][c]
      const info = res.info[r][c]
      let styleId = 0
      if (info) {
        const own = modern ? ownStyle(info, compact, centers && r >= res.report.filterRows && (r < body || (centerRows && c < res.report.labelCols))) : bakedStyle(info)
        let user: CellStyle | undefined
        if (formats && nameOf) {
          const name = nameOf(r, c)
          user = (name ? formats.byName.get(name) : undefined) ?? (info.rowKey !== undefined ? formats.byValue.get(info.value!) : undefined)
        }
        const key = JSON.stringify([own, user])
        const hit = styles.get(key)
        if (hit === undefined) {
          const style: CellStyle = user ? { ...user, ...own, ...(user.alignment || own.alignment ? { alignment: { ...own.alignment, ...user.alignment } } : {}), ...(user.native || own.native ? { native: { ...user.native, ...own.native } } : {}) } : own
          styles.set(key, (styleId = Object.keys(style).length ? wb.styles.intern(style) : 0))
        } else styleId = hit
      }
      if (v === null && (!styleId || (modern && !formats && !info?.button))) continue
      wb.setCell(sheetId, def.location.row + r, def.location.col + c, styleId ? { value: v, styleId } : { value: v })
    }
  }
  if (!modern || def.options?.autofit !== false) fitColumns(wb, sheet, def, res)
  if (def.native) next.native = { ...def.native, edited: true }
  rememberItems(wb, def, source)
  return next
}

/** Approximate AutoFit for the report's columns (Excel autofits on update by default). */
function fitColumns(wb: Workbook, sheet: Sheet, def: PivotDef, res: PivotResult): void {
  const text = (v: CellValue): number => (typeof v === 'number' ? Math.min(12, String(Math.round(v * 100) / 100).length + 2) : String(typeof v === 'object' && v ? v.code : v).length)
  const buttons = isModern(def)
  const folds = buttons && def.options?.showButtons !== false
  for (let c = 0; c < res.cols; c++) {
    let chars = 0
    // Formatted numbers: the longest and the most negative one stand for all.
    let format: string | undefined
    let high = 0, low = 0
    for (let r = 0; r < res.rows; r++) {
      const v = res.cells[r][c]
      if (v === null) continue
      const info = res.info[r][c]
      if (buttons && typeof v === 'number' && info?.numberFormat) {
        format = info.numberFormat
        high = Math.max(high, v)
        low = Math.min(low, v)
      }
      const group = folds && c < res.report.labelCols && r >= res.bodyRow && 'gc'.includes(res.report.rows[(r - res.bodyRow) * 3])
      chars = Math.max(chars, text(v) + (info?.indent ?? 0) * 2 + (buttons && info?.button ? 3 : 0) + (group ? 2 : 0))
    }
    if (format !== undefined) for (const v of [high, low]) chars = Math.max(chars, formatValue(v, format).length + 1)
    const want = Math.min(320, Math.ceil(chars * 7 + 14))
    const col = def.location.col + c
    if (want > sheet.colWidth(col) && !sheet.hiddenCols.has(col)) wb.setColWidth(sheet.id, col, want)
  }
}

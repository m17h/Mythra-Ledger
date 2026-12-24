/**
 * High-level, undoable operations. Both the UI and the Claude agent tools call
 * these — never mutate the model directly from feature code.
 *
 * Every exported command wraps its work in `wb.transact(label, ..., origin)`
 * so it is exactly one undo step. Pass `origin: 'claude'` for agent edits.
 */
import {
  cellKey,
  iterateRange,
  keyToAddress,
  MAX_COLS,
  MAX_ROWS,
  normalizeRange,
  quoteSheetName,
  rangeSize,
  rangesIntersect,
  type CellAddress,
  type RangeAddress
} from '../model/address'
import { digitPixels, standardPixels, standardRowPixels } from '../io/colWidths'
import { typedFormula } from './links'
import { showLinks, type WorkbookLink } from '../links'
import { isAutoHeight } from '../model/rowHeight'
import { Sheet } from '../model/sheet'
import { toCellData, newId, type ChangeOrigin, type Workbook } from '../model/workbook'
import { shownError, type BorderEdge, type Cell, type CellData, type CellStyle, type CellValue, type Comment, type ConditionalFormat, type DataValidation, type Hyperlink, type SheetProps, type StructuralChange, type TableDef } from '../model/types'
import { formatRefInfo, tokenize } from '../engine/tokenizer'
import { localFormula } from '../locale/formulaText'
import { region, US } from '../locale/region'
import { parseInput, type ParseInputOptions } from './input'
import { assertBandAllowed, assertPermitted, assertStructure, assertUnlocked, assertUnprotected, isFormulaHidden, permits, protectionOf } from '../model/protection'
import { keepPivotData, trackPivotColumns } from '../pivot/kept'
import { adjustPivotsForBand, adjustPivotsForMove, breakPivotSources, dropPivotsIn, duplicatePivots } from './pivot'
import { assertBandKeepsPivots } from './pivotGuard'
import { renamePivotCell } from './pivotActions'
import { isModern, pivotAt } from '../pivot/getPivotData'
import { releasePivotCharts } from './charts'
import { formatNumber } from '../format'
import { isDateFormat } from './fill'
import { assertCellEditable, assertWholeArrays, assertWholeArraysWhere, partOfArrayAt, rangeInside } from './arrays'
import { shiftBreaks } from './print'
import { adjustSparklineSources, moveSparklineLocations, shiftSparklineLocations } from './sparklines'
import { serialToParts } from '../model/dates'
import { mapSheetRefs } from '../shapes/refs'
import { shiftAnchor } from '../shapes/place'
import { shiftObjects } from './objects'
import { deleteCellObjects, lastWithObjects, moveCellObjects, pasteCellObjects, type ClipObjects } from './cellObjects'
import { duplicateSlicers } from './slicers'
import { adjustTableForBand, assertTablesMovable, dressInsertedRows, dropTableColumnRefs, duplicateTables, movedTableColumns, moveTables, nameInsertedColumns } from './tables'
import { retargetTables } from './tableRefs'
import { adjustCustomViews } from './customViews'
import { adjustSheetState, moveProtectedRanges, moveWatches } from './sheetState'
import { moveScenarios } from './scenarios'
import { assertDataTablesStay } from './dataTable'
import { captureFormats, captureValidations, type ClipRule } from './rangeRules'
import { isTableFormula, tableBox, TYPED_TABLE } from '../model/dataTable'
import { commentCopier } from '../comments'

export { parseInput } from './input'
export * from './autoHeight'
export * from './pivot'
export * from './pivotActions'
export * from './goalSeek'
export * from './cellPictures'
export * from './flashFill'
export * from './cleanData'
export * from './savedActions'
export * from './tables'
export * from './outline'
export * from './subtotal'
export * from './sort'
export * from './errorCheck'
export * from './evaluateSteps'
export * from './trace'
export * from './pasteSpecial'
export * from './advancedFilter'
export * from './names'
export * from './goToSpecial'
export * from './watches'
export * from './richText'
export * from './cellStyles'
export * from './checkboxes'
export { withObjects } from './cellObjects'
export * from './comments'
export * from './dataTable'
export * from './scenarios'
export * from './places'
export * from './solver'
export * from './forecastSheet'
export * from './consolidate'
export * from './analysisTools'
export * from './quickAnalysis'
export * from './whatifForms'
export * from './protection'
export * from './links'
export * from './online'
export * from './queries'
export * from './slicers'
export * from './view'
export * from './customViews'

export interface CmdOpts {
  origin?: ChangeOrigin
  label?: string
}

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'

// ---------------------------------------------------------------------------
// Cell contents
// ---------------------------------------------------------------------------

/** Value accepted by programmatic writers (Claude tools, paste). */
export type CellInput = string | number | boolean | null | { formula: string } | { value: CellValue }

/** Type text into a cell exactly like a user would (parses numbers/dates/formulas). */
export function setCellInput(wb: Workbook, sheetId: string, row: number, col: number, raw: string, opts?: CmdOpts): void {
  const pivot = wb.getSheet(sheetId)?.props.pivots?.length ? pivotAt(wb, sheetId, row, col) : null
  // Typing over a label of a PivotTable renames the item or field; its values are refused.
  if (pivot && isModern(pivot)) return void renamePivotCell(wb, sheetId, row, col, raw, opts)
  // typing into a member of a multi-cell legacy array other than its anchor is refused (Excel)
  assertCellEditable(wb.getSheet(sheetId)!, row, col)
  wb.transact(opts?.label ?? 'Edit cell', () => writeInput(wb, sheetId, row, col, raw), o(opts))
}

/** Write a 2D block of inputs starting at `topLeft`. Strings are parsed like typed input. */
export function setRangeInputs(
  wb: Workbook,
  sheetId: string,
  topLeft: CellAddress,
  rows: CellInput[][],
  opts?: CmdOpts
): void {
  // part of a legacy array is refused (Excel); one cell: as setCellInput (its anchor is editable)
  const sheet = wb.getSheet(sheetId)!
  const width = rows.reduce((w, r) => Math.max(w, r.length), 0)
  if (rows.length === 1 && width === 1) assertCellEditable(sheet, topLeft.row, topLeft.col)
  else if (rows.length && width) assertWholeArrays(sheet, { start: topLeft, end: { row: topLeft.row + rows.length - 1, col: topLeft.col + width - 1 } })
  wb.transact(
    opts?.label ?? 'Edit cells',
    () => {
      rows.forEach((r, i) => r.forEach((v, j) => writeInput(wb, sheetId, topLeft.row + i, topLeft.col + j, v)))
    },
    o(opts)
  )
}

function writeInput(wb: Workbook, sheetId: string, row: number, col: number, input: CellInput): void {
  const sheet = wb.getSheet(sheetId)!
  let styleId = sheet.cells.styleIdOf(row, col) ?? sheet.styleIdAt(row, col)
  let data: CellData
  if (input === null || input === undefined) {
    data = { value: null, styleId }
  } else if (typeof input === 'object') {
    if ('formula' in input) data = { value: null, formula: stripEq(input.formula), styleId }
    else data = { value: input.value, styleId }
  } else if (typeof input === 'string') {
    const parsed = parseInput(input, inputOptions(wb, sheetId))
    if (parsed.impliedFormat) {
      const fmt = wb.styles.get(styleId).numberFormat
      if (!fmt || fmt === 'General') styleId = wb.styles.apply(styleId, { numberFormat: parsed.impliedFormat })
    }
    data = { value: parsed.value, formula: parsed.formula, styleId }
  } else {
    data = { value: input, styleId }
  }
  if (!data.styleId) delete data.styleId
  if (data.formula === undefined) delete data.formula
  // TABLE is only made by the Data Table command (Excel: "That function isn't valid.").
  else if (isTableFormula(data.formula)) throw new Error(TYPED_TABLE)
  else data.formula = typedFormula(wb, data.formula)
  wb.setCell(sheetId, row, col, data)
}

/** parseInput options for typing into `sheetId`: defined names (workbook or this sheet) and tables resolve. */
export function inputOptions(wb: Workbook, sheetId: string): ParseInputOptions {
  return {
    isName: (name) => {
      const up = name.toUpperCase()
      return wb.names.some((n) => n.name.toUpperCase() === up && (!n.scopeSheetId || n.scopeSheetId === sheetId)) ||
        wb.sheets.some((s) => s.props.tables.some((t) => t.name.toUpperCase() === up))
    }
  }
}

function stripEq(f: string): string {
  return f.startsWith('=') ? f.slice(1) : f
}

export type ClearWhat = 'all' | 'contents' | 'formats' | 'comments' | 'hyperlinks'

export function clearRange(wb: Workbook, sheetId: string, range: RangeAddress, what: ClearWhat = 'contents', opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  // Refuse (before anything changes) rather than leave part of the range formatted.
  if (what === 'formats' && !isFullCols(range) && !isFullRows(range) && lineFormatPositions(sheet, range) > CLEAR_FORMATS_LIMIT)
    throw new Error('This range is too large to clear formats inside formatted rows or columns. Select whole rows or columns to clear their formats.')
  // Clearing the contents of part of a legacy array is refused (Excel); formats, notes and links are not contents.
  if (what === 'contents' || what === 'all') {
    assertWholeArrays(sheet, range)
    assertUnlocked(wb, sheetId, range)
  }
  if (what === 'formats' || what === 'all') assertPermitted(wb, sheetId, 'allowFormatCells')
  wb.transact(
    opts?.label ?? 'Clear',
    () => {
      if (what === 'all' || what === 'formats') {
        // Whole-row/column formats live on the row/col defaults, and merging is a format in Excel.
        if (isFullCols(range)) for (let c = range.start.col; c <= range.end.col; c++) wb.setColStyle(sheetId, c, undefined)
        if (isFullRows(range)) for (let r = range.start.row; r <= range.end.row; r++) wb.setRowStyle(sheetId, r, undefined)
        const merges = sheet.props.merges.filter((m) => !rangesIntersect(m, range))
        if (merges.length !== sheet.props.merges.length) wb.setSheetProp(sheetId, 'merges', merges)
      }
      // A report cleared as a whole is no PivotTable any more.
      if (what === 'all' || what === 'contents') dropPivotsIn(wb, sheetId, range)
      if (what === 'all' || what === 'contents' || what === 'formats') {
        for (const [a, cell] of [...sheet.cellsInRange(range)]) {
          if (what === 'all') wb.setCell(sheetId, a.row, a.col, undefined)
          else if (what === 'contents') wb.setCell(sheetId, a.row, a.col, cell.styleId ? { value: null, styleId: cell.styleId } : undefined)
          else {
            const d = toCellData(cell)
            delete d.styleId
            // Inside a formatted row/column the cell becomes Normal explicitly (Excel), not the line style.
            const own = wb.ownStyleId(sheet, a.row, a.col, 0)
            if (own) d.styleId = own
            wb.setCell(sheetId, a.row, a.col, d)
          }
        }
        if (what === 'formats' && !isFullCols(range) && !isFullRows(range)) clearLineFormatsOnEmpty(wb, sheet, range)
      }
      if (what === 'all' || what === 'comments') {
        for (const key of [...sheet.comments.keys()]) {
          const r = Math.floor(key / MAX_COLS), c = key % MAX_COLS
          if (r >= range.start.row && r <= range.end.row && c >= range.start.col && c <= range.end.col) wb.setComment(sheetId, r, c, undefined)
        }
      }
      if (what === 'all' || what === 'hyperlinks') {
        for (const key of [...sheet.hyperlinks.keys()]) {
          const r = Math.floor(key / MAX_COLS), c = key % MAX_COLS
          if (r >= range.start.row && r <= range.end.row && c >= range.start.col && c <= range.end.col) wb.setHyperlink(sheetId, r, c, undefined)
        }
      }
    },
    o(opts)
  )
}

/** Most empty positions Clear Formats writes an explicit Normal to (each is a stored cell). */
const CLEAR_FORMATS_LIMIT = 1_000_000

/** Positions of `range` a row or column style reaches (an upper bound: crossings count twice). */
function lineFormatPositions(sheet: Sheet, range: RangeAddress): number {
  let rows = 0
  let cols = 0
  for (const [r] of sheet.rowStyles) if (r >= range.start.row && r <= range.end.row) rows++
  for (const [c] of sheet.colStyles) if (c >= range.start.col && c <= range.end.col) cols++
  return rows * (range.end.col - range.start.col + 1) + cols * (range.end.row - range.start.row + 1)
}

/**
 * Clear Formats on empty cells that a row or column style reaches: like Excel they become
 * explicitly Normal. clearRange refuses ranges past CLEAR_FORMATS_LIMIT such positions up front
 * (whole-line ranges clear the line styles instead).
 */
function clearLineFormatsOnEmpty(wb: Workbook, sheet: Sheet, range: RangeAddress): void {
  const rows: number[] = []
  const cols: number[] = []
  for (const [r] of sheet.rowStyles) if (r >= range.start.row && r <= range.end.row) rows.push(r)
  for (const [c] of sheet.colStyles) if (c >= range.start.col && c <= range.end.col) cols.push(c)
  if (!rows.length && !cols.length) return
  const visit = (r: number, c: number) => {
    if (!sheet.cells.has(cellKey(r, c))) wb.setCell(sheet.id, r, c, { value: null, styleId: wb.styles.explicitDefault() })
  }
  for (const r of rows) for (let c = range.start.col; c <= range.end.col; c++) visit(r, c)
  for (const c of cols) for (let r = range.start.row; r <= range.end.row; r++) visit(r, c)
}

// ---------------------------------------------------------------------------
// Formatting
// ---------------------------------------------------------------------------

const isFullCols = (r: RangeAddress) => r.start.row === 0 && r.end.row === MAX_ROWS - 1
const isFullRows = (r: RangeAddress) => r.start.col === 0 && r.end.col === MAX_COLS - 1

/**
 * Merge a style patch onto every cell in the range. Keys set to `undefined`
 * remove that property. Whole-row/column selections set row/col default styles
 * instead of materialising millions of cells.
 */
export function formatRange(wb: Workbook, sheetId: string, range: RangeAddress, patch: CellStyle, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(
    opts?.label ?? 'Format cells',
    () => {
      if (isFullCols(range) || isFullRows(range)) {
        // Excel: each existing cell of the line gets the patch on the format it DISPLAYS (its own, else
        // its row's, else its column's), read before the line style changes. A spill cell inheriting
        // a bold row 6 stays bold when column C is filled (seed 102665). Only existing cells are visited.
        const shown = [...sheet.cellsInRange(range)].map(([a]) => [a.row, a.col, sheet.styleIdAt(a.row, a.col)] as const)
        if (isFullCols(range)) {
          for (let c = range.start.col; c <= range.end.col; c++) wb.setColStyle(sheetId, c, wb.styles.apply(sheet.colStyles.get(c), patch))
        } else {
          for (let r = range.start.row; r <= range.end.row; r++) wb.setRowStyle(sheetId, r, wb.styles.apply(sheet.rowStyles.get(r), patch))
        }
        for (const [row, col, id] of shown) wb.setCellStyleId(sheetId, row, col, wb.styles.apply(id, patch))
        return
      }
      for (const a of iterateRange(range)) {
        wb.setCellStyleId(sheetId, a.row, a.col, wb.styles.apply(sheet.styleIdAt(a.row, a.col), patch))
      }
    },
    o(opts)
  )
}

export type BorderPreset = 'all' | 'outside' | 'inside' | 'top' | 'bottom' | 'left' | 'right' | 'none' | 'thickOutside'

export function setBorders(
  wb: Workbook,
  sheetId: string,
  range: RangeAddress,
  preset: BorderPreset,
  edge: BorderEdge = { style: 'thin' },
  opts?: CmdOpts
): void {
  const sheet = wb.getSheet(sheetId)!
  const e = preset === 'thickOutside' ? { ...edge, style: 'thick' as const } : edge
  /** Style id after applying the preset to `baseId` at a position with the given edge flags; null = unchanged. */
  const styled = (baseId: number | undefined, top: boolean, bottom: boolean, left: boolean, right: boolean): number | null => {
    const base = wb.styles.get(baseId)
    if (preset === 'none') return wb.styles.intern({ ...base, border: undefined })
    const b: NonNullable<CellStyle['border']> = {}
    const set = (k: 'top' | 'bottom' | 'left' | 'right', on: boolean) => {
      if (on) b[k] = e
    }
    switch (preset) {
      case 'all':
        set('top', true); set('bottom', true); set('left', true); set('right', true)
        break
      case 'outside':
      case 'thickOutside':
        set('top', top); set('bottom', bottom); set('left', left); set('right', right)
        break
      case 'inside':
        set('top', !top); set('bottom', !bottom); set('left', !left); set('right', !right)
        break
      case 'top': set('top', top); break
      case 'bottom': set('bottom', bottom); break
      case 'left': set('left', left); break
      case 'right': set('right', right); break
    }
    if (Object.keys(b).length === 0) return null
    return wb.styles.intern({ ...base, border: { ...(base.border ?? {}), ...b } })
  }
  const applyCell = (row: number, col: number, baseId = sheet.styleIdAt(row, col)) => {
    const id = styled(baseId, row === range.start.row, row === range.end.row, col === range.start.col, col === range.end.col)
    if (id !== null) wb.setCellStyleId(sheetId, row, col, id)
  }
  wb.transact(
    opts?.label ?? 'Borders',
    () => {
      const fullCols = isFullCols(range)
      if (!fullCols && !isFullRows(range)) {
        for (const a of iterateRange(range)) applyCell(a.row, a.col)
        return
      }
      // Whole columns/rows: put the "interior" border on the column/row default style instead of
      // materialising a million cells; only the two edge lines and existing cells are touched.
      const axis = fullCols ? 'col' : 'row'
      const lo = range.start[axis], hi = range.end[axis]
      const edgeLo = fullCols ? range.start.row : range.start.col
      const edgeHi = fullCols ? range.end.row : range.end.col
      const pos = (line: number, along: number) => (fullCols ? { row: along, col: line } : { row: line, col: along })
      const middle = [...sheet.cellsInRange(range)]
        .filter(([a]) => (fullCols ? a.row : a.col) !== edgeLo && (fullCols ? a.row : a.col) !== edgeHi)
        .map(([a]) => ({ a, base: sheet.styleIdAt(a.row, a.col) }))
      for (let line = lo; line <= hi; line++) {
        for (const along of [edgeLo, edgeHi]) {
          const p = pos(line, along)
          applyCell(p.row, p.col)
        }
      }
      for (let line = lo; line <= hi; line++) {
        const styles = fullCols ? sheet.colStyles : sheet.rowStyles
        const id = fullCols
          ? styled(styles.get(line), false, false, line === lo, line === hi)
          : styled(styles.get(line), line === lo, line === hi, false, false)
        if (id === null) continue
        if (fullCols) wb.setColStyle(sheetId, line, id)
        else wb.setRowStyle(sheetId, line, id)
      }
      for (const { a, base } of middle) applyCell(a.row, a.col, base)
    },
    o(opts)
  )
}

// ---------------------------------------------------------------------------
// Merges
// ---------------------------------------------------------------------------

export function mergeCells(wb: Workbook, sheetId: string, range: RangeAddress, mode: 'merge' | 'center' | 'across' = 'merge', opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const targets: RangeAddress[] =
    mode === 'across'
      ? Array.from({ length: rangeSize(range).rows }, (_, i) => ({
          start: { row: range.start.row + i, col: range.start.col },
          end: { row: range.start.row + i, col: range.end.col }
        }))
      : [range]
  // Excel's "You can't change part of an array": a merge clears every cell but the top-left, so a
  // CSE array touching a cleared cell must have all its cells cleared (checked before anything changes)
  for (const t of targets) {
    const { rows, cols } = rangeSize(t)
    if (rows * cols < 2) continue
    const r1 = Math.min(t.start.row, t.end.row), r2 = Math.max(t.start.row, t.end.row)
    const c1 = Math.min(t.start.col, t.end.col), c2 = Math.max(t.start.col, t.end.col)
    assertWholeArraysWhere(sheet, t, (r, c) => r >= r1 && r <= r2 && c >= c1 && c <= c2 && (r !== t.start.row || c !== t.start.col))
  }
  wb.transact(
    opts?.label ?? 'Merge cells',
    () => {
      let merges = sheet.props.merges.filter((m) => !targets.some((t) => rangesIntersect(m, t)))
      for (const t of targets) {
        const { rows, cols } = rangeSize(t)
        if (rows * cols < 2) continue
        // Excel keeps only the top-left value.
        for (const [a, cell] of [...sheet.cellsInRange(t)]) {
          if (a.row === t.start.row && a.col === t.start.col) continue
          wb.setCell(sheetId, a.row, a.col, cell.styleId ? { value: null, styleId: cell.styleId } : undefined)
        }
        merges = [...merges, t]
      }
      wb.setSheetProp(sheetId, 'merges', merges)
      if (mode === 'center') formatRange(wb, sheetId, range, { alignment: { horizontal: 'center' } })
    },
    o(opts)
  )
}

export function unmergeCells(wb: Workbook, sheetId: string, range: RangeAddress, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(
    opts?.label ?? 'Unmerge cells',
    () => wb.setSheetProp(sheetId, 'merges', sheet.props.merges.filter((m) => !rangesIntersect(m, range))),
    o(opts)
  )
}

// ---------------------------------------------------------------------------
// Structural: insert / delete rows & columns
// ---------------------------------------------------------------------------

/** Adjust a range for inserting/deleting a band. Returns null when the range is fully deleted. */
export function adjustRangeForBand(r: RangeAddress, axis: 'row' | 'col', at: number, count: number, insert: boolean): RangeAddress | null {
  const k = axis
  let s = r.start[k], e = r.end[k]
  if (insert) {
    const last = (axis === 'row' ? MAX_ROWS : MAX_COLS) - 1
    if (s >= at) s += count
    // Whole-column / whole-row ranges (A:A) stay whole; a range pushed entirely off the sheet is gone.
    if (e >= at) e = Math.min(last, e + count)
    if (s > last) return null
  } else {
    const delEnd = at + count - 1
    if (s > delEnd) s -= count
    else if (s >= at) s = at
    if (e > delEnd) e -= count
    else if (e >= at) e = at - 1
    if (e < s) return null
  }
  return { start: { ...r.start, [k]: s }, end: { ...r.end, [k]: e } }
}

function adjustSheetGeometry(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', at: number, count: number, insert: boolean): void {
  const adj = (r: RangeAddress) => adjustRangeForBand(r, axis, at, count, insert)
  const adjList = (rs: RangeAddress[]) => rs.map(adj).filter((x): x is RangeAddress => !!x)
  const p = sheet.props
  wb.setSheetProp(sheet.id, 'merges', adjList(p.merges))
  wb.setSheetProp(
    sheet.id,
    'conditionalFormats',
    p.conditionalFormats.map((cf) => ({ ...cf, ranges: adjList(cf.ranges) })).filter((cf) => cf.ranges.length)
  )
  wb.setSheetProp(
    sheet.id,
    'dataValidations',
    p.dataValidations.map((dv) => ({ ...dv, ranges: adjList(dv.ranges) })).filter((dv) => dv.ranges.length)
  )
  wb.setSheetProp(
    sheet.id,
    'tables',
    p.tables.flatMap((t) => {
      const range = adj(t.range)
      if (!range) return []
      return [adjustTableForBand(t, range, axis === 'col' ? adjustTableColumns(t, at, count, insert) : t.columns, axis, at, count, insert)]
    })
  )
  if (p.autoFilter) {
    const range = adj(p.autoFilter.range)
    let next = range ? { ...p.autoFilter, range } : undefined
    if (next && axis === 'col') {
      // Filter criteria and sort keys are keyed by absolute column index: re-key them.
      const columns: typeof next.columns = {}
      for (const [k, v] of Object.entries(next.columns)) {
        const i = shiftIndex(Number(k), at, count, insert)
        if (i !== null) columns[i] = v
      }
      const sort = next.sort?.flatMap((s) => {
        const col = shiftIndex(s.col, at, count, insert)
        return col === null ? [] : [{ ...s, col }]
      })
      next = { ...next, columns, ...(next.sort ? { sort } : {}) }
    }
    wb.setSheetProp(sheet.id, 'autoFilter', next)
  }
  adjustSheetState(wb, sheet, axis, adj, (i) => shiftIndex(i, at, count, insert))
  adjustCustomViews(wb, sheet, axis, adj, (i) => shiftIndex(i, at, count, insert), { at, count, insert })
  // Charts, pictures and shapes move with the cells they are anchored to.
  shiftObjects(wb, sheet.id, (x) => shiftAnchor(x.anchor, axis, at, count, insert))
  // Sparklines live in cells: they shift with their rows/columns (and go when deleted).
  if (p.sparklines?.length) wb.setSheetProp(sheet.id, 'sparklines', shiftSparklineLocations(p.sparklines, axis, at, count, insert))

  // Frozen panes: the split moves when lines are inserted/deleted above (left of) it.
  if (p.freeze) {
    const key = axis === 'row' ? 'rows' : 'cols'
    const n = p.freeze[key]
    let next = n
    if (insert) {
      if (at < n) next = Math.min(n + count, axis === 'row' ? MAX_ROWS - 1 : MAX_COLS - 1)
    } else {
      next = n - Math.max(0, Math.min(n, at + count) - at)
    }
    if (next !== n) {
      const freeze = { ...p.freeze, [key]: next }
      wb.setSheetProp(sheet.id, 'freeze', freeze.rows || freeze.cols ? freeze : undefined)
    }
  }

  // Print area and print titles behave like range references (cleared when fully deleted).
  if (p.print) {
    const print = { ...p.print }
    if (print.printArea) {
      // Every area of a multi-area print range adjusts; deleted ones drop out.
      const all = [print.printArea, ...(print.extraPrintAreas ?? [])].map(adj).filter((r): r is RangeAddress => !!r)
      if (all.length) print.printArea = all[0]
      else delete print.printArea
      if (all.length > 1) print.extraPrintAreas = all.slice(1)
      else delete print.extraPrintAreas
    }
    const titlesKey = axis === 'row' ? 'printTitlesRows' : 'printTitlesCols'
    const titles = print[titlesKey]
    if (titles) {
      const span = adjustSpan(titles[0], titles[1], axis, at, count, insert)
      if (span) print[titlesKey] = span
      else delete print[titlesKey]
    }
    // Manual page breaks move with their lines.
    const breaksKey = axis === 'row' ? 'rowBreaks' : 'colBreaks'
    if (print[breaksKey]) {
      const moved = shiftBreaks(print[breaksKey], at, count, insert)
      if (moved) print[breaksKey] = moved
      else delete print[breaksKey]
    }
    if (JSON.stringify(print) !== JSON.stringify(p.print)) wb.setSheetProp(sheet.id, 'print', print)
  }

  // "All rows from here on are hidden" moves with its first row; lines that come up from the end are hidden too.
  if (axis === 'row' && p.hiddenFrom !== undefined) {
    const n = p.hiddenFrom, next = insert ? (at <= n ? n + count : n) : n - Math.max(0, Math.min(n, at + count) - at)
    if (next !== n) wb.setSheetProp(sheet.id, 'hiddenFrom', next < MAX_ROWS ? next : undefined)
  }

  // Outline groups expand / shrink / shift, and disappear when all their lines are deleted.
  const groupsKey = axis === 'row' ? 'rowGroups' : 'colGroups'
  const groups = p[groupsKey]
  if (groups.length) {
    const next = groups.flatMap((g) => {
      const span = adjustSpan(g.start, g.end, axis, at, count, insert)
      return span ? [{ ...g, start: span[0], end: span[1] }] : []
    })
    if (JSON.stringify(next) !== JSON.stringify(groups)) wb.setSheetProp(sheet.id, groupsKey, next)
  }
}

/** A 1-D span [start, end] (inclusive) adjusted like a range reference; null when fully deleted. */
function adjustSpan(start: number, end: number, axis: 'row' | 'col', at: number, count: number, insert: boolean): [number, number] | null {
  const r = adjustRangeForBand({ start: { row: start, col: start }, end: { row: end, col: end } }, axis, at, count, insert)
  return r ? [r.start[axis], r.end[axis]] : null
}

/**
 * Like Excel, newly inserted rows take the formatting (row style, height, cell styles) of the row
 * above — or the row below when inserting at the top — and new columns that of the column to the
 * left (or right at column A). Only formats are copied, never values. Runs after `insertBand`.
 */
function inheritInsertedFormat(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', at: number, count: number): void {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS
  const src = at > 0 ? at - 1 : at + count
  if (src >= max) return
  const lineStyles = axis === 'row' ? sheet.rowStyles : sheet.colStyles
  const otherStyles = axis === 'row' ? sheet.colStyles : sheet.rowStyles
  const sizes = axis === 'row' ? sheet.rowHeights : sheet.colWidths
  const lineStyle = lineStyles.get(src)
  // An automatic height comes from what is in the row, and nothing of that is in the new ones.
  const size = axis === 'row' && isAutoHeight(sizes.get(src)) ? undefined : sizes.get(src)
  // Cells whose style differs from what the line/cross-line defaults already give them.
  const styled: [number, number][] = []
  const consider = (other: number, cell: Cell) => {
    if (!cell.styleId) return
    if (cell.styleId === (lineStyle ?? otherStyles.get(other) ?? 0)) return
    styled.push([other, cell.styleId])
  }
  if (axis === 'col') sheet.cells.forEachInColumn(src, (row, cell) => consider(row, cell))
  else for (const [a, cell] of sheet.cellsInRange({ start: { row: src, col: 0 }, end: { row: src, col: MAX_COLS - 1 } })) consider(a.col, cell)
  for (let i = at; i < at + count; i++) {
    if (lineStyle !== undefined) axis === 'row' ? wb.setRowStyle(sheet.id, i, lineStyle) : wb.setColStyle(sheet.id, i, lineStyle)
    if (size !== undefined) axis === 'row' ? wb.setRowHeight(sheet.id, i, size) : wb.setColWidth(sheet.id, i, size, sheet.bestFit.has(src))
    for (const [other, styleId] of styled) {
      const row = axis === 'row' ? i : other
      const col = axis === 'row' ? other : i
      wb.setCell(sheet.id, row, col, { value: null, styleId })
    }
  }
}

/** New position of index `i` after inserting/deleting `count` lines at `at`; null when deleted. */
export function shiftIndex(i: number, at: number, count: number, insert: boolean): number | null {
  if (i < at) return i
  if (insert) return i + count
  if (i < at + count) return null
  return i - count
}

/** Keep a table's column list in step with columns inserted into / deleted from its range. */
function adjustTableColumns(t: TableDef, at: number, count: number, insert: boolean): TableDef['columns'] {
  const c1 = t.range.start.col
  const c2 = t.range.end.col
  const cols = [...t.columns]
  const used = new Set(cols.map((c) => c.name.toLowerCase()))
  const fresh = () => {
    for (let n = 1; ; n++) {
      const name = `Column${n}`
      if (!used.has(name.toLowerCase())) {
        used.add(name.toLowerCase())
        return { name }
      }
    }
  }
  if (insert) {
    if (at > c1 && at <= c2) cols.splice(at - c1, 0, ...Array.from({ length: count }, fresh))
  } else {
    const from = Math.max(at, c1)
    const to = Math.min(at + count - 1, c2)
    if (from <= to) cols.splice(from - c1, to - from + 1)
  }
  return cols
}

/**
 * For a cut/paste: the only formula cells whose text can change are those referencing the moved
 * block or the overwritten destination, plus the moved formulas themselves. Asks the engine's
 * graph for the first two; null (full scan) when the engine cannot tell.
 */
function moveCandidates(wb: Workbook, change: StructuralChange): Map<string, Set<number>> | null {
  if (change.kind !== 'moveRange') return null
  const ask = wb.engine?.formulaCellsReferencing
  if (!ask) return null
  const size = rangeSize(change.from)
  const dest: RangeAddress = {
    start: { row: change.from.start.row + change.dRow, col: change.from.start.col + change.dCol },
    end: { row: change.from.start.row + change.dRow + size.rows - 1, col: change.from.start.col + change.dCol + size.cols - 1 }
  }
  const out = new Map<string, Set<number>>()
  const add = (sheetId: string, key: number) => {
    let set = out.get(sheetId)
    if (!set) out.set(sheetId, (set = new Set()))
    set.add(key)
  }
  for (const [sheetId, range] of [[change.sheetId, change.from], [change.toSheetId, dest]] as const) {
    const refs = ask.call(wb.engine, sheetId, range)
    if (!refs) return null
    for (const r of refs) for (const k of r.keys) add(r.sheetId, k)
  }
  const toSheet = wb.getSheet(change.toSheetId)
  if (toSheet) for (const [a, cell] of toSheet.cellsInRange(dest)) if (cell.formula !== undefined) add(toSheet.id, cellKey(a.row, a.col))
  return out
}

/** Put `fn` on every reference of the charts, pictures and shapes of a sheet. */
function setObjectRefs(wb: Workbook, sheet: Sheet, fn: (ref: string) => string): void {
  const next = mapSheetRefs(sheet.props, fn)
  for (const key of ['charts', 'images', 'shapes'] as const) if (next[key]) wb.setSheetProp(sheet.id, key, next[key])
}

/** Rewrite every formula in the workbook (cells, names, CF, validation, charts, shapes) for a structural change. */
export function adjustAllFormulas(wb: Workbook, change: StructuralChange): void {
  const engine = wb.engine
  if (!engine) return
  // An engine that keys formula references on row/column ids keeps cell formulas right by itself.
  const engineOwnsCells = engine.adjustCellFormulas?.(change) === true
  const only = engineOwnsCells ? null : moveCandidates(wb, change)
  for (const sheet of wb.sheets) {
    // Formula text only: every referenced cell moves with the change, so the cached values stay
    // valid (one batched undo op; the engine re-reads formulas for the structural change).
    const keys: number[] = []
    const texts: string[] = []
    const cells: Cell[] = []
    const visit = (cell: Cell, key: number) => {
      if (cell.formula === undefined) return
      const next = engine.adjustFormula(cell.formula, sheet.id, change)
      if (next !== cell.formula) {
        keys.push(key)
        texts.push(next)
        cells.push(cell)
      }
    }
    if (only) {
      for (const key of [...(only.get(sheet.id) ?? [])].sort((a, b) => a - b)) {
        const cell = sheet.cells.get(key)
        if (cell) visit(cell, key)
      }
    } else if (!engineOwnsCells) sheet.cells.forEach(visit)
    wb.adjustFormulasInPlace(sheet.id, keys, texts, cells)
    const p = sheet.props
    const cfs = p.conditionalFormats.map((cf) => ({
      ...cf,
      rules: cf.rules.map((r) => {
        if (r.type === 'expression') return { ...r, formula: engine.adjustFormula(r.formula, sheet.id, change) }
        if (r.type === 'cellIs') return { ...r, values: r.values.map((v) => engine.adjustFormula(v, sheet.id, change)) }
        return r
      })
    }))
    if (JSON.stringify(cfs) !== JSON.stringify(p.conditionalFormats)) wb.setSheetProp(sheet.id, 'conditionalFormats', cfs)
    // A list source without "=" is a literal list ("Q1,Q2,Q3"), not references (see renderer listValues).
    const dvs = p.dataValidations.map((dv) => ({
      ...dv,
      formulas: dv.formulas.map((f) => (dv.type === 'list' && !f.trimStart().startsWith('=') ? f : engine.adjustFormula(f, sheet.id, change)))
    }))
    if (JSON.stringify(dvs) !== JSON.stringify(p.dataValidations)) wb.setSheetProp(sheet.id, 'dataValidations', dvs)
    setObjectRefs(wb, sheet, (f) => engine.adjustFormula(f, sheet.id, change))
    const tables = p.tables.map((t) => (!t.columns.some((c) => c.calculatedFormula !== undefined || c.totalsFormula !== undefined) ? t : { ...t, columns: t.columns.map((c) => ({
      ...c,
      ...(c.calculatedFormula !== undefined ? { calculatedFormula: engine.adjustFormula(c.calculatedFormula, sheet.id, change) } : {}),
      ...(c.totalsFormula !== undefined ? { totalsFormula: engine.adjustFormula(c.totalsFormula, sheet.id, change) } : {})
    })) }))
    if (tables.some((t, i) => t !== p.tables[i]) && JSON.stringify(tables) !== JSON.stringify(p.tables)) wb.setSheetProp(sheet.id, 'tables', tables)
    if (p.sparklines?.length) {
      const sparks = adjustSparklineSources(p.sparklines, (f) => engine.adjustFormula(f, sheet.id, change))
      if (JSON.stringify(sparks) !== JSON.stringify(p.sparklines)) wb.setSheetProp(sheet.id, 'sparklines', sparks)
    }
  }
  const firstSheet = wb.sheets[0]?.id ?? ''
  const names = wb.names.map((n) => ({ ...n, formula: engine.adjustFormula(n.formula, n.scopeSheetId ?? firstSheet, change) }))
  if (JSON.stringify(names) !== JSON.stringify(wb.names)) wb.setNames(names)
}

/**
 * Conditional-format and validation formulas are written relative to the top-left cell of the
 * rule's first range. When a delete removes that top-left line, Excel keeps the formula relative
 * to the new top-left instead of turning its references into #REF!: re-anchor the formula (in the
 * pre-delete coordinates) on the cell that becomes the new top-left, so the normal reference
 * adjustment afterwards yields the right text. Must run BEFORE the band is deleted.
 */
function reanchorRelativeRules(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', at: number, count: number): void {
  const engine = wb.engine
  if (!engine) return
  const newAnchor = (ranges: RangeAddress[]): { from: CellAddress; to: CellAddress } | null => {
    if (!ranges.length) return null
    const from = ranges[0].start
    for (const r of ranges) {
      const adjusted = adjustRangeForBand(r, axis, at, count, false)
      if (!adjusted) continue
      // Position (before the delete) of the cell that becomes the new top-left.
      const i = adjusted.start[axis]
      const to = { ...adjusted.start, [axis]: i >= at ? i + count : i }
      return to.row === from.row && to.col === from.col ? null : { from, to }
    }
    return null
  }
  const move = (f: string, m: { from: CellAddress; to: CellAddress }) => {
    const eq = f.trimStart().startsWith('=')
    const body = eq ? f.trimStart().slice(1) : f
    const next = engine.translateFormula(body, m.from, m.to)
    return next === body ? f : (eq ? '=' : '') + next
  }
  const p = sheet.props
  let cfChanged = false
  const cfs = p.conditionalFormats.map((cf) => {
    const m = newAnchor(cf.ranges)
    if (!m) return cf
    cfChanged = true
    return {
      ...cf,
      rules: cf.rules.map((r) => {
        if (r.type === 'expression') return { ...r, formula: move(r.formula, m) }
        if (r.type === 'cellIs') return { ...r, values: r.values.map((v) => move(v, m)) }
        return r
      })
    }
  })
  if (cfChanged) wb.setSheetProp(sheet.id, 'conditionalFormats', cfs)
  let dvChanged = false
  const dvs = p.dataValidations.map((dv) => {
    const m = newAnchor(dv.ranges)
    if (!m) return dv
    dvChanged = true
    // Literal lists ("Yes,No") are not formulas.
    return { ...dv, formulas: dv.formulas.map((f) => (dv.type === 'list' && !f.trimStart().startsWith('=') ? f : move(f, m))) }
  })
  if (dvChanged) wb.setSheetProp(sheet.id, 'dataValidations', dvs)
}

function structural(wb: Workbook, sheetId: string, axis: 'row' | 'col', at: number, count: number, insert: boolean, opts?: CmdOpts, tableUpkeep = true): void {
  if (count <= 0) return
  const sheet = wb.getSheet(sheetId)!
  const what = axis === 'row' ? 'rows' : 'columns'
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS
  if (at < 0 || at >= max) throw new Error(`Invalid ${axis} index ${at}.`)
  if (!insert) count = Math.min(count, max - at)
  else {
    // Like Excel: refuse rather than push non-empty cells off the end of the sheet
    // (for columns that would also corrupt the next row's cell keys).
    const limit = max - count
    const pushedOff = (key: number) => (axis === 'row' ? Math.floor(key / MAX_COLS) : key % MAX_COLS) >= limit
    const any = (keys: Iterable<number>) => {
      for (const k of keys) if (pushedOff(k)) return true
      return false
    }
    // The cell bounding box is exact, so it answers for every cell without a scan.
    const used = sheet.cells.bounds()
    if ((used && used.end[axis] >= limit) || any(sheet.comments.keys()) || any(sheet.hyperlinks.keys()))
      throw new Error(`Cannot insert ${what}: that would push non-empty cells off the end of the sheet.`)
  }
  assertBandKeepsArrays(sheet, axis, at, count, insert)
  assertBandKeepsPivots(sheet, axis, at, count, insert)
  assertBandAllowed(wb, sheet, axis, at, count, insert)
  // Fresh line ids (compacting them first when the id space ran out and nothing holds old ones).
  wb.reserveIds(sheetId, axis, count)
  wb.transact(
    opts?.label ?? `${insert ? 'Insert' : 'Delete'} ${what}`,
    () => wb.unguarded(() => {
      trackPivotColumns(wb, sheetId, axis, at, count, insert)
      if (!insert && axis === 'col' && tableUpkeep) dropTableColumnRefs(wb, sheetId, at, count)
      if (!insert) reanchorRelativeRules(wb, sheet, axis, at, count)
      // Reports deleted with their lines: their charts keep what they show.
      if (!insert) releasePivotCharts(wb, (sheet.props.pivots ?? []).filter((p) => isModern(p) && p.output && !adjustRangeForBand(p.output, axis, at, count, false)))
      // the recorded change (with its line ids) is what the engine keys formula references on
      const band = insert ? wb.insertBand(sheetId, axis, at, count) : wb.deleteBand(sheetId, axis, at, count)
      adjustSheetGeometry(wb, sheet, axis, at, count, insert)
      if (insert) inheritInsertedFormat(wb, sheet, axis, at, count)
      if (insert && axis === 'col') nameInsertedColumns(wb, sheetId, at, count)
      const kind = (insert ? 'insert' : 'delete') + (axis === 'row' ? 'Rows' : 'Cols')
      adjustAllFormulas(wb, band ?? ({ kind, sheetId, at, count } as StructuralChange))
      adjustPivotsForBand(wb, { kind, sheetId, at, count } as StructuralChange, (r) => adjustRangeForBand(r, axis, at, count, insert))
      if (insert && axis === 'row' && tableUpkeep) dressInsertedRows(wb, sheetId, at, count)
    }),
    o(opts)
  )
}

/**
 * Excel's "You can't change part of an array" for whole-line edits, checked before anything
 * changes: an insert strictly inside a legacy (CSE) array's rows / columns, or a delete of some but
 * not all of them, is refused. Inserting at or outside an array's edges moves it whole (its range
 * follows its cells, see CellMap.syncArrayRanges); deleting lines holding all of it deletes it.
 */
function assertBandKeepsArrays(sheet: Sheet, axis: 'row' | 'col', at: number, count: number, insert: boolean): void {
  const last = at + count - 1
  for (const ar of sheet.arrayRanges()) {
    const s = ar.start[axis]
    const e = ar.end[axis]
    const cuts = insert ? at > s && at <= e : at <= e && last >= s && (s < at || e > last)
    if (cuts) throw partOfArrayAt(sheet, ar)
  }
}

export const insertRows = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'row', at, count, true, opts)
export const deleteRows = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'row', at, count, false, opts)
export const insertCols = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'col', at, count, true, opts)
export const deleteCols = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'col', at, count, false, opts)

/**
 * Drag whole rows / columns [from, from + count) so that they land before line `to` (Excel's
 * Shift+drag of headers, i.e. cut + Insert Cut Cells), as one undo step. References to the moved
 * lines follow them. `to` is a line index in the sheet BEFORE the move, outside the moved block.
 */
export function moveLines(wb: Workbook, sheetId: string, axis: 'row' | 'col', from: number, count: number, to: number, opts?: CmdOpts): void {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS
  if (count <= 0 || (to >= from && to <= from + count)) return
  if (from < 0 || from + count > max || to < 0 || to > max) throw new Error(`Invalid ${axis} move.`)
  const what = axis === 'row' ? 'rows' : 'columns'
  assertUnprotected(wb, sheetId)
  wb.reserveIds(sheetId, axis, 2 * count)
  wb.transact(opts?.label ?? `Move ${what}`, () => {
    // Table columns dragged to another place in their table keep their names (and their references).
    const tables = axis === 'col' ? movedTableColumns(wb.getSheet(sheetId)!, from, count, to) : new Map<string, TableDef>()
    // Make room at the target, move the lines' contents there, then close the gap they left.
    structural(wb, sheetId, axis, to, count, true, undefined, false)
    const src = to < from ? from + count : from
    const band = (at: number): RangeAddress =>
      axis === 'row' ? { start: { row: at, col: 0 }, end: { row: at + count - 1, col: MAX_COLS - 1 } } : { start: { row: 0, col: at }, end: { row: MAX_ROWS - 1, col: at + count - 1 } }
    moveRange(wb, sheetId, band(src), sheetId, band(to).start)
    // Sizes / hidden flags travel with their lines (moveRange moves cells, styles and notes).
    const sheet = wb.getSheet(sheetId)!
    const sizes = axis === 'row' ? sheet.rowHeights : sheet.colWidths
    const hidden = axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols
    for (let i = 0; i < count; i++) {
      const size = sizes.get(src + i)
      const isHidden = hidden.has(src + i)
      if (axis === 'row') {
        wb.setRowHeight(sheetId, to + i, size)
        wb.setRowHidden(sheetId, to + i, isHidden)
      } else {
        wb.setColWidth(sheetId, to + i, size, sheet.bestFit.has(src + i))
        wb.setColHidden(sheetId, to + i, isHidden)
      }
    }
    structural(wb, sheetId, axis, src, count, false, undefined, axis === 'col' && !tables.size)
    if (tables.size) wb.setSheetProp(sheetId, 'tables', sheet.props.tables.map((t) => {
      const kept = tables.get(t.id)
      return kept ? { ...kept, columns: kept.columns.map((c) => t.columns.find((x) => x.name === c.name) ?? c) } : t
    }))
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Rows / columns sizing & visibility
// ---------------------------------------------------------------------------

export function setColWidths(wb: Workbook, sheetId: string, from: number, to: number, width: number | undefined, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Column width', () => {
    for (let c = from; c <= to; c++) wb.setColWidth(sheetId, c, width)
  }, o(opts))
}

export function setRowHeights(wb: Workbook, sheetId: string, from: number, to: number, height: number | undefined, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Row height', () => {
    for (let r = from; r <= to; r++) wb.setRowHeight(sheetId, r, height)
  }, o(opts))
}

export function setHidden(wb: Workbook, sheetId: string, axis: 'row' | 'col', from: number, to: number, hidden: boolean, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? (hidden ? 'Hide' : 'Unhide'), () => {
    if (axis === 'row') wb.setRowsHidden(sheetId, from, to, hidden)
    else for (let i = from; i <= to; i++) wb.setColHidden(sheetId, i, hidden)
  }, o(opts))
}

export function setSheetProps(wb: Workbook, sheetId: string, patch: Partial<SheetProps>, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Sheet settings', () => {
    for (const [k, v] of Object.entries(patch)) wb.setSheetProp(sheetId, k as keyof SheetProps, v as never)
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Sheets
// ---------------------------------------------------------------------------

export function uniqueSheetName(wb: Workbook, base = 'Sheet'): string {
  if (!wb.getSheetByName(base) && base !== 'Sheet' && !isReservedSheetName(base)) return base
  for (let i = 1; ; i++) {
    // Sheet names are limited to 31 characters: truncate the base to make room for " (n)".
    const suffix = ` (${i + 1})`
    const name = base === 'Sheet' ? `Sheet${i}` : `${base.slice(0, 31 - suffix.length).trimEnd()}${suffix}`
    if (!wb.getSheetByName(name)) return name
  }
}

const INVALID_SHEET_CHARS = /[\\/?*[\]:]/
/** Excel opens files with a sheet of this name, but lets nobody type it. */
export const isReservedSheetName = (name: string): boolean => name.trim().toLowerCase() === 'history'

export function validateSheetName(wb: Workbook, name: string, exceptId?: string): string | null {
  if (!name.trim()) return 'Sheet name cannot be blank.'
  if (name.length > 31) return 'Sheet name cannot exceed 31 characters.'
  if (INVALID_SHEET_CHARS.test(name)) return 'Sheet name cannot contain \\ / ? * [ ] :'
  if (name.startsWith("'") || name.endsWith("'")) return 'Sheet name cannot begin or end with an apostrophe.'
  const existing = wb.getSheetByName(name)
  if (existing && existing.id !== exceptId) return 'That sheet name is already taken.'
  if (isReservedSheetName(name) && existing?.name !== name) return 'Excel reserves the name "History". Choose another one.'
  return null
}

export function addSheet(wb: Workbook, name?: string, index?: number, opts?: CmdOpts): Sheet {
  const finalName = name ?? uniqueSheetName(wb)
  const err = validateSheetName(wb, finalName)
  if (err) throw new Error(err)
  const sheet = new Sheet(newId('sheet'), finalName), font = wb.props.defaultFont
  Object.assign(sheet.props, { defaultColWidth: standardPixels(digitPixels(font)), defaultRowHeight: standardRowPixels(font) })
  wb.transact(opts?.label ?? 'Insert sheet', () => wb.insertSheet(sheet, index ?? wb.sheets.length), o(opts))
  return sheet
}

export function renameSheet(wb: Workbook, sheetId: string, name: string, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const err = validateSheetName(wb, name, sheetId)
  if (err) throw new Error(err)
  const oldName = sheet.name
  if (oldName === name) return
  assertStructure(wb)
  wb.transact(opts?.label ?? 'Rename sheet', () => wb.unguarded(() => {
    wb.setSheetProp(sheetId, 'name', name)
    const change: StructuralChange = { kind: 'renameSheet', sheetId, oldName, newName: name }
    wb.noteStructural(change)
    adjustAllFormulas(wb, change)
    // Internal hyperlinks ("#Sheet2!A1", "#'My Sheet'!A1") follow the sheet like formula references.
    for (const s of wb.sheets) {
      for (const [key, link] of [...s.hyperlinks]) {
        const target = renameLinkTarget(link.target, oldName, name)
        if (target !== null) wb.setHyperlink(s.id, Math.floor(key / MAX_COLS), key % MAX_COLS, { ...link, target })
      }
    }
  }), o(opts))
}

/** Split an internal hyperlink target "#Sheet!Ref" / "#'My Sheet'!Ref" into its sheet name and the rest. */
export function parseInternalLink(target: string): { sheet: string; ref: string } | null {
  if (!target.startsWith('#')) return null
  const body = target.slice(1)
  if (body.startsWith("'")) {
    let i = 1
    let name = ''
    while (i < body.length) {
      if (body[i] === "'") {
        if (body[i + 1] === "'") {
          name += "'"
          i += 2
          continue
        }
        break
      }
      name += body[i++]
    }
    if (body[i] !== "'" || body[i + 1] !== '!') return null
    return { sheet: name, ref: body.slice(i + 2) }
  }
  const bang = body.indexOf('!')
  if (bang <= 0) return null
  return { sheet: body.slice(0, bang), ref: body.slice(bang + 1) }
}

/** New target for an internal hyperlink after a sheet rename, or null when it doesn't point at `oldName`. */
function renameLinkTarget(target: string, oldName: string, newName: string): string | null {
  const parsed = parseInternalLink(target)
  if (!parsed || parsed.sheet.toLowerCase() !== oldName.toLowerCase()) return null
  return `#${quoteSheetName(newName)}!${parsed.ref}`
}

export function deleteSheet(wb: Workbook, sheetId: string, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  if (wb.sheets.filter((s) => !s.props.hidden).length <= 1 && !sheet.props.hidden) throw new Error('A workbook must contain at least one visible sheet.')
  assertStructure(wb)
  wb.transact(opts?.label ?? 'Delete sheet', () => wb.unguarded(() => {
    const change: StructuralChange = { kind: 'deleteSheet', sheetId, name: sheet.name }
    keepPivotData(wb, { sheetId })
    releasePivotCharts(wb, sheet.props.pivots ?? [])
    adjustAllFormulas(wb, change)
    breakPivotSources(wb, sheetId)
    // Names scoped to the deleted sheet go with it (like Excel).
    if (wb.names.some((n) => n.scopeSheetId === sheetId)) wb.setNames(wb.names.filter((n) => n.scopeSheetId !== sheetId))
    // Internal hyperlinks to the deleted sheet are left as they are: like Excel, a link location is
    // plain text, so it simply stops resolving (and works again if a sheet of that name comes back).
    wb.removeSheet(sheetId)
    wb.noteStructural(change)
  }), o(opts))
}

export function duplicateSheet(wb: Workbook, sheetId: string, opts?: CmdOpts): Sheet {
  const src = wb.getSheet(sheetId)!
  const copy = new Sheet(newId('sheet'), uniqueSheetName(wb, src.name))
  copy.props = structuredClone({ ...src.props, name: copy.props.name })
  const { tables, names: tableNames } = duplicateTables(wb, copy.props.tables)
  copy.props.tables = tables
  copy.props.pivots = duplicatePivots(wb, copy.props.pivots) // fresh ids, unique names
  // PivotCharts beside their table show the copied one.
  const pivotIds = new Map((src.props.pivots ?? []).map((p, i) => [p.id, copy.props.pivots![i].id]))
  if (pivotIds.size) copy.props.charts = copy.props.charts.map((c) => (c.pivot && pivotIds.has(c.pivot.id) ? { ...c, pivot: { ...c.pivot, id: pivotIds.get(c.pivot.id)! } } : c))
  for (const [k, c] of src.cells) {
    // Cells showing part of a dynamic array keep only their style: the copied anchor spills again.
    // Copying the values would block that spill (#SPILL!).
    if (c.spillParent && c.formula === undefined && !c.arrayRange) {
      if (c.styleId) copy.cells.set(k, { value: null, styleId: c.styleId })
    } else copy.cells.set(k, { ...c, value: c.value, spillParent: undefined })
  }
  for (const [k, v] of src.rowHeights) copy.rowHeights.set(k, v)
  for (const [k, v] of src.colWidths) copy.colWidths.set(k, v)
  for (const v of src.hiddenRows) copy.hiddenRows.add(v)
  for (const v of src.hiddenCols) copy.hiddenCols.add(v)
  for (const v of src.bestFit) copy.bestFit.add(v)
  for (const [k, v] of src.rowStyles) copy.rowStyles.set(k, v)
  for (const [k, v] of src.colStyles) copy.colStyles.set(k, v)
  const copied = commentCopier(wb)
  for (const [k, v] of src.comments) { const a = keyToAddress(k); copy.comments.set(k, copied(v, copy.id, a.row, a.col)) }
  for (const [k, v] of src.hyperlinks) copy.hyperlinks.set(k, { ...v })
  assertStructure(wb)
  wb.transact(opts?.label ?? 'Duplicate sheet', () => wb.unguarded(() => {
    wb.insertSheet(copy, wb.sheetIndex(sheetId) + 1)
    wb.noteCopy(sheetId, copy.id)
    retargetTables(wb, copy, tableNames)
    duplicateSlicers(wb, copy, new Map([...pivotIds, ...src.props.tables.flatMap((t, i) => (tables[i] ? [[t.id, tables[i].id] as const] : []))]))
    // Charts, linked pictures, texts and controls of the sheet's own cells show the copy's.
    if (wb.engine) {
      const engine = wb.engine, to: StructuralChange = { kind: 'renameSheet', sheetId: copy.id, oldName: src.name, newName: copy.name }
      setObjectRefs(wb, copy, (f) => engine.adjustFormula(f, copy.id, to))
    }
    // Like Excel, sheet-scoped names are copied to the new sheet, re-pointed at the copy.
    const local = wb.names.filter((n) => n.scopeSheetId === sheetId)
    if (local.length) {
      const engine = wb.engine
      const repoint: StructuralChange = { kind: 'renameSheet', sheetId: copy.id, oldName: src.name, newName: copy.name }
      const copies = local.map((n) => ({ ...n, scopeSheetId: copy.id, formula: engine ? engine.adjustFormula(n.formula, copy.id, repoint) : n.formula }))
      wb.setNames([...wb.names, ...copies])
    }
  }), o(opts))
  return copy
}

// ---------------------------------------------------------------------------
// Copy / paste / move
// ---------------------------------------------------------------------------

export type PasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'valuesAndFormats' | 'noBorders'

export interface ClipboardCell {
  value: CellValue
  formula?: string
  styleId?: number
  /** The legacy (CSE) array formula this cell belongs to, in source coordinates. */
  arrayRange?: RangeAddress
}

/** A snapshot of a range, independent of later edits (what Ctrl+C captures). */
export interface ClipboardData {
  sourceSheetId: string
  source: RangeAddress
  cells: (ClipboardCell | null)[][]
  merges: RangeAddress[]
  /** Comments (notes) and hyperlinks in the range, at offsets from the source top-left. Pasted by 'all' / 'noBorders'. */
  notes?: ClipboardNote[]
  /** Only some lines were copied (visible cells): the sheet row / column of each clip row / column. */
  rows?: number[]
  cols?: number[]
  formats?: ClipRule<ConditionalFormat>[]
  validations?: ClipRule<DataValidation>[]
  /** Width of each copied column (undefined = standard width). */
  widths?: (number | undefined)[]
  /** Drawing objects on the copied cells (withObjects). */
  objects?: ClipObjects
}

export interface ClipboardNote {
  /** Offset from the top-left of the copied range. */
  row: number
  col: number
  comment?: Comment
  link?: Hyperlink
}

/**
 * `lines`: copy only these rows / columns of the range (ascending); they land next to each other.
 * The results of a data table are copied as values, as in Excel; `toMove` keeps its formula.
 */
export function snapshotRange(wb: Workbook, sheetId: string, range: RangeAddress, lines?: { rows?: number[]; cols?: number[] }, toMove = false): ClipboardData {
  const sheet = wb.getSheet(sheetId)!
  const size = rangeSize(range)
  const rowsOnly = lines?.rows && lines.rows.length < size.rows ? lines.rows : undefined
  const colsOnly = lines?.cols && lines.cols.length < size.cols ? lines.cols : undefined
  const rows = rowsOnly?.length ?? size.rows
  const cols = colsOnly?.length ?? size.cols
  const cells: (ClipboardCell | null)[][] = []
  for (let i = 0; i < rows; i++) {
    const row: (ClipboardCell | null)[] = []
    const r = rowsOnly ? rowsOnly[i] : range.start.row + i
    for (let j = 0; j < cols; j++) {
      const col = colsOnly ? colsOnly[j] : range.start.col + j
      // peek: a read never turns typed cells into objects
      const c = sheet.cells.peek(cellKey(r, col))
      if (!c) row.push(null)
      else {
        // The effective format (own, else row / column style): a paste reproduces how the cell looks.
        // A hidden formula stays behind: its result is copied.
        const formula = !toMove && (tableBox(c) || (c.formula !== undefined && isFormulaHidden(wb, sheet, r, col))) ? undefined : c.formula
        const cc: ClipboardCell = { value: c.value, formula, styleId: sheet.styleIdAt(r, col) || undefined }
        if (c.arrayRange && formula !== undefined) cc.arrayRange = structuredClone(c.arrayRange)
        row.push(cc)
      }
    }
    cells.push(row)
  }
  /** Position in the copy, or -1 for a line left out. */
  const at = (only: number[] | undefined, first: number, line: number) => (only ? only.indexOf(line) : line - first)
  const merges = sheet.props.merges.filter(
    (m) => m.start.row >= range.start.row && m.end.row <= range.end.row && m.start.col >= range.start.col && m.end.col <= range.end.col
  ).flatMap((m) => {
    if (!rowsOnly && !colsOnly) return [m]
    const r1 = at(rowsOnly, range.start.row, m.start.row), r2 = at(rowsOnly, range.start.row, m.end.row)
    const c1 = at(colsOnly, range.start.col, m.start.col), c2 = at(colsOnly, range.start.col, m.end.col)
    // A merge survives when all its lines were copied.
    if (r1 < 0 || c1 < 0 || r2 - r1 !== m.end.row - m.start.row || c2 - c1 !== m.end.col - m.start.col) return []
    return [{ start: { row: range.start.row + r1, col: range.start.col + c1 }, end: { row: range.start.row + r2, col: range.start.col + c2 } }]
  })
  const notes: ClipboardNote[] = collectKeyed(sheet, range).flatMap((n) => {
    const row = at(rowsOnly, range.start.row, n.row), col = at(colsOnly, range.start.col, n.col)
    if (row < 0 || col < 0) return []
    return [{ row, col, ...(n.comment ? { comment: structuredClone(n.comment) } : {}), ...(n.link ? { link: { ...n.link } } : {}) }]
  })
  const formats = captureFormats(wb, sheet.props.conditionalFormats, range, rowsOnly, colsOnly)
  const validations = captureValidations(wb, sheet.props.dataValidations, range, rowsOnly, colsOnly)
  const widths = Array.from({ length: cols }, (_, j) => sheet.colWidths.get(colsOnly ? colsOnly[j] : range.start.col + j))
  return {
    sourceSheetId: sheetId, source: range, cells, merges, notes,
    ...(rowsOnly ? { rows: rowsOnly } : {}), ...(colsOnly ? { cols: colsOnly } : {}),
    ...(formats.length ? { formats } : {}), ...(validations.length ? { validations } : {}),
    ...(widths.some((w) => w !== undefined) ? { widths } : {})
  }
}

/** The sheet cell a clip cell was copied from. */
export const clipAddress = (clip: ClipboardData, row: number, col: number): CellAddress => ({
  row: clip.rows ? clip.rows[row] : clip.source.start.row + row,
  col: clip.cols ? clip.cols[col] : clip.source.start.col + col
})

/**
 * Paste a snapshot at `dest` (top-left). If `dest` is a larger range that is a
 * multiple of the clip size, the clip is tiled (like Excel).
 */
export function pasteRange(
  wb: Workbook,
  sheetId: string,
  dest: RangeAddress,
  clip: ClipboardData,
  mode: PasteMode = 'all',
  transpose = false,
  opts?: CmdOpts
): RangeAddress {
  const copied = commentCopier(wb)
  const srcRows = clip.cells.length
  const srcCols = clip.cells[0]?.length ?? 0
  const h = transpose ? srcCols : srcRows
  const w = transpose ? srcRows : srcCols
  const d = rangeSize(dest)
  const tilesR = d.rows % h === 0 ? d.rows / h : 1
  const tilesC = d.cols % w === 0 ? d.cols / w : 1
  const sheet = wb.getSheet(sheetId)!
  const engine = wb.engine
  const covered: RangeAddress = {
    start: dest.start,
    end: { row: Math.min(MAX_ROWS - 1, dest.start.row + h * tilesR - 1), col: Math.min(MAX_COLS - 1, dest.start.col + w * tilesC - 1) }
  }
  // Only a paste that changes contents is refused over part of a legacy array: formats may change
  // on any part of one, as in Excel.
  if (mode !== 'formats') assertWholeArrays(sheet, covered)
  // Onto a protected sheet only what may be there: contents and formats of unlocked cells.
  const guard = wb.guards ? protectionOf(sheet) : null
  /** A copied cell's array range at its paste position, when its whole array was copied (not transposed) and fits. */
  const pastedArray = (ar: RangeAddress | undefined, dr: number, dc: number): RangeAddress | undefined => {
    if (!ar || transpose || clip.rows || clip.cols || !rangeInside(ar, clip.source)) return undefined
    const r = shiftRange(ar, dr, dc)
    return r.end.row < MAX_ROWS && r.end.col < MAX_COLS ? r : undefined
  }
  wb.transact(opts?.label ?? 'Paste', () => {
    for (let tr = 0; tr < tilesR; tr++) {
      for (let tc = 0; tc < tilesC; tc++) {
        for (let i = 0; i < h; i++) {
          for (let j = 0; j < w; j++) {
            const src = transpose ? clip.cells[j][i] : clip.cells[i][j]
            const row = dest.start.row + tr * h + i
            const col = dest.start.col + tc * w + j
            if (row >= MAX_ROWS || col >= MAX_COLS) continue
            const srcAddr = clipAddress(clip, transpose ? j : i, transpose ? i : j)
            const existing = sheet.cells.peek(cellKey(row, col))
            let formula = src?.formula
            if (formula !== undefined && engine) formula = engine.translateFormula(formula, srcAddr, { row, col })
            let data: CellData | undefined
            switch (mode) {
              case 'all':
              case 'noBorders': {
                let styleId = src?.styleId
                if (mode === 'noBorders' && styleId) styleId = wb.styles.intern({ ...wb.styles.get(styleId), border: undefined })
                if (src) styleId = wb.ownStyleId(sheet, row, col, styleId ?? 0) || undefined
                data = src ? { value: formula !== undefined ? null : src.value, formula, styleId } : undefined
                const ar = pastedArray(src?.arrayRange, row - srcAddr.row, col - srcAddr.col)
                if (data && ar) data.arrayRange = ar
                break
              }
              case 'values':
                data = { value: src?.value ?? null, styleId: existing?.styleId }
                break
              case 'formulas': {
                data = { value: formula !== undefined ? null : (src?.value ?? null), formula, styleId: existing?.styleId }
                const ar = pastedArray(src?.arrayRange, row - srcAddr.row, col - srcAddr.col)
                if (ar) data.arrayRange = ar
                break
              }
              case 'formats': {
                const own = src ? wb.ownStyleId(sheet, row, col, src.styleId ?? 0) || undefined : undefined
                data = existing ? { ...toCellData(existing), styleId: own } : own ? { value: null, styleId: own } : undefined
                break
              }
              case 'valuesAndFormats':
                data = src ? { value: src.value, styleId: wb.ownStyleId(sheet, row, col, src.styleId ?? 0) || undefined } : undefined
                break
            }
            if (data && !data.styleId) delete data.styleId
            if (data && data.formula === undefined) delete data.formula
            wb.setCell(sheetId, row, col, data)
          }
        }
        if (!guard && (mode === 'all' || mode === 'formats')) {
          // The pasted block replaces the merge layout of the area it covers.
          const tile: RangeAddress = {
            start: { row: dest.start.row + tr * h, col: dest.start.col + tc * w },
            end: { row: Math.min(MAX_ROWS - 1, dest.start.row + tr * h + h - 1), col: Math.min(MAX_COLS - 1, dest.start.col + tc * w + w - 1) }
          }
          const dr = tile.start.row - clip.source.start.row
          const dc = tile.start.col - clip.source.start.col
          const moved = transpose
            ? []
            : clip.merges
                .map((m) => ({ start: { row: m.start.row + dr, col: m.start.col + dc }, end: { row: m.end.row + dr, col: m.end.col + dc } }))
                .filter((m) => m.end.row < MAX_ROWS && m.end.col < MAX_COLS)
          const keep = sheet.props.merges.filter((m) => !rangesIntersect(m, tile) && !moved.some((n) => rangesIntersect(m, n)))
          if (moved.length || keep.length !== sheet.props.merges.length) wb.setSheetProp(sheetId, 'merges', [...keep, ...moved])
        }
        if ((mode === 'all' || mode === 'noBorders') && clip.notes) {
          // Paste All brings the notes and hyperlinks along, replacing those in the pasted area
          // (Paste Values / Formulas / Formats leave the destination's notes alone, like Excel).
          const top = dest.start.row + tr * h
          const left = dest.start.col + tc * w
          const tile: RangeAddress = { start: { row: top, col: left }, end: { row: Math.min(MAX_ROWS - 1, top + h - 1), col: Math.min(MAX_COLS - 1, left + w - 1) } }
          const comments = permits(guard, 'allowEditObjects'), links = permits(guard, 'allowInsertHyperlinks')
          if (comments) clearRange(wb, sheetId, tile, 'comments')
          if (links) clearRange(wb, sheetId, tile, 'hyperlinks')
          for (const n of clip.notes) {
            const row = top + (transpose ? n.col : n.row)
            const col = left + (transpose ? n.row : n.col)
            if (row >= MAX_ROWS || col >= MAX_COLS) continue
            if (n.comment && comments) wb.setComment(sheetId, row, col, copied(n.comment, sheetId, row, col))
            if (n.link && links) wb.setHyperlink(sheetId, row, col, { ...n.link })
          }
        }
      }
    }
    if (mode === 'all' && !transpose && clip.objects) pasteCellObjects(wb, sheetId, clip.objects, Array.from({ length: Math.min(1001, tilesR * tilesC) }, (_, k) => ({ row: dest.start.row + Math.floor(k / tilesC) * h, col: dest.start.col + (k % tilesC) * w })))
  }, o(opts))
  return {
    start: dest.start,
    end: { row: Math.min(MAX_ROWS - 1, dest.start.row + h * tilesR - 1), col: Math.min(MAX_COLS - 1, dest.start.col + w * tilesC - 1) }
  }
}

/** Prefix every sheet-less cell/range reference in the formula with `sheetName`. */
function qualifyRefs(formula: string, sheetName: string): string {
  let changed = false
  const out = tokenize(formula).map((t) => {
    if (t.type !== 'ref' || !t.ref || t.ref.sheet !== undefined || t.ref.kind === 'error') return t.text
    changed = true
    return formatRefInfo({ ...t.ref, sheet: sheetName }, quoteSheetName)
  })
  return changed ? out.join('') : formula
}

function* fromSheetStyles(wb: Workbook, sheetId: string, axis: 'row' | 'col', from: number, to: number): Generator<[number, number]> {
  const sheet = wb.getSheet(sheetId)!
  const map = axis === 'row' ? sheet.rowStyles : sheet.colStyles
  for (const [i, id] of map) if (i >= from && i <= to) yield [i, id]
}

export interface KeyedNote {
  row: number
  col: number
  comment?: Comment
  link?: Hyperlink
}

/** Comments and hyperlinks anchored inside `range`. */
export function collectKeyed(sheet: Sheet, range: RangeAddress): KeyedNote[] {
  const out = new Map<number, KeyedNote>()
  const inside = (key: number) => {
    const r = Math.floor(key / MAX_COLS), c = key % MAX_COLS
    return r >= range.start.row && r <= range.end.row && c >= range.start.col && c <= range.end.col
  }
  const entry = (key: number) => {
    let e = out.get(key)
    if (!e) out.set(key, (e = { row: Math.floor(key / MAX_COLS), col: key % MAX_COLS }))
    return e
  }
  for (const [k, v] of sheet.comments) if (inside(k)) entry(k).comment = v
  for (const [k, v] of sheet.hyperlinks) if (inside(k)) entry(k).link = v
  return [...out.values()]
}

const shiftRange = (r: RangeAddress, dRow: number, dCol: number): RangeAddress => ({
  start: { row: r.start.row + dRow, col: r.start.col + dCol },
  end: { row: r.end.row + dRow, col: r.end.col + dCol }
})

/** Cut + paste: moves cells and rewrites references that pointed at them. */
export function moveRange(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, toTopLeft: CellAddress, opts?: CmdOpts): void {
  const clip = snapshotRange(wb, fromSheetId, from, undefined, true)
  const dRow = toTopLeft.row - from.start.row
  const dCol = toTopLeft.col - from.start.col
  if (dRow === 0 && dCol === 0 && fromSheetId === toSheetId) return
  const size = rangeSize(from)
  const dest = { start: toTopLeft, end: { row: toTopLeft.row + size.rows - 1, col: toTopLeft.col + size.cols - 1 } }
  if (dest.start.row < 0 || dest.start.col < 0 || dest.end.row >= MAX_ROWS || dest.end.col >= MAX_COLS) throw new Error('The destination is outside the sheet.')
  // Like Excel: a legacy array moves only whole, and nothing may overwrite part of one.
  assertWholeArrays(wb.getSheet(fromSheetId)!, from)
  assertWholeArrays(wb.getSheet(toSheetId)!, dest, fromSheetId === toSheetId ? from : undefined)
  assertTablesMovable(wb, fromSheetId, from, toSheetId, dest)
  if (fromSheetId !== toSheetId) assertDataTablesStay(wb, fromSheetId, from)
  assertUnlocked(wb, fromSheetId, from)
  assertUnlocked(wb, toSheetId, dest)
  const notes = collectKeyed(wb.getSheet(fromSheetId)!, from), guarded = wb.guards
  wb.transact(opts?.label ?? 'Move cells', () => wb.unguarded(() => {
    const colStyles = isFullCols(from) ? [...fromSheetStyles(wb, fromSheetId, 'col', from.start.col, from.end.col)] : []
    const rowStyles = isFullRows(from) ? [...fromSheetStyles(wb, fromSheetId, 'row', from.start.row, from.end.row)] : []
    const pivots = dropPivotsIn(wb, fromSheetId, from, true)
    clearRange(wb, fromSheetId, from, 'all')
    clearRange(wb, toSheetId, dest, 'comments')
    clearRange(wb, toSheetId, dest, 'hyperlinks')
    for (const [c, id] of colStyles) wb.setColStyle(toSheetId, c + dCol, id)
    for (const [r, id] of rowStyles) wb.setRowStyle(toSheetId, r + dRow, id)
    // Comments and hyperlinks travel with their cells.
    for (const n of notes) {
      const row = n.row + dRow, col = n.col + dCol
      if (n.comment) wb.setComment(toSheetId, row, col, n.comment)
      if (n.link) wb.setHyperlink(toSheetId, row, col, n.link)
    }
    const fromSheet = wb.getSheet(fromSheetId)!
    wb.setSheetProp(fromSheetId, 'merges', fromSheet.props.merges.filter((m) => !rangesIntersect(m, from)))
    // Moved formulas keep their references exactly (no relative shift) — paste raw. Across sheets,
    // unqualified references must keep pointing at the source sheet, so qualify them first.
    const toSheet = wb.getSheet(toSheetId)!
    const sourceName = fromSheetId !== toSheetId ? fromSheet.name : undefined
    clip.cells.forEach((row, i) =>
      row.forEach((c, j) => {
        const formula = c?.formula !== undefined && sourceName !== undefined ? qualifyRefs(c.formula, sourceName) : c?.formula
        const styleId = c ? wb.ownStyleId(toSheet, dest.start.row + i, dest.start.col + j, c.styleId ?? 0) || undefined : undefined
        const data: CellData | undefined = c ? { value: formula !== undefined ? null : c.value, formula, styleId } : undefined
        if (data && data.formula === undefined) delete data.formula
        if (data && !data.styleId) delete data.styleId
        if (data && c?.arrayRange) data.arrayRange = shiftRange(c.arrayRange, dRow, dCol)
        wb.setCell(toSheetId, dest.start.row + i, dest.start.col + j, data)
      })
    )
    const moved = clip.merges.map((m) => ({ start: { row: m.start.row + dRow, col: m.start.col + dCol }, end: { row: m.end.row + dRow, col: m.end.col + dCol } }))
    if (moved.length) wb.setSheetProp(toSheetId, 'merges', [...toSheet.props.merges.filter((m) => !moved.some((n) => rangesIntersect(m, n))), ...moved])
    // Sparklines drawn in the moved cells travel with them.
    moveSparklineLocations(wb, fromSheetId, from, toSheetId, dRow, dCol)
    moveCellObjects(wb, fromSheetId, from, toSheetId, dRow, dCol, guarded)
    moveTables(wb, fromSheetId, from, toSheetId, dRow, dCol)
    moveWatches(wb, fromSheetId, from, toSheetId, dRow, dCol)
    if (fromSheetId === toSheetId) moveProtectedRanges(wb, fromSheetId, from, dRow, dCol)
    moveScenarios(wb, fromSheetId, from, toSheetId, dRow, dCol)
    const change: StructuralChange = { kind: 'moveRange', sheetId: fromSheetId, from, toSheetId, dRow, dCol }
    wb.noteStructural(change)
    adjustAllFormulas(wb, change)
    adjustPivotsForMove(wb, change, pivots)
  }), o(opts))
}

/** Insert > Cells: the cells of `range` and those behind them move right or down. */
export function insertCells(wb: Workbook, sheetId: string, range: RangeAddress, shift: 'right' | 'down', opts?: CmdOpts): void {
  const last = lastWithObjects(wb.getSheet(sheetId)!), { start, end } = range, size = rangeSize(range)
  if (!last || last.row < start.row || last.col < start.col) return
  const block: RangeAddress = shift === 'right' ? { start, end: { row: end.row, col: Math.max(end.col, last.col) } } : { start, end: { row: Math.max(end.row, last.row), col: end.col } }
  moveRange(wb, sheetId, block, sheetId, shift === 'right' ? { row: start.row, col: Math.min(MAX_COLS - 1, start.col + size.cols) } : { row: Math.min(MAX_ROWS - 1, start.row + size.rows), col: start.col }, { label: 'Insert cells', ...opts })
}

/** Delete > Cells: what is on them goes, and the cells behind them move left or up. */
export function deleteCells(wb: Workbook, sheetId: string, range: RangeAddress, shift: 'left' | 'up', opts?: CmdOpts): void {
  const last = lastWithObjects(wb.getSheet(sheetId)!), { start, end } = range
  if (!last) return
  wb.transact(opts?.label ?? 'Delete cells', () => {
    clearRange(wb, sheetId, range, 'all')
    deleteCellObjects(wb, sheetId, range)
    const block: RangeAddress = shift === 'left'
      ? { start: { row: start.row, col: end.col + 1 }, end: { row: end.row, col: Math.max(end.col + 1, last.col) } }
      : { start: { row: end.row + 1, col: start.col }, end: { row: Math.max(end.row + 1, last.row), col: end.col } }
    if (block.start.row < MAX_ROWS && block.start.col < MAX_COLS) moveRange(wb, sheetId, block, sheetId, start)
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Misc helpers used by UI and tools
// ---------------------------------------------------------------------------

/**
 * The text shown in the formula bar / in-cell editor for a cell, written as the region does (formulas too). Pass the cell's effective
 * number format so dates, times and percentages are shown the way Excel's formula bar does
 * ("1/2/2024", "1:30:00 PM", "5%") instead of raw serials; the text re-parses to the same value.
 */
export function editText(cell: Cell | undefined, numberFormat?: string, links?: readonly WorkbookLink[]): string {
  if (!cell) return ''
  const r = region()
  if (cell.formula !== undefined) return localFormula('=' + showLinks(links, cell.formula), r)
  const v = cell.value
  if (v === null) return ''
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'object') return shownError(v)
  if (typeof v === 'string') {
    const looksParsed = parseInput(v)
    return looksParsed.value !== v || looksParsed.formula !== undefined ? "'" + v : v
  }
  if (!Number.isFinite(v)) return String(v)
  const kind = formatKind(numberFormat)
  const num15 = (n: number) => { const s = String(parseFloat(n.toPrecision(15))); return r.decimal === '.' ? s : s.replace('.', r.decimal) }
  if (kind === 'percent') return num15(v * 100) + '%'
  if (r !== US && (kind === 'date' || kind === 'time') && v >= 0 && v < 2958466) {
    // Written so that it reads as the same value: the whole year, and a colon where the dot also separates dates.
    const typed = { ...r, shortDate: r.shortDate.replace(/y+/, 'yyyy'), timeSep: r.timeSep === r.dateSep ? ':' : r.timeSep }
    const time = () => formatNumber(v, /AM/.test(r.longTime) ? 'h:mm:ss AM/PM' : r.longTime, typed).text
    if (kind === 'time' && v < 1) return time()
    if (v >= 1) return formatNumber(Math.floor(v), 'm/d/yyyy', typed).text + (Math.round((v % 1) * 86400) ? ' ' + time() : '')
  }
  if ((kind === 'date' || kind === 'time') && v >= 0 && v < 2958466) {
    const p = serialToParts(v)
    const h12 = p.hour % 12 || 12
    const time = `${h12}:${String(p.minute).padStart(2, '0')}:${String(p.second).padStart(2, '0')} ${p.hour < 12 ? 'AM' : 'PM'}`
    const hasTime = p.hour || p.minute || p.second
    if (kind === 'time' && v < 1) return time
    if (v >= 1) return `${p.month}/${p.day}/${p.year}${hasTime ? ' ' + time : ''}`
  }
  // Like Excel's formula bar: at most 15 significant digits (0.1+0.2 shows as 0.3).
  return num15(v)
}

function formatKind(fmt: string | undefined): 'date' | 'time' | 'percent' | null {
  if (!fmt || fmt === 'General') return null
  fmt = fmt.replace(/AM\/PM|A\/P/gi, '')
  if (isDateFormat(fmt)) return 'date'
  const bare = fmt.split(';')[0].replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, (b) => (/^\[(h+|m+|s+)\]$/i.test(b) ? 'h' : ''))
  if (/[hs]/i.test(bare) && !/[0#?]/.test(bare)) return 'time'
  if (bare.includes('%')) return 'percent'
  return null
}

export { cellKey, normalizeRange }

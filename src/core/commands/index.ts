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
  MAX_COLS,
  MAX_ROWS,
  normalizeRange,
  quoteSheetName,
  rangeSize,
  rangesIntersect,
  type CellAddress,
  type RangeAddress
} from '../model/address'
import { Sheet } from '../model/sheet'
import { toCellData, newId, type ChangeOrigin, type Workbook } from '../model/workbook'
import type { BorderEdge, Cell, CellData, CellStyle, CellValue, ChartDef, Comment, Hyperlink, SheetProps, SortKey, StructuralChange, TableDef } from '../model/types'
import { formatRefInfo, tokenize } from '../engine/tokenizer'
import { parseInput, type ParseInputOptions } from './input'
import { adjustPivotsForBand, adjustPivotsForMove, breakPivotSources, duplicatePivots } from './pivot'
import { isDateFormat } from './fill'
import { shiftBreaks } from './print'
import { adjustSparklineSources, moveSparklineLocations, shiftSparklineLocations } from './sparklines'
import { serialToParts } from '../model/dates'

export { parseInput } from './input'
export * from './pivot'
export * from './goalSeek'
export * from './flashFill'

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
  const existing = sheet.getCell(row, col)
  let styleId = existing?.styleId ?? sheet.styleIdAt(row, col)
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
      if (what === 'all' || what === 'contents' || what === 'formats') {
        for (const [a, cell] of [...sheet.cellsInRange(range)]) {
          if (what === 'all') wb.setCell(sheetId, a.row, a.col, undefined)
          else if (what === 'contents') wb.setCell(sheetId, a.row, a.col, cell.styleId ? { value: null, styleId: cell.styleId } : undefined)
          else {
            const d = toCellData(cell)
            delete d.styleId
            wb.setCell(sheetId, a.row, a.col, d)
          }
        }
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
        if (isFullCols(range)) {
          for (let c = range.start.col; c <= range.end.col; c++) wb.setColStyle(sheetId, c, wb.styles.apply(sheet.colStyles.get(c), patch))
        } else {
          for (let r = range.start.row; r <= range.end.row; r++) wb.setRowStyle(sheetId, r, wb.styles.apply(sheet.rowStyles.get(r), patch))
        }
        for (const [a, cell] of [...sheet.cellsInRange(range)]) wb.setCellStyleId(sheetId, a.row, a.col, wb.styles.apply(cell.styleId, patch))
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
  wb.transact(
    opts?.label ?? 'Merge cells',
    () => {
      const targets: RangeAddress[] =
        mode === 'across'
          ? Array.from({ length: rangeSize(range).rows }, (_, i) => ({
              start: { row: range.start.row + i, col: range.start.col },
              end: { row: range.start.row + i, col: range.end.col }
            }))
          : [range]
      let merges = sheet.props.merges.filter((m) => !targets.some((t) => rangesIntersect(m, t)))
      for (const t of targets) {
        const { rows, cols } = rangeSize(t)
        if (rows * cols < 2) continue
        // Excel keeps only the top-left value.
        for (const [a] of [...sheet.cellsInRange(t)]) {
          if (a.row === t.start.row && a.col === t.start.col) continue
          const cell = sheet.getCell(a.row, a.col)!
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
      return [axis === 'col' ? { ...t, range, columns: adjustTableColumns(t, at, count, insert) } : { ...t, range }]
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
  // Charts and pictures move with the cells they are anchored to.
  const moveAnchor = <T extends { anchor: ChartDef['anchor'] }>(item: T): T => {
    const pt = (q: ChartDef['anchor']['from'], end: boolean) => {
      let i = shiftIndex(q[axis], at, count, insert)
      if (i === null) i = end ? Math.max(0, at - 1) : at
      return { ...q, [axis]: i }
    }
    return { ...item, anchor: { from: pt(item.anchor.from, false), to: pt(item.anchor.to, true) } }
  }
  if (p.charts.length) wb.setSheetProp(sheet.id, 'charts', p.charts.map(moveAnchor))
  if (p.images.length) wb.setSheetProp(sheet.id, 'images', p.images.map(moveAnchor))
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
  const size = sizes.get(src)
  const band: RangeAddress =
    axis === 'row' ? { start: { row: src, col: 0 }, end: { row: src, col: MAX_COLS - 1 } } : { start: { row: 0, col: src }, end: { row: MAX_ROWS - 1, col: src } }
  // Cells whose style differs from what the line/cross-line defaults already give them.
  const styled: [number, number][] = []
  for (const [a, cell] of sheet.cellsInRange(band)) {
    if (!cell.styleId) continue
    const other = axis === 'row' ? a.col : a.row
    if (cell.styleId === (lineStyle ?? otherStyles.get(other) ?? 0)) continue
    styled.push([other, cell.styleId])
  }
  for (let i = at; i < at + count; i++) {
    if (lineStyle !== undefined) axis === 'row' ? wb.setRowStyle(sheet.id, i, lineStyle) : wb.setColStyle(sheet.id, i, lineStyle)
    if (size !== undefined) axis === 'row' ? wb.setRowHeight(sheet.id, i, size) : wb.setColWidth(sheet.id, i, size)
    for (const [other, styleId] of styled) {
      const row = axis === 'row' ? i : other
      const col = axis === 'row' ? other : i
      wb.setCell(sheet.id, row, col, { value: null, styleId })
    }
  }
}

/** New position of index `i` after inserting/deleting `count` lines at `at`; null when deleted. */
function shiftIndex(i: number, at: number, count: number, insert: boolean): number | null {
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

/** Rewrite every formula in the workbook (cells, names, CF, validation, charts) for a structural change. */
export function adjustAllFormulas(wb: Workbook, change: StructuralChange): void {
  const engine = wb.engine
  if (!engine) return
  for (const sheet of wb.sheets) {
    // Formula text only: every referenced cell moves with the change, so the cached values stay
    // valid (one batched undo op; the engine re-reads formulas for the structural change).
    const keys: number[] = []
    const texts: string[] = []
    const cells: Cell[] = []
    for (const [key, cell] of sheet.cells) {
      if (cell.formula === undefined) continue
      const next = engine.adjustFormula(cell.formula, sheet.id, change)
      if (next !== cell.formula) {
        keys.push(key)
        texts.push(next)
        cells.push(cell)
      }
    }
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
    const charts = p.charts.map((ch) => ({
      ...ch,
      series: ch.series.map((s) => ({
        ...s,
        values: engine.adjustFormula(s.values, sheet.id, change),
        categories: s.categories && engine.adjustFormula(s.categories, sheet.id, change),
        xValues: s.xValues && engine.adjustFormula(s.xValues, sheet.id, change),
        sizes: s.sizes && engine.adjustFormula(s.sizes, sheet.id, change),
        // A series name that is a cell reference ("Sheet1!$B$1") follows its cell too.
        ...(s.name && /!\$?[A-Z]{1,3}\$?\d+$/i.test(s.name) ? { name: engine.adjustFormula(s.name, sheet.id, change) } : {})
      }))
    }))
    if (JSON.stringify(charts) !== JSON.stringify(p.charts)) wb.setSheetProp(sheet.id, 'charts', charts)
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

function structural(wb: Workbook, sheetId: string, axis: 'row' | 'col', at: number, count: number, insert: boolean, opts?: CmdOpts): void {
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
    if (any(sheet.cells.keys()) || any(sheet.comments.keys()) || any(sheet.hyperlinks.keys()))
      throw new Error(`Cannot insert ${what}: that would push non-empty cells off the end of the sheet.`)
  }
  wb.transact(
    opts?.label ?? `${insert ? 'Insert' : 'Delete'} ${what}`,
    () => {
      if (!insert) reanchorRelativeRules(wb, sheet, axis, at, count)
      if (insert) wb.insertBand(sheetId, axis, at, count)
      else wb.deleteBand(sheetId, axis, at, count)
      adjustSheetGeometry(wb, sheet, axis, at, count, insert)
      if (insert) inheritInsertedFormat(wb, sheet, axis, at, count)
      const kind = (insert ? 'insert' : 'delete') + (axis === 'row' ? 'Rows' : 'Cols')
      adjustAllFormulas(wb, { kind, sheetId, at, count } as StructuralChange)
      adjustPivotsForBand(wb, { kind, sheetId, at, count } as StructuralChange, (r) => adjustRangeForBand(r, axis, at, count, insert))
    },
    o(opts)
  )
}

export const insertRows = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'row', at, count, true, opts)
export const deleteRows = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'row', at, count, false, opts)
export const insertCols = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'col', at, count, true, opts)
export const deleteCols = (wb: Workbook, sheetId: string, at: number, count = 1, opts?: CmdOpts) => structural(wb, sheetId, 'col', at, count, false, opts)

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
    for (let i = from; i <= to; i++) axis === 'row' ? wb.setRowHidden(sheetId, i, hidden) : wb.setColHidden(sheetId, i, hidden)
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
  if (!wb.getSheetByName(base) && base !== 'Sheet') return base
  for (let i = 1; ; i++) {
    // Sheet names are limited to 31 characters: truncate the base to make room for " (n)".
    const suffix = ` (${i + 1})`
    const name = base === 'Sheet' ? `Sheet${i}` : `${base.slice(0, 31 - suffix.length).trimEnd()}${suffix}`
    if (!wb.getSheetByName(name)) return name
  }
}

const INVALID_SHEET_CHARS = /[\\/?*[\]:]/

export function validateSheetName(wb: Workbook, name: string, exceptId?: string): string | null {
  if (!name.trim()) return 'Sheet name cannot be blank.'
  if (name.length > 31) return 'Sheet name cannot exceed 31 characters.'
  if (INVALID_SHEET_CHARS.test(name)) return 'Sheet name cannot contain \\ / ? * [ ] :'
  if (name.startsWith("'") || name.endsWith("'")) return 'Sheet name cannot begin or end with an apostrophe.'
  const existing = wb.getSheetByName(name)
  if (existing && existing.id !== exceptId) return 'That sheet name is already taken.'
  return null
}

export function addSheet(wb: Workbook, name?: string, index?: number, opts?: CmdOpts): Sheet {
  const finalName = name ?? uniqueSheetName(wb)
  const err = validateSheetName(wb, finalName)
  if (err) throw new Error(err)
  const sheet = new Sheet(newId('sheet'), finalName)
  wb.transact(opts?.label ?? 'Insert sheet', () => wb.insertSheet(sheet, index ?? wb.sheets.length), o(opts))
  return sheet
}

export function renameSheet(wb: Workbook, sheetId: string, name: string, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const err = validateSheetName(wb, name, sheetId)
  if (err) throw new Error(err)
  const oldName = sheet.name
  if (oldName === name) return
  wb.transact(opts?.label ?? 'Rename sheet', () => {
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
  }, o(opts))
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
  wb.transact(opts?.label ?? 'Delete sheet', () => {
    const change: StructuralChange = { kind: 'deleteSheet', sheetId, name: sheet.name }
    adjustAllFormulas(wb, change)
    breakPivotSources(wb, sheetId)
    // Names scoped to the deleted sheet go with it (like Excel).
    if (wb.names.some((n) => n.scopeSheetId === sheetId)) wb.setNames(wb.names.filter((n) => n.scopeSheetId !== sheetId))
    // Internal hyperlinks to the deleted sheet are left as they are: like Excel, a link location is
    // plain text, so it simply stops resolving (and works again if a sheet of that name comes back).
    wb.removeSheet(sheetId)
    wb.noteStructural(change)
  }, o(opts))
}

export function duplicateSheet(wb: Workbook, sheetId: string, opts?: CmdOpts): Sheet {
  const src = wb.getSheet(sheetId)!
  const copy = new Sheet(newId('sheet'), uniqueSheetName(wb, src.name))
  copy.props = structuredClone({ ...src.props, name: copy.props.name })
  copy.props.tables = [] // table names must be unique; not copied for now
  copy.props.pivots = duplicatePivots(wb, copy.props.pivots) // fresh ids, unique names
  for (const [k, c] of src.cells) copy.cells.set(k, { ...c, value: c.value, spillParent: undefined })
  for (const [k, v] of src.rowHeights) copy.rowHeights.set(k, v)
  for (const [k, v] of src.colWidths) copy.colWidths.set(k, v)
  for (const v of src.hiddenRows) copy.hiddenRows.add(v)
  for (const v of src.hiddenCols) copy.hiddenCols.add(v)
  for (const [k, v] of src.rowStyles) copy.rowStyles.set(k, v)
  for (const [k, v] of src.colStyles) copy.colStyles.set(k, v)
  for (const [k, v] of src.comments) copy.comments.set(k, structuredClone(v))
  for (const [k, v] of src.hyperlinks) copy.hyperlinks.set(k, { ...v })
  wb.transact(opts?.label ?? 'Duplicate sheet', () => {
    wb.insertSheet(copy, wb.sheetIndex(sheetId) + 1)
    // Like Excel, sheet-scoped names are copied to the new sheet, re-pointed at the copy.
    const local = wb.names.filter((n) => n.scopeSheetId === sheetId)
    if (local.length) {
      const engine = wb.engine
      const repoint: StructuralChange = { kind: 'renameSheet', sheetId: copy.id, oldName: src.name, newName: copy.name }
      const copies = local.map((n) => ({ ...n, scopeSheetId: copy.id, formula: engine ? engine.adjustFormula(n.formula, copy.id, repoint) : n.formula }))
      wb.setNames([...wb.names, ...copies])
    }
  }, o(opts))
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
}

/** A snapshot of a range, independent of later edits (what Ctrl+C captures). */
export interface ClipboardData {
  sourceSheetId: string
  source: RangeAddress
  cells: (ClipboardCell | null)[][]
  merges: RangeAddress[]
  /** Comments (notes) and hyperlinks in the range, at offsets from the source top-left. Pasted by 'all' / 'noBorders'. */
  notes?: ClipboardNote[]
}

export interface ClipboardNote {
  /** Offset from the top-left of the copied range. */
  row: number
  col: number
  comment?: Comment
  link?: Hyperlink
}

export function snapshotRange(wb: Workbook, sheetId: string, range: RangeAddress): ClipboardData {
  const sheet = wb.getSheet(sheetId)!
  const { rows, cols } = rangeSize(range)
  const cells: (ClipboardCell | null)[][] = []
  for (let i = 0; i < rows; i++) {
    const row: (ClipboardCell | null)[] = []
    for (let j = 0; j < cols; j++) {
      const c = sheet.getCell(range.start.row + i, range.start.col + j)
      row.push(c ? { value: c.value, formula: c.formula, styleId: c.styleId } : null)
    }
    cells.push(row)
  }
  const merges = sheet.props.merges.filter(
    (m) => m.start.row >= range.start.row && m.end.row <= range.end.row && m.start.col >= range.start.col && m.end.col <= range.end.col
  )
  const notes: ClipboardNote[] = collectKeyed(sheet, range).map((n) => ({
    row: n.row - range.start.row,
    col: n.col - range.start.col,
    ...(n.comment ? { comment: structuredClone(n.comment) } : {}),
    ...(n.link ? { link: { ...n.link } } : {})
  }))
  return { sourceSheetId: sheetId, source: range, cells, merges, notes }
}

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
  const srcRows = clip.cells.length
  const srcCols = clip.cells[0]?.length ?? 0
  const h = transpose ? srcCols : srcRows
  const w = transpose ? srcRows : srcCols
  const d = rangeSize(dest)
  const tilesR = d.rows % h === 0 ? d.rows / h : 1
  const tilesC = d.cols % w === 0 ? d.cols / w : 1
  const sheet = wb.getSheet(sheetId)!
  const engine = wb.engine
  wb.transact(opts?.label ?? 'Paste', () => {
    for (let tr = 0; tr < tilesR; tr++) {
      for (let tc = 0; tc < tilesC; tc++) {
        for (let i = 0; i < h; i++) {
          for (let j = 0; j < w; j++) {
            const src = transpose ? clip.cells[j][i] : clip.cells[i][j]
            const row = dest.start.row + tr * h + i
            const col = dest.start.col + tc * w + j
            if (row >= MAX_ROWS || col >= MAX_COLS) continue
            const srcAddr = { row: clip.source.start.row + (transpose ? j : i), col: clip.source.start.col + (transpose ? i : j) }
            const existing = sheet.getCell(row, col)
            let formula = src?.formula
            if (formula !== undefined && engine) formula = engine.translateFormula(formula, srcAddr, { row, col })
            let data: CellData | undefined
            switch (mode) {
              case 'all':
              case 'noBorders': {
                let styleId = src?.styleId
                if (mode === 'noBorders' && styleId) styleId = wb.styles.intern({ ...wb.styles.get(styleId), border: undefined })
                data = src ? { value: formula !== undefined ? null : src.value, formula, styleId } : undefined
                break
              }
              case 'values':
                data = { value: src?.value ?? null, styleId: existing?.styleId }
                break
              case 'formulas':
                data = { value: formula !== undefined ? null : (src?.value ?? null), formula, styleId: existing?.styleId }
                break
              case 'formats':
                data = existing ? { ...toCellData(existing), styleId: src?.styleId } : src?.styleId ? { value: null, styleId: src.styleId } : undefined
                break
              case 'valuesAndFormats':
                data = src ? { value: src.value, styleId: src.styleId } : undefined
                break
            }
            if (data && !data.styleId) delete data.styleId
            if (data && data.formula === undefined) delete data.formula
            wb.setCell(sheetId, row, col, data)
          }
        }
        if (mode === 'all' || mode === 'formats') {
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
          clearRange(wb, sheetId, tile, 'comments')
          clearRange(wb, sheetId, tile, 'hyperlinks')
          for (const n of clip.notes) {
            const row = top + (transpose ? n.col : n.row)
            const col = left + (transpose ? n.row : n.col)
            if (row >= MAX_ROWS || col >= MAX_COLS) continue
            if (n.comment) wb.setComment(sheetId, row, col, structuredClone(n.comment))
            if (n.link) wb.setHyperlink(sheetId, row, col, { ...n.link })
          }
        }
      }
    }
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

interface KeyedNote {
  row: number
  col: number
  comment?: Comment
  link?: Hyperlink
}

/** Comments and hyperlinks anchored inside `range`. */
function collectKeyed(sheet: Sheet, range: RangeAddress): KeyedNote[] {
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

/** Cut + paste: moves cells and rewrites references that pointed at them. */
export function moveRange(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, toTopLeft: CellAddress, opts?: CmdOpts): void {
  const clip = snapshotRange(wb, fromSheetId, from)
  const dRow = toTopLeft.row - from.start.row
  const dCol = toTopLeft.col - from.start.col
  if (dRow === 0 && dCol === 0 && fromSheetId === toSheetId) return
  const size = rangeSize(from)
  const dest = { start: toTopLeft, end: { row: toTopLeft.row + size.rows - 1, col: toTopLeft.col + size.cols - 1 } }
  if (dest.start.row < 0 || dest.start.col < 0 || dest.end.row >= MAX_ROWS || dest.end.col >= MAX_COLS) throw new Error('The destination is outside the sheet.')
  const notes = collectKeyed(wb.getSheet(fromSheetId)!, from)
  wb.transact(opts?.label ?? 'Move cells', () => {
    const colStyles = isFullCols(from) ? [...fromSheetStyles(wb, fromSheetId, 'col', from.start.col, from.end.col)] : []
    const rowStyles = isFullRows(from) ? [...fromSheetStyles(wb, fromSheetId, 'row', from.start.row, from.end.row)] : []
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
        const data: CellData | undefined = c ? { value: formula !== undefined ? null : c.value, formula, styleId: c.styleId } : undefined
        if (data && data.formula === undefined) delete data.formula
        if (data && !data.styleId) delete data.styleId
        wb.setCell(toSheetId, dest.start.row + i, dest.start.col + j, data)
      })
    )
    const moved = clip.merges.map((m) => ({ start: { row: m.start.row + dRow, col: m.start.col + dCol }, end: { row: m.end.row + dRow, col: m.end.col + dCol } }))
    if (moved.length) wb.setSheetProp(toSheetId, 'merges', [...toSheet.props.merges.filter((m) => !moved.some((n) => rangesIntersect(m, n))), ...moved])
    // Sparklines drawn in the moved cells travel with them.
    moveSparklineLocations(wb, fromSheetId, from, toSheetId, dRow, dCol)
    const change: StructuralChange = { kind: 'moveRange', sheetId: fromSheetId, from, toSheetId, dRow, dCol }
    wb.noteStructural(change)
    adjustAllFormulas(wb, change)
    adjustPivotsForMove(wb, change)
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Sort
// ---------------------------------------------------------------------------

function compareValues(a: CellValue, b: CellValue): number {
  // Excel ascending order: numbers < text < logicals < errors; blanks always last.
  const rank = (v: CellValue) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3)
  const ra = rank(a), rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'string' && typeof b === 'string') return a.localeCompare(b, undefined, { sensitivity: 'base', numeric: false })
  if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b)
  return 0
}

const isBlank = (v: CellValue) => v === null || v === ''

/** Sort the rows of `range` by the given keys (absolute column indices). Stable. */
export function sortRange(wb: Workbook, sheetId: string, range: RangeAddress, keys: SortKey[], hasHeader = false, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const body: RangeAddress = hasHeader ? { start: { row: range.start.row + 1, col: range.start.col }, end: range.end } : range
  if (body.end.row <= body.start.row) return
  const rows: { src: number; cells: (Cell | undefined)[] }[] = []
  for (let r = body.start.row; r <= body.end.row; r++) {
    const cells: (Cell | undefined)[] = []
    for (let c = body.start.col; c <= body.end.col; c++) cells.push(sheet.getCell(r, c))
    rows.push({ src: r, cells })
  }
  const sorted = rows
    .map((r, i) => ({ r, i }))
    .sort((x, y) => {
      for (const k of keys) {
        const va = x.r.cells[k.col - body.start.col]?.value ?? null
        const vb = y.r.cells[k.col - body.start.col]?.value ?? null
        const ba = isBlank(va), bb = isBlank(vb)
        if (ba || bb) {
          if (ba && bb) continue
          return ba ? 1 : -1
        }
        const cmp = compareValues(va, vb)
        if (cmp !== 0) return k.descending ? -cmp : cmp
      }
      return x.i - y.i
    })
    .map((x) => x.r)
  const engine = wb.engine
  const notes = collectKeyed(sheet, body)
  const destOf = new Map(sorted.map((row, i) => [row.src, body.start.row + i]))
  wb.transact(opts?.label ?? 'Sort', () => {
    // Comments and hyperlinks move with their rows.
    if (notes.length) {
      clearRange(wb, sheetId, body, 'comments')
      clearRange(wb, sheetId, body, 'hyperlinks')
      for (const n of notes) {
        const row = destOf.get(n.row)!
        if (n.comment) wb.setComment(sheetId, row, n.col, n.comment)
        if (n.link) wb.setHyperlink(sheetId, row, n.col, n.link)
      }
    }
    sorted.forEach((row, i) => {
      const destRow = body.start.row + i
      row.cells.forEach((cell, j) => {
        const col = body.start.col + j
        let data: CellData | undefined = cell ? toCellData(cell) : undefined
        if (data?.formula !== undefined && engine && row.src !== destRow) {
          data.formula = engine.translateFormula(data.formula, { row: row.src, col }, { row: destRow, col })
        }
        wb.setCell(sheetId, destRow, col, data)
      })
    })
  }, o(opts))
}

// ---------------------------------------------------------------------------
// Misc helpers used by UI and tools
// ---------------------------------------------------------------------------

/**
 * The text shown in the formula bar / in-cell editor for a cell. Pass the cell's effective
 * number format so dates, times and percentages are shown the way Excel's formula bar does
 * ("1/2/2024", "1:30:00 PM", "5%") instead of raw serials; the text re-parses to the same value.
 */
export function editText(cell: Cell | undefined, numberFormat?: string): string {
  if (!cell) return ''
  if (cell.formula !== undefined) return '=' + cell.formula
  const v = cell.value
  if (v === null) return ''
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'object') return v.code
  if (typeof v === 'string') {
    const looksParsed = parseInput(v)
    return looksParsed.value !== v || looksParsed.formula !== undefined ? "'" + v : v
  }
  if (!Number.isFinite(v)) return String(v)
  const kind = formatKind(numberFormat)
  if (kind === 'percent') return num15(v * 100) + '%'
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

const num15 = (n: number) => String(parseFloat(n.toPrecision(15)))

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

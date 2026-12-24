/**
 * Document operations and queries that need the WHOLE sheet (data regions, scans, edges). Pure:
 * they take the workbook explicitly, so the flag-off path runs them locally and synchronously, and
 * the DocumentHost runs exactly the same code against its authoritative workbook.
 */
import { MAX_COLS, MAX_ROWS, rangeContains, type CellAddress, type RangeAddress } from '@core/model/address'
import * as cmd from '@core/commands'
import { findAll, type FindOptions } from '@core/commands/findReplace'
import { fillDown as fillDownImpl, fillRight as fillRightImpl } from '@core/commands/fill'
import type { Sheet } from '@core/model/sheet'
import { pictureOf, type CellValue } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { executeTool } from '@core/api'
import { exportCsv } from '@core/io/csv'
import { cellIsEmpty, clipToUsed, currentRegion, findDataEdge, isWholeCols, isWholeRows } from '../grid/selection'
import { applyAutoFilter, detectFilterRange } from '../filter/logic'
import { checkValidation, listValues, validationAt } from '../grid/validation'
import { selectionStats } from '../statusbar/selectionStats'
import { formatCellValue } from '@core/format'
import { invariantInput } from '@core/locale/formulaText'
import { region } from '@core/locale/region'
import { numberText } from '@core/engine/values'
import { runsToHtml, styleToCss, toHTML, toTSV, type HtmlCell } from '../clipboard/format'
import { runsOf } from '@core/model/richText'
import { resolveChartData } from '@core/charts/data'
import { liveData } from '@core/shapes/live'
import { chartFromRange, recommendType, type SeriesLayout } from '@core/charts/fromRange'
import { measureColumnWidthsWith, offscreenMeasure, textWidth } from '../grid/measure'
import { fitNumberColumns } from '@core/commands/fitColumns'
import { digitPixels } from '@core/io/colWidths'
import type { ChartDef, ChartType } from '@core/model/types'
import { tableAt, tableAutoFilter } from '@core/model/tables'
import { advancedAgain, AUDIT_OPS, AUDIT_QUERIES } from './auditOps'
import { reapplyTableFilterOp, sortTableOp, TABLE_OPS, TABLE_QUERIES, toggleTableFilterOp, type RemoveDuplicatesArg } from './tableOps'

export interface DocSelection {
  active: CellAddress
  ranges: RangeAddress[]
}

export interface OpContext {
  wb: Workbook
  sheetId: string
  sheet: Sheet
  selection: DocSelection
}

export interface OpResult {
  message?: string
  selection?: DocSelection
  activeSheetId?: string
  value?: unknown
}

const lastRange = (sel: DocSelection) => sel.ranges[sel.ranges.length - 1]

/** Header detection for sort/filter: first row text while data below differs, or bold. */
export function guessHeader(wb: Workbook, sheet: Sheet, range: RangeAddress): boolean {
  if (range.end.row <= range.start.row) return false
  let textCount = 0
  let cols = 0
  let differs = false
  for (let c = range.start.col; c <= Math.min(range.end.col, range.start.col + 50); c++) {
    cols++
    const v = sheet.getValue(range.start.row, c)
    const below = sheet.getValue(range.start.row + 1, c)
    if (typeof v === 'string' && v !== '') textCount++
    if (typeof v === 'string' && typeof below !== 'string' && below !== null) differs = true
    if (wb.styles.get(sheet.styleIdAt(range.start.row, c)).font?.bold && !wb.styles.get(sheet.styleIdAt(range.start.row + 1, c)).font?.bold) differs = true
  }
  return textCount === cols && differs
}

/** Range to sort/filter: the selection if multi-cell, else the current region. */
export function dataRegionOf(sheet: Sheet, sel: DocSelection): RangeAddress | null {
  const r = lastRange(sel)
  if (r.start.row !== r.end.row || r.start.col !== r.end.col) {
    if (isWholeCols(r) || isWholeRows(r)) return clipToUsed(r, sheet.usedRange())
    return r
  }
  return currentRegion(sheet, sel.active)
}

/** Excel's AutoSum range guess for a single cell. */
export function guessSumRange(sheet: Sheet, at: CellAddress): RangeAddress | null {
  const isNum = (r: number, c: number) => typeof sheet.getValue(r, c) === 'number' || sheet.getCell(r, c)?.formula !== undefined
  const upBlock = (bottom: number): RangeAddress => {
    let top = bottom
    while (top - 1 >= 0 && isNum(top - 1, at.col)) top--
    return { start: { row: top, col: at.col }, end: { row: bottom, col: at.col } }
  }
  if (at.row > 0 && isNum(at.row - 1, at.col)) return { ...upBlock(at.row - 1), end: { row: at.row - 1, col: at.col } }
  if (at.col > 0 && isNum(at.row, at.col - 1)) {
    let left = at.col - 1
    while (left - 1 >= 0 && isNum(at.row, left - 1)) left--
    return { start: { row: at.row, col: left }, end: { row: at.row, col: at.col - 1 } }
  }
  // skip blanks upward to the nearest numeric block
  let r = at.row - 1
  while (r >= 0 && cellIsEmpty(sheet, r, at.col)) r--
  if (r >= 0 && isNum(r, at.col)) {
    const b = upBlock(r)
    return { start: b.start, end: { row: at.row - 1, col: at.col } }
  }
  return null
}

export function sortByOp(c: OpContext, desc: boolean): OpResult {
  const { wb, sheet, sheetId, selection: sel } = c
  const inTable = sortTableOp(c, desc)
  if (inTable) return inTable
  const af = sheet.props.autoFilter
  let region = dataRegionOf(sheet, sel)
  let header: boolean
  const lr = lastRange(sel)
  if (af && region && af.range.start.row <= sel.active.row && af.range.end.row >= sel.active.row && sel.ranges.length === 1 && lr.start.row === lr.end.row) {
    region = af.range
    header = true
  } else header = region ? guessHeader(wb, sheet, region) : false
  if (!region) return { message: 'Select a cell in the data you want to sort.' }
  const col = Math.max(region.start.col, Math.min(region.end.col, sel.active.col))
  cmd.sortList(wb, sheetId, { range: region, header, keys: [{ col, descending: desc }] }, { label: desc ? 'Sort Z to A' : 'Sort A to Z' })
  return {}
}

export function toggleFilterOp(c: OpContext): OpResult {
  const { wb, sheet, sheetId, selection } = c
  const inTable = toggleTableFilterOp(c)
  if (inTable) return inTable
  if (sheet.props.autoFilter) {
    applyAutoFilter(wb, sheetId, undefined, 'Remove filter')
    return {}
  }
  const region = dataRegionOf(sheet, selection)
  if (!region) return { message: 'Select a cell in a range of data, then try again.' }
  applyAutoFilter(wb, sheetId, { range: detectFilterRange(sheet, region), columns: {} }, 'Filter')
  return {}
}

export function removeDuplicatesOp({ wb, sheet, sheetId, selection }: OpContext, arg: RemoveDuplicatesArg = {}): OpResult {
  // Inside a table: its data rows, and the table gets shorter instead of keeping empty rows.
  const table = tableAt(sheet, selection.active.row, selection.active.col)
  const region = table ? tableAutoFilter(table).range : dataRegionOf(sheet, selection)
  if (!region) return { message: 'Select a range of data first.' }
  const header = table ? table.headerRow : (arg.header ?? guessHeader(wb, sheet, region))
  const compare = arg.columns ?? Array.from({ length: region.end.col - region.start.col + 1 }, (_, i) => region.start.col + i)
  const start = region.start.row + (header ? 1 : 0)
  const seen = new Set<string>()
  const keep: number[] = []
  for (let r = start; r <= region.end.row; r++) {
    const key = JSON.stringify(compare.map((c) => {
      const v = sheet.getValue(r, c)
      return typeof v === 'string' ? v.toLowerCase() : v
    }))
    if (!seen.has(key)) {
      seen.add(key)
      keep.push(r)
    }
  }
  const removed = region.end.row - start + 1 - keep.length
  if (!removed) return { message: 'No duplicate values found.' }
  const engine = wb.engine
  wb.transact('Remove duplicates', () => {
    const snaps = keep.map((r) => Array.from({ length: region.end.col - region.start.col + 1 }, (_, i) => sheet.getCell(r, region.start.col + i)).map((c) => (c ? { ...c } : undefined)))
    snaps.forEach((row, i) =>
      row.forEach((c, j) => {
        const dest = { row: start + i, col: region.start.col + j }
        if (!c) return wb.setCell(sheetId, dest.row, dest.col, undefined)
        const data = { value: c.formula !== undefined ? null : c.value, formula: c.formula, styleId: c.styleId } as { value: CellValue; formula?: string; styleId?: number }
        if (data.formula !== undefined && engine) data.formula = engine.translateFormula(data.formula, { row: keep[i], col: dest.col }, dest)
        if (data.formula === undefined) delete data.formula
        if (!data.styleId) delete data.styleId
        wb.setCell(sheetId, dest.row, dest.col, data)
      })
    )
    if (table) cmd.deleteTableRows(wb, table.id, start + keep.length, region.end.row)
    else cmd.clearRange(wb, sheetId, { start: { row: start + keep.length, col: region.start.col }, end: region.end }, 'all')
  })
  return { message: `${removed} duplicate value${removed === 1 ? '' : 's'} found and removed; ${keep.length} unique value${keep.length === 1 ? '' : 's'} remain.` }
}

export function textToColumnsOp({ wb, sheet, sheetId, selection }: OpContext): OpResult {
  const r = lastRange(selection)
  if (r.start.col !== r.end.col) return { message: 'Text to Columns can only convert one column at a time.' }
  const used = clipToUsed(r, sheet.usedRange()) ?? r
  const texts: string[] = []
  for (let row = used.start.row; row <= used.end.row; row++) {
    const v = sheet.getValue(row, used.start.col)
    texts.push(typeof v === 'string' ? v : v === null ? '' : typeof v === 'number' ? numberText(v, region()) : String(v))
  }
  const sample = texts.join('\n')
  // A comma between digits is a decimal sign in such a region.
  const comma = region().decimal === ',' ? /,(?!\d)/.test(sample) : sample.includes(',')
  const delim = sample.includes('\t') ? '\t' : region().list === ';' && sample.includes(';') ? ';' : comma ? ',' : sample.includes(';') ? ';' : sample.includes('|') ? '|' : ' '
  wb.transact('Text to Columns', () => {
    texts.forEach((t, i) => {
      if (!t) return
      const parts = t.split(delim).map((s) => s.trim())
      parts.forEach((p, j) => cmd.setCellInput(wb, sheetId, used.start.row + i, used.start.col + j, invariantInput(p)))
    })
  })
  return {}
}

export function reapplyFilterOp(c: OpContext, clear: boolean): OpResult {
  const { wb, sheet, sheetId } = c
  // An advanced filter over the active cell comes first, also when the list is a table.
  const adv = sheet.props.advancedFilter
  if (adv && rangeContains(adv.range, c.selection.active)) return advancedAgain(c, clear) ?? {}
  const inTable = reapplyTableFilterOp(c, clear)
  if (inTable) return inTable
  const af = sheet.props.autoFilter
  if (!af) return advancedAgain(c, clear) ?? {}
  if (clear) applyAutoFilter(wb, sheetId, { ...af, columns: {} }, 'Clear filter')
  else applyAutoFilter(wb, sheetId, { ...af, range: detectFilterRange(sheet, af.range) }, 'Reapply filter')
  return {}
}

/** Ctrl+D / Ctrl+R / Format Painter on whole columns would touch a million rows: limit to used rows. */
export function clipToUsedFill(sheet: Sheet, r: RangeAddress): RangeAddress {
  if (!isWholeCols(r) && !isWholeRows(r)) return r
  const used = sheet.usedRange()
  if (!used) return { start: r.start, end: r.start }
  return { start: r.start, end: { row: Math.min(r.end.row, used.end.row), col: Math.min(r.end.col, used.end.col) } }
}

/** Build TSV + HTML clipboard payloads for a range (formatted text, styles, merges). `only`: just these lines. */
export function copyPayload(wb: Workbook, sheet: Sheet, range: RangeAddress, only?: { rows?: number[]; cols?: number[] }): { text: string; html: string } {
  const rowSet = only?.rows && new Set(only.rows), colSet = only?.cols && new Set(only.cols)
  const grid: string[][] = []
  const html: HtmlCell[][] = []
  const covered = new Set<string>()
  for (let r = range.start.row; r <= range.end.row; r++) {
    if (sheet.hiddenRows.has(r) || (rowSet && !rowSet.has(r))) continue
    const row: string[] = []
    const hrow: HtmlCell[] = []
    for (let c = range.start.col; c <= range.end.col; c++) {
      if (sheet.hiddenCols.has(c) || (colSet && !colSet.has(c))) continue
      const cell = sheet.cells.peek(r * MAX_COLS + c)
      const st = wb.shownStyle(sheet.styleIdAt(r, c))
      let text = ''
      if (cell) {
        try {
          text = formatCellValue(cell.value, st.numberFormat).text
        } catch {
          text = String(cell.value ?? '')
        }
      }
      row.push(text)
      const m = sheet.mergeAt(r, c)
      const runs = cell && runsOf(st, cell.value, cell.formula)
      const hc: HtmlCell = runs ? { text, css: styleToCss({ ...st, font: undefined }) || undefined, runs: runsToHtml(text, runs, st.font, wb.props.defaultFont) } : { text, css: styleToCss(st) || undefined }
      if (m && m.start.row === r && m.start.col === c) {
        hc.colspan = Math.min(m.end.col, range.end.col) - c + 1
        hc.rowspan = Math.min(m.end.row, range.end.row) - r + 1
        for (let i = r; i <= r + hc.rowspan - 1; i++) for (let j = c; j <= c + hc.colspan - 1; j++) if (i !== r || j !== c) covered.add(`${i},${j}`)
      }
      if (covered.has(`${r},${c}`)) hc.covered = true
      hrow.push(hc)
    }
    grid.push(row)
    html.push(hrow)
  }
  return { text: toTSV(grid), html: toHTML(html) }
}

export interface PasteClipArg {
  data: cmd.ClipboardData
  dest: RangeAddress
  mode?: cmd.PasteMode
  transpose?: boolean
  skipBlanks?: boolean
  /** The other Paste Special choices; `what` goes before `mode`. */
  what?: cmd.PasteWhat
  operation?: cmd.PasteOperation
  link?: boolean
}

/** Paste an internal clipboard snapshot (not a cut); the pasted range is returned as `value`. */
export function pasteClipOp({ wb, sheetId }: Pick<OpContext, 'wb' | 'sheetId'>, a: PasteClipArg): OpResult {
  const what = a.what ?? a.mode ?? 'all'
  const special = what !== 'all' || a.skipBlanks || (a.operation && a.operation !== 'none')
  const label = a.link ? 'Paste Link' : special ? 'Paste Special' : 'Paste'
  return { value: cmd.pasteSpecial(wb, sheetId, a.dest, a.data, { what, operation: a.operation, skipBlanks: a.skipBlanks, transpose: a.transpose, link: a.link }, { label }) }
}

/**
 * Fill-handle double-click: the last row to fill down to — the extent of the data in the columns
 * left and right of the source, like Excel.
 */
export function fillExtent(sheet: Sheet, source: RangeAddress): number {
  const probe = (col: number) => {
    if (col < 0 || col >= MAX_COLS) return -1
    let r = source.end.row + 1
    while (r < MAX_ROWS) {
      const cell = sheet.cells.peek(r * MAX_COLS + col)
      if (!cell || cell.value === null) break
      r++
    }
    return r - 1
  }
  return Math.max(probe(source.start.col - 1), probe(source.end.col + 1))
}

/** Non-empty cells (value or formula) inside a range. */
export function countFilled(sheet: Sheet, range: RangeAddress): number {
  let n = 0
  for (const [, c] of sheet.cellsInRange(range)) if (c.value !== null || c.formula !== undefined) n++
  return n
}

/** Candidates for AutoFit column widths: per column and style, the longest texts (by length). */
export interface FitText { col: number; row: number; styleId: number; text: string }
export function autofitColumnTexts(wb: Workbook, sheet: Sheet, from: number, to: number, perKey = 12): FitText[] {
  const best = new Map<string, FitText[]>()
  for (let col = from; col <= to; col++) {
    sheet.cells.forEachInColumn(col, (row, cell) => {
      if (sheet.hiddenRows.has(row)) return
      if (cell.value === null && cell.formula === undefined) return
      if (sheet.mergeAt(row, col)) return
      const st = wb.styles.get(cell.styleId)
      let text: string
      if (pictureOf(cell.value)) return
      try { text = formatCellValue(cell.value, st.numberFormat).text } catch { text = String(cell.value ?? '') }
      if (!text) return
      const key = col + ':' + (cell.styleId ?? 0)
      let list = best.get(key)
      if (!list) best.set(key, (list = []))
      const len = Math.max(...text.split('\n').map((l) => l.length))
      if (list.length < perKey) list.push({ col, row, styleId: cell.styleId ?? 0, text })
      else {
        let min = 0
        for (let i = 1; i < list.length; i++) if (lineLen(list[i].text) < lineLen(list[min].text)) min = i
        if (len > lineLen(list[min].text)) list[min] = { col, row, styleId: cell.styleId ?? 0, text }
      }
    })
  }
  return [...best.values()].flat()
}
const lineLen = (t: string) => Math.max(...t.split('\n').map((l) => l.length))

/** Cells of rows [from, to] for AutoFit row height (text only where it wraps or has formatting inside). */
export function autofitRowCells(wb: Workbook, sheet: Sheet, from: number, to: number): { row: number; col: number; styleId: number; text?: string }[] {
  const out: { row: number; col: number; styleId: number; text?: string }[] = []
  const used = sheet.usedRange()
  if (!used) return out
  for (const [a, cell] of sheet.cellsInRange({ start: { row: from, col: used.start.col }, end: { row: to, col: used.end.col } })) {
    const st = wb.styles.get(cell.styleId)
    const e: { row: number; col: number; styleId: number; text?: string } = { row: a.row, col: a.col, styleId: cell.styleId ?? 0 }
    if ((st.alignment?.wrapText || st.rich) && (cell.value !== null || cell.formula !== undefined) && !pictureOf(cell.value) && !sheet.mergeAt(a.row, a.col)) {
      try { e.text = formatCellValue(cell.value, st.numberFormat).text } catch { e.text = String(cell.value ?? '') }
    }
    out.push(e)
  }
  return out
}

/** Spelling: text cells to check (same order and filter as spell/spelling.ts spellCells). */
export function spellCellTexts(wb: Workbook, sheet: Sheet, from: CellAddress, within: RangeAddress | null): { cells: CellAddress[]; texts: string[]; locked: boolean[] } {
  const items: { a: CellAddress; t: string }[] = []
  for (const [key, cell] of sheet.cells) {
    if (cell.formula !== undefined || typeof cell.value !== 'string' || !cell.value.trim()) continue
    const row = Math.floor(key / MAX_COLS), col = key - row * MAX_COLS
    if (within && (row < within.start.row || row > within.end.row || col < within.start.col || col > within.end.col)) continue
    if (sheet.hiddenRows.has(row) || sheet.hiddenCols.has(col)) continue
    items.push({ a: { row, col }, t: cell.value })
  }
  items.sort((x, y) => x.a.row - y.a.row || x.a.col - y.a.col)
  const i = items.findIndex((c) => c.a.row > from.row || (c.a.row === from.row && c.a.col >= from.col))
  const ordered = i <= 0 ? items : [...items.slice(i), ...items.slice(0, i)]
  const prot = !!sheet.props.protection?.enabled
  return {
    cells: ordered.map((x) => x.a),
    texts: ordered.map((x) => x.t),
    locked: ordered.map((x) => prot && wb.styles.get(sheet.styleIdAt(x.a.row, x.a.col)).protection?.locked !== false)
  }
}

/** File › Info statistics. */
export function docStats(wb: Workbook): { cells: number; formulas: number; comments: number; hidden: number } {
  let cells = 0, formulas = 0, comments = 0
  for (const s of wb.sheets) {
    comments += s.comments.size
    const used = s.usedRange()
    if (!used) continue
    for (const [, c] of s.cellsInRange(used)) {
      if (c.value !== null || c.formula !== undefined) cells++
      if (c.formula !== undefined) formulas++
    }
  }
  return { cells, formulas, comments, hidden: wb.sheets.filter((s) => s.props.hidden).length }
}

/** Insert Function / Function Arguments previews: evaluate formula text in a cell's context. */
export function evaluateText(wb: Workbook, text: string, sheetId: string, at: CellAddress): { ok: boolean; value?: CellValue | CellValue[][] } {
  const engine = wb.engine
  const t = text.trim()
  if (!engine || !t) return { ok: false }
  if (engine.validate(t)) return { ok: false }
  try {
    return { ok: true, value: engine.evaluate(t, sheetId, at) }
  } catch {
    return { ok: false }
  }
}

export interface DocOp {
  run(ctx: OpContext, arg: unknown): OpResult | void
  readOnly?: boolean
}

/** Operations the UI runs by name on the host (each is one undo step, or none). */
export const DOC_OPS: Record<string, DocOp> = {
  sortBy: { run: (c, desc) => sortByOp(c, !!desc) },
  toggleFilter: { run: (c) => toggleFilterOp(c) },
  clearFilter: { run: (c) => reapplyFilterOp(c, true) },
  reapplyFilter: { run: (c) => reapplyFilterOp(c, false) },
  removeDuplicates: { run: (c, arg) => removeDuplicatesOp(c, (arg ?? {}) as RemoveDuplicatesArg) },
  textToColumns: { run: (c) => textToColumnsOp(c) },
  ...TABLE_OPS,
  ...AUDIT_OPS,
  addSheet: { run: ({ wb }, arg) => {
    const a = (arg ?? {}) as { name?: string; index?: number }
    return { activeSheetId: cmd.addSheet(wb, a.name, a.index).id }
  } },
  duplicateSheet: { run: ({ wb }, id) => ({ activeSheetId: cmd.duplicateSheet(wb, String(id)).id }) },
  recalc: { run: ({ wb }) => { wb.engine?.recalculate(true) } },
  fill: { run: ({ wb, sheet, sheetId, selection }, dir) => {
    const down = dir === 'down'
    wb.transact(down ? 'Fill Down' : 'Fill Right', () => selection.ranges.forEach((r) => {
      const range = clipToUsedFill(sheet, r)
      if (down) fillDownImpl(wb, sheetId, range)
      else fillRightImpl(wb, sheetId, range)
    }))
  } },
  fitNumbers: { run: ({ wb }, arg) => {
    const a = arg as { sheetId: string; ranges: RangeAddress[] }, ctx = offscreenMeasure()
    // Without a canvas (tests): every character as wide as a digit of the font.
    fitNumberColumns(wb, a.sheetId, a.ranges, (text, st) => (ctx ? textWidth(ctx, wb, st, text) : text.length * digitPixels({ name: st.font?.name ?? wb.props.defaultFont.name, size: st.font?.size ?? wb.props.defaultFont.size }) + 5))
  } },
  pasteClip: { run: (c, arg) => pasteClipOp(c, arg as PasteClipArg) },
  copyRange: { run: ({ wb, sheetId }, arg) => {
    const a = arg as { source: RangeAddress; target: RangeAddress }
    cmd.pasteSpecial(wb, sheetId, a.target, cmd.withObjects(wb, cmd.snapshotRange(wb, sheetId, a.source)), {}, { label: 'Copy cells' })
  } },
  applyPainter: { run: ({ wb, sheet, sheetId, selection }, arg) => {
    const styles = arg as number[][]
    const target = lastRange(selection)
    const h = styles.length
    const w = styles[0]?.length ?? 1
    const rr = clipToUsedFill(sheet, target)
    wb.transact('Format Painter', () => {
      const rows = Math.max(h, rr.end.row - rr.start.row + 1)
      const cols = Math.max(w, rr.end.col - rr.start.col + 1)
      for (let i = 0; i < rows; i++)
        for (let j = 0; j < cols; j++) {
          const row = rr.start.row + i
          const col = rr.start.col + j
          if (row >= MAX_ROWS || col >= MAX_COLS) continue
          wb.setCellStyleId(sheetId, row, col, styles[i % h][j % w])
        }
    })
  } }
}


/** Read-only queries the UI runs by name on the host. */
export const DOC_QUERIES: Record<string, (ctx: OpContext, arg: unknown) => unknown> = {
  ...TABLE_QUERIES,
  ...AUDIT_QUERIES,
  edge: ({ sheet }, arg) => {
    const a = arg as { from: CellAddress; dRow: number; dCol: number }
    return findDataEdge(sheet, a.from, a.dRow, a.dCol, { rowHidden: (r) => sheet.hiddenRows.has(r), colHidden: (c) => sheet.hiddenCols.has(c) })
  },
  region: ({ sheet }, at) => currentRegion(sheet, at as CellAddress),
  dataRegion: ({ sheet, selection }) => dataRegionOf(sheet, selection),
  header: ({ wb, sheet }, range) => guessHeader(wb, sheet, range as RangeAddress),
  stats: ({ sheet }, ranges) => selectionStats(sheet, ranges as RangeAddress[]),
  guessSum: ({ sheet }, at) => guessSumRange(sheet, at as CellAddress),
  validationList: ({ wb, sheet }, at) => {
    const a = at as CellAddress
    const dv = validationAt(sheet, a.row, a.col)
    return dv ? listValues(wb, sheet, dv, a) : []
  },
  checkValidation: ({ wb, sheet }, arg) => {
    const a = arg as { row: number; col: number; text: string }
    return checkValidation(wb, sheet, a.row, a.col, a.text)
  },
  validateFormula: ({ wb }, text) => wb.engine?.validate(String(text)) ?? null,
  liveContext: ({ wb, sheetId, selection }) => executeTool({ wb, activeSheetId: sheetId, selection, setActiveSheet() {}, setSelection() {}, replaceWorkbook() {} }, 'get_selection', {}),
  find: ({ wb }, arg) => {
    const a = arg as { query: string; opts: FindOptions }
    return findAll(wb, a.query, a.opts)
  },
  countFilled: ({ sheet }, range) => countFilled(sheet, range as RangeAddress),
  rowValues: ({ sheet }, arg) => {
    const a = arg as { row: number; c1: number; c2: number }
    const out: CellValue[] = []
    for (let c = a.c1; c <= a.c2; c++) out.push(sheet.getValue(a.row, c))
    return out
  },
  chartData: ({ wb, sheetId }, arg) => {
    const a = arg as { sheetId?: string; chart: ChartDef }
    return resolveChartData(wb, a.sheetId ?? sheetId, a.chart)
  },
  objectData: ({ wb, sheet }, arg) => liveData(wb, wb.getSheet((arg as { sheetId: string }).sheetId) ?? sheet),
  chartFromRange: ({ wb, sheet }, arg) => {
    const a = arg as { sheetId?: string; range: RangeAddress; type?: ChartType; opts?: Partial<SeriesLayout> }
    const src = (a.sheetId && wb.getSheet(a.sheetId)) || sheet
    return chartFromRange(wb, src, a.range, a.type, a.opts)
  },
  recommendChartType: ({ wb, sheet }, arg) => {
    const a = arg as { sheetId?: string; range: RangeAddress }
    return recommendType(wb, (a.sheetId && wb.getSheet(a.sheetId)) || sheet, a.range)
  },
  autofitColumns: ({ wb, sheet }, arg) => {
    const a = arg as { from: number; to: number }
    // Exact: every cell measured here, in its font (OffscreenCanvas in the worker, same system fonts).
    const ctx = offscreenMeasure()
    if (ctx) return { widths: [...measureColumnWidthsWith(ctx, wb, sheet, a.from, a.to)] }
    return autofitColumnTexts(wb, sheet, a.from, a.to)
  },
  autofitRows: ({ wb, sheet }, arg) => {
    const a = arg as { from: number; to: number }
    return autofitRowCells(wb, sheet, a.from, a.to)
  },
  spellCells: ({ wb, sheet }, arg) => {
    const a = arg as { from: CellAddress; within: RangeAddress | null }
    return spellCellTexts(wb, sheet, a.from, a.within)
  },
  docStats: ({ wb }) => docStats(wb),
  evaluateMany: ({ wb, sheetId }, arg) => {
    const a = arg as { texts: string[]; sheetId?: string; at: CellAddress }
    return a.texts.map((t) => evaluateText(wb, t, a.sheetId ?? sheetId, a.at))
  },
  fillExtent: ({ sheet }, source) => fillExtent(sheet, source as RangeAddress),
  exportCsv: ({ wb, sheetId }, opts) => exportCsv(wb, sheetId, opts as Parameters<typeof exportCsv>[2]),
  evaluate: ({ wb, sheetId }, arg) => {
    const a = arg as { formula: string; at: CellAddress; sheetId?: string }
    return wb.engine?.evaluate(a.formula, a.sheetId ?? sheetId, a.at) ?? null
  }
}

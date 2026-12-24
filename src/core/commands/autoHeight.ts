/**
 * Rows that are as high as their contents need (Excel's auto height). A row nobody gave a height
 * grows and shrinks at the end of every step of the user or Claude that changes its cells, their
 * format, or the width of a column with wrapped text, or that gives a formula in wrapped text another
 * result (Excel leaves the row then); the change belongs to that undo step. A larger font for whole
 * columns makes every row of the sheet higher, as in Excel. Heights chosen by hand stay. Measuring text needs a canvas, so whoever has one turns this on (the window,
 * or the worker that holds the document); reading a file never changes a height.
 */
import { formatCellValue } from '../format'
import { userRegion } from '../locale/region'
import { cellKey, MAX_COLS, type RangeAddress } from '../model/address'
import { autoHeight, isAutoHeight, plainHeight, textLine } from '../model/rowHeight'
import type { Sheet } from '../model/sheet'
import type { DeepReadonly } from '../model/styles'
import { pictureOf, type Cell, type CellStyle } from '../model/types'
import { commitHooks, settledHooks, type ChangeSet, type Workbook, type WorkbookEngine } from '../model/workbook'

type Style = DeepReadonly<CellStyle>
export interface TextMeasure {
  /** Font size (px) of each line that the text takes; `room`: wrapped at this width. */
  lines(wb: Workbook, st: Style, text: string, room: number | null): number[]
  width(wb: Workbook, st: Style, text: string): number
}

/** Excel's largest row: 409.5 points. */
export const MAX_ROW_HEIGHT = 546
/** Time for exact measuring in one step; what is left after it is estimated. */
const EXACT_MS = 250
const FORMULAS = 200
/** The same for rows with results that changed, and how many of them are looked at. */
const RESULT_MS = 80, RESULTS = 100_000

let measure: TextMeasure | null = null, on = false
/** Rows follow their contents from now on (null: no longer). */
export function setAutoHeights(m: TextMeasure | null): void { measure = m; on = m !== null }

const pxOf = (wb: Workbook, st: Style): number => (st.font?.size ?? wb.props.defaultFont.size) * 4 / 3
/** What a font asks of its row: nothing when it is not larger than that of the workbook. */
function lineHeight(wb: Workbook, sheet: Sheet, px: number): number {
  const def = sheet.props.defaultRowHeight
  return px <= wb.props.defaultFont.size * 4 / 3 + 0.01 ? def : Math.max(def, textLine(px))
}
/** Whether the contents matter, not only the size of the font. */
const byText = (st: Style): boolean => !!(st.alignment?.wrapText || st.alignment?.textRotation || st.rich)

class Fitter {
  private readonly until: number
  private readonly tall = new Map<number, { text: boolean; line: number }>()
  private readonly heights = new Map<string, number>()
  private formulas = 0
  constructor(private readonly wb: Workbook, private readonly sheet: Sheet, private readonly fresh: ReadonlySet<number> | undefined, ms = EXACT_MS) { this.until = performance.now() + ms }
  get late(): boolean { return performance.now() >= this.until }

  /** What a style asks for. */
  style(id: number | undefined): { text: boolean; line: number } {
    let t = this.tall.get(id ?? 0)
    if (!t) { const st = this.wb.styles.get(id); this.tall.set(id ?? 0, (t = { text: byText(st), line: lineHeight(this.wb, this.sheet, pxOf(this.wb, st)) })) }
    return t
  }
  /** Whether a cell can make its row higher than the default. */
  matters(cell: Cell): boolean { const t = this.style(cell.styleId); return t.text || t.line > this.sheet.props.defaultRowHeight }

  height(row: number, col: number, cell: Cell, merged: boolean): number {
    const { text: read, line } = this.style(cell.styleId)
    if (!read || merged) return line
    const st = this.wb.styles.get(cell.styleId), value = this.value(row, col, cell)
    if (value === null || pictureOf(value)) return line
    // Numbers do not wrap.
    if (typeof value !== 'string' && !st.alignment?.textRotation) return line
    // As the user sees it, also when a tool of Claude or a saved action (in the US form) puts it there.
    const text = typeof value === 'string' ? value : formatCellValue(value, st.numberFormat, userRegion()).text
    if (!text) return line
    const width = this.sheet.colWidth(col), key = `${cell.styleId}|${width}|${text}`
    let h = this.heights.get(key)
    if (h === undefined) { h = Math.min(MAX_ROW_HEIGHT, Math.max(line, this.block(st, text, width))); if (this.heights.size < 20_000) this.heights.set(key, h) }
    return h
  }
  private value(row: number, col: number, cell: Cell): Cell['value'] {
    // A formula that was just typed is calculated after this step.
    if (cell.formula === undefined || !this.fresh?.has(cellKey(row, col)) || this.formulas++ >= FORMULAS) return cell.value
    try { const v = this.wb.engine?.evaluate(cell.formula, this.sheet.id, { row, col }) ?? cell.value; return Array.isArray(v) ? v[0]?.[0] ?? null : v } catch { return cell.value }
  }
  private block(st: Style, text: string, width: number): number {
    const px = pxOf(this.wb, st), line = textLine(px), exact = measure && performance.now() < this.until ? measure : null, turn = st.alignment?.textRotation ?? 0
    if (turn === 255) return [...text].length * line
    if (turn) {
      const deg = ((turn > 90 ? turn - 90 : turn) * Math.PI) / 180, w = exact ? exact.width(this.wb, st, text) : text.length * px * 0.5
      return Math.ceil(w * Math.sin(deg) + line * Math.cos(deg) + 4)
    }
    const wrap = !!st.alignment?.wrapText, room = Math.max(4, width - 6)
    if (!st.rich) {
      if (!wrap) return line
      const paras = text.split('\n')
      // Short enough even in the widest letters.
      if (paras.every((p) => p.length * px * 1.05 < room)) return paras.length * line
      const few = paras.reduce((n, p) => n + Math.max(1, Math.ceil((p.length * px * 0.5) / room)), 0)
      if (!exact || few * line > MAX_ROW_HEIGHT * 3) return few * line
    } else if (!exact) return Math.ceil((text.length * px * 0.5) / room) * line
    return exact.lines(this.wb, st, text, wrap ? room : null).reduce((n, l) => n + textLine(l), 0)
  }
}

/** The heights these rows need; undefined: the default one. */
function heightsOf(fit: Fitter, wb: Workbook, sheet: Sheet, rows: ReadonlySet<number>): Map<number, number | undefined> {
  const out = new Map<number, number | undefined>(), def = sheet.props.defaultRowHeight, used = sheet.cells.bounds()
  const add = (row: number, h: number) => { if (h > def && h > (out.get(row) ?? 0)) out.set(row, h) }
  for (const row of rows) { out.set(row, undefined); const st = sheet.rowStyles.get(row); if (st) add(row, fit.style(st).line) }
  if (!used) return out
  const merges = new Map<number, RangeAddress[]>()
  for (const m of sheet.props.merges) for (let r = m.start.row; r <= m.end.row && merges.size < 100_000; r++) if (rows.has(r)) { const l = merges.get(r); if (l) l.push(m); else merges.set(r, [m]) }
  const cell = (row: number, col: number, c: Cell) => { if (fit.matters(c)) add(row, fit.height(row, col, c, !!merges.get(row)?.some((m) => col >= m.start.col && col <= m.end.col))) }
  const c1 = used.start.col, c2 = used.end.col
  if (rows.size * (c2 - c1 + 1) > sheet.cells.size * 2) sheet.cells.forEach((c, key) => { const row = Math.floor(key / MAX_COLS); if (rows.has(row)) cell(row, key - row * MAX_COLS, c) })
  else for (const row of rows) for (let col = c1; col <= c2; col++) { const c = sheet.cells.peek(cellKey(row, col)); if (c) cell(row, col, c) }
  return out
}

/**
 * The font of whole columns counts for every row, with cells or without: Excel makes it the default height of the
 * sheet. A default that somebody chose is only raised. True: all rows are to be looked at again.
 */
function followFonts(wb: Workbook, sheet: Sheet, was: ReadonlyMap<number, number | undefined>): boolean {
  const standard = textLine(wb.props.defaultFont.size * 4 / 3), of = (id: number | undefined) => (id === undefined ? 0 : textLine(pxOf(wb, wb.styles.get(id)))), now = sheet.props.defaultRowHeight
  let before = standard, after = standard
  for (const [col, id] of sheet.colStyles) { after = Math.max(after, of(id)); if (!was.has(col)) before = Math.max(before, of(id)) }
  for (const id of was.values()) before = Math.max(before, of(id))
  const next = Math.min(MAX_ROW_HEIGHT, Math.abs(now - before) <= 1 ? (after === standard ? standard : after) : Math.max(now, after))
  if (Math.abs(next - now) <= 1) return false
  wb.setSheetProp(sheet.id, 'defaultRowHeight', next)
  return true
}

/** Results of formulas that changed with the last step, by the engine that calculated them. */
const results = new WeakMap<WorkbookEngine, { changed: Map<string, Set<number>> | null }>()
type Reporting = WorkbookEngine & { onValuesChanged?(cb: (changed: Map<string, Set<number>>) => void): () => void }
function listen(wb: Workbook): void {
  const engine = wb.engine as Reporting | null
  if (!engine?.onValuesChanged) return
  const known = results.get(engine)
  if (known) { known.changed = null; return }
  const box: { changed: Map<string, Set<number>> | null } = { changed: null }
  results.set(engine, box)
  engine.onValuesChanged((changed) => { box.changed = changed })
}
/** After a step was calculated: rows whose wrapped formulas show something else now. */
function followResults(wb: Workbook, cs: ChangeSet): void {
  const box = wb.engine && results.get(wb.engine), changed = box?.changed
  if (box) box.changed = null
  if (!on || !changed || (cs.origin !== 'user' && cs.origin !== 'claude')) return
  const todo: [Sheet, Fitter, Set<number>][] = []
  let left = RESULTS
  for (const [id, keys] of changed) {
    const sheet = wb.getSheet(id)
    if (!sheet || sheet.props.chartSheet) continue
    const fit = new Fitter(wb, sheet, undefined, RESULT_MS), rows = new Set<number>()
    for (const key of keys) {
      if (left-- <= 0) break
      const cell = sheet.cells.peek(key), row = Math.floor(key / MAX_COLS)
      if ((cell ? fit.style(cell.styleId).text : sheet.rowHeights.has(row)) && !sheet.hiddenRows.has(row) && isAutoHeight(sheet.rowHeights.get(row))) rows.add(row)
    }
    if (rows.size) todo.push([sheet, fit, rows])
  }
  if (!todo.length) return
  // A row that there is no time for keeps its height: an estimate would come and go with the next step.
  const found = todo.map(([sheet, fit, rows]) => {
    const out = new Map<number, number | undefined>(), list = [...rows]
    for (let i = 0; i < list.length && !fit.late; i += 100) { const part = heightsOf(fit, wb, sheet, new Set(list.slice(i, i + 100))); if (!fit.late || i === 0) for (const [r, h] of part) out.set(r, h) }
    return [sheet, out] as const
  })
  if (found.some(([sheet, m]) => [...m].some(([r, h]) => differs(sheet, r, h)))) wb.transactInto(wb.historyToken, cs.label ?? 'Row height', () => { for (const [sheet, m] of found) apply(wb, sheet, m, false) }, 'system')
}
const differs = (sheet: Sheet, row: number, h: number | undefined): boolean => { const now = sheet.rowHeights.get(row); return h === undefined ? now !== undefined : now === undefined || Math.abs(plainHeight(now) - h) > 1 }

/** After a step: the automatic rows it touched. */
function follow(wb: Workbook, cs: ChangeSet): void {
  if (!on || (cs.origin !== 'user' && cs.origin !== 'claude')) return
  listen(wb)
  for (const id of new Set([...cs.cells.keys(), ...(cs.lines?.keys() ?? [])])) {
    const sheet = wb.getSheet(id), keys = cs.cells.get(id), lines = cs.lines?.get(id)
    if (!sheet || sheet.props.chartSheet) continue
    const all = !!lines?.fonts && followFonts(wb, sheet, lines.fonts)
    const fit = new Fitter(wb, sheet, keys), rows = new Set<number>(), free = (row: number) => !sheet.hiddenRows.has(row) && isAutoHeight(sheet.rowHeights.get(row))
    let last = -1
    for (const key of keys ?? []) {
      const row = Math.floor(key / MAX_COLS)
      if (row === last || rows.has(row)) continue
      const cell = sheet.cells.peek(key)
      // A row at the default height grows only for something that needs it; one that has grown may shrink.
      if (sheet.rowHeights.has(row) || (cell && fit.matters(cell))) { last = row; if (free(row)) rows.add(row) }
    }
    if (all) {
      for (const row of [...sheet.rowHeights.keys(), ...sheet.rowStyles.keys()]) if (free(row)) rows.add(row)
      sheet.cells.forEach((cell, key) => { const row = Math.floor(key / MAX_COLS); if (!rows.has(row) && fit.matters(cell) && free(row)) rows.add(row) })
    }
    for (const row of lines?.rows ?? []) if (free(row)) rows.add(row)
    for (const col of lines?.cols ?? []) sheet.cells.forEachInColumn(col, (row, cell) => { if (fit.style(cell.styleId).text && !rows.has(row) && free(row)) rows.add(row) })
    if (rows.size) apply(wb, sheet, heightsOf(fit, wb, sheet, rows), false)
  }
}
function apply(wb: Workbook, sheet: Sheet, heights: Map<number, number | undefined>, asked: boolean): void {
  for (const [row, h] of heights) {
    const now = sheet.rowHeights.get(row)
    // Another program measured a pixel more or less: its height stays.
    if (!asked && h !== undefined && now !== undefined && Math.abs(plainHeight(now) - h) <= 1) continue
    const next = h === undefined ? undefined : autoHeight(Math.min(MAX_ROW_HEIGHT, h))
    if (next !== now) wb.setRowHeight(sheet.id, row, next)
  }
}
commitHooks.push(follow)
settledHooks.push(followResults)

/** The default font changed: every automatic row, inside the step that changes it. */
export function refitRows(wb: Workbook): void {
  if (!on) return
  for (const sheet of wb.sheets) {
    if (sheet.props.chartSheet) continue
    const fit = new Fitter(wb, sheet, undefined), rows = new Set<number>(), add = (row: number) => { if (!sheet.hiddenRows.has(row) && isAutoHeight(sheet.rowHeights.get(row))) rows.add(row) }
    for (const row of [...sheet.rowHeights.keys(), ...sheet.rowStyles.keys()]) add(row)
    sheet.cells.forEach((c, key) => { if (fit.matters(c)) add(Math.floor(key / MAX_COLS)) })
    if (rows.size) apply(wb, sheet, heightsOf(fit, wb, sheet, rows), false)
  }
}

/** Format > AutoFit Row Height: also rows with a height of their own become automatic again. */
export function autofitRows(wb: Workbook, sheetId: string, from: number, to: number, opts?: { label?: string; origin?: 'user' | 'claude' }): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return
  wb.transact(opts?.label ?? 'AutoFit rows', () => {
    const used = sheet.cells.bounds(), rows = new Set<number>(), within = (r: number) => r >= from && r <= to && !sheet.hiddenRows.has(r)
    // Rows without anything in them only lose their height.
    for (const r of [...sheet.rowHeights.keys(), ...sheet.rowStyles.keys()]) if (within(r)) rows.add(r)
    if (used) for (let r = Math.max(from, used.start.row); r <= Math.min(to, used.end.row); r++) if (within(r)) rows.add(r)
    apply(wb, sheet, heightsOf(new Fitter(wb, sheet, undefined), wb, sheet, rows), true)
  }, opts?.origin ?? 'user')
}

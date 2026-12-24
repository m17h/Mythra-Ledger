/**
 * Page layout for printing / print preview / PDF (pure; no DOM).
 *
 * Sizes are CSS px at 96 dpi (the model's row heights and column widths are CSS px at zoom 1), so a
 * Letter page is 816 × 1056 px. Rules follow Excel:
 *  - the print area (or everything from A1 to the last cell used) is split into pages along rows and columns; each area of a
 *    multi-area print range starts on a new page;
 *  - manual page breaks start a new page unless a Fit To scaling is active (Excel ignores them then);
 *  - "Fit to W × H pages" picks the largest whole-percent scale ≤ 100% that fits (0 = automatic);
 *  - print titles repeat on every page that starts after them;
 *  - page order is "down, then over" unless set to "over, then down".
 *
 * The layout is compact: it keeps the row bands and column bands of each area, never the
 * rowBands × colBands page list (a whole-sheet selection would be tens of millions of pages).
 * Use pageAt / pageRange to get individual pages.
 */
import { MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'
import { isThread, noteBox } from '../comments'
import { keyToAddress } from '../model/address'
import type { Comment, PrintSettings } from '../model/types'
import { marginsOf, pageSizeInches, type Margins } from './paper'

export const PX_PER_INCH = 96

export interface SheetGeometry {
  rowHeight(row: number): number
  colWidth(col: number): number
}

interface Corner { row: number; col: number; dx?: number; dy?: number }
interface Anchored { anchor: { from: Corner; to: Corner; ext?: { w: number; h: number }; at?: { x: number; y: number } }; hidden?: boolean; noPrint?: boolean; group?: string }
/** What the sheet contains, for the default print area. */
export interface SheetExtent extends SheetGeometry {
  usedRange(): RangeAddress | null
  comments?: ReadonlyMap<number, Comment>
  props: { merges: RangeAddress[]; images?: Anchored[]; charts?: Anchored[]; shapes?: Anchored[] }
}

export type Band = [number, number]

export interface PageDef {
  /** 0-based position in the printed sequence of this sheet. */
  index: number
  /** Which print area (Excel prints each area of a multi-area print range on its own pages). */
  area: number
  rows: Band
  cols: Band
  /** Title rows / columns repeated on this page (null when the page itself starts within them). */
  titleRows: Band | null
  titleCols: Band | null
}

export interface AreaBands { rows: Band[]; cols: Band[] }

export interface PageLayout {
  /** Effective print scale (1 = 100%). */
  scale: number
  /** Oriented paper size and margins in px. */
  paper: { width: number; height: number }
  margins: Margins
  /** Printable area inside the margins, in px (paper space, i.e. already scaled). */
  content: { width: number; height: number }
  /** Size of the row-number column / column-letter row when headings print (sheet px, unscaled). */
  heading: { width: number; height: number }
  areas: RangeAddress[]
  /** Row and column bands of each area. */
  bands: AreaBands[]
  /** Total pages (sum over areas of rowBands × colBands). */
  pageCount: number
  /** Settings used, for page lookups. */
  titleRows: Band | null
  titleCols: Band | null
  overThenDown: boolean
}

export interface PaginateOptions {
  /** Print these ranges instead of the print area (File › Print › Print Selection). */
  areas?: RangeAddress[]
  ignorePrintArea?: boolean
  /** Paper code to assume when the sheet has none (defaults to the locale's). */
  paperFallback?: number
  /** Notes print as displayed: all of them are in view, not only those that stay so by themselves. */
  allNotes?: boolean
}

/** The default print area: used cells plus merged ranges and drawing objects (whole anchor rects). */
export function usedPrintRange(sheet: SheetExtent, notes?: 'visible' | 'all'): RangeAddress | null {
  const used = sheet.usedRange()
  let r = used ? { start: { ...used.start }, end: { ...used.end } } : null
  const grow = (a: RangeAddress) => {
    if (!r) { r = { start: { ...a.start }, end: { ...a.end } }; return }
    r.start.row = Math.min(r.start.row, a.start.row); r.start.col = Math.min(r.start.col, a.start.col)
    r.end.row = Math.max(r.end.row, a.end.row); r.end.col = Math.max(r.end.col, a.end.col)
  }
  for (const m of sheet.props.merges) if (r && m.start.row <= r.end.row && m.start.col <= r.end.col && m.end.row >= r.start.row && m.end.col >= r.start.col) grow(m)
  // An object that keeps its size ends where that takes it on the lines as they are now.
  const reach = (from: number, inside: number, size: number, of: (i: number) => number) => { let left = inside + size - of(from); while (left > 0.01 && from < MAX_ROWS) left -= of(++from); return from }
  for (const o of [...(sheet.props.images ?? []), ...(sheet.props.charts ?? []), ...(sheet.props.shapes ?? [])]) {
    if (o.hidden || o.noPrint || o.group !== undefined) continue
    const { from, ext, at } = o.anchor, rh = (i: number) => sheet.rowHeight(i), cw = (i: number) => sheet.colWidth(i)
    const start = at ? { row: reach(0, 0, at.y, rh), col: reach(0, 0, at.x, cw) } : from
    const a = ext ? { from: start, to: at ? { row: reach(0, 0, at.y + ext.h, rh), col: reach(0, 0, at.x + ext.w, cw) } : { row: reach(from.row, from.dy ?? 0, ext.h, rh), col: reach(from.col, from.dx ?? 0, ext.w, cw) } } : o.anchor
    grow({ start: { row: Math.min(a.from.row, a.to.row), col: Math.min(a.from.col, a.to.col) }, end: { row: Math.max(a.from.row, a.to.row), col: Math.max(a.from.col, a.to.col) } })
  }
  // Notes that print where they are displayed.
  if (notes) for (const [key, c] of sheet.comments ?? []) {
    if (isThread(c) || (notes === 'visible' && !c.visible)) continue
    const at = keyToAddress(key), b = noteBox(c), rh = (i: number) => sheet.rowHeight(i), cw = (i: number) => sheet.colWidth(i)
    grow({ start: at, end: { row: Math.max(at.row, reach(at.row, b.dy, b.h, rh)), col: Math.max(at.col, reach(at.col, cw(at.col) + b.dx, b.w, cw)) } })
  }
  return r
}

/** Whole-row / whole-column selections print only as far as the sheet has content, like Excel. */
function clipToContent(a: RangeAddress, used: RangeAddress | null): RangeAddress | null {
  const allRows = a.start.row === 0 && a.end.row >= MAX_ROWS - 1
  const allCols = a.start.col === 0 && a.end.col >= MAX_COLS - 1
  if (!allRows && !allCols) return a
  if (!used) return null
  const r = {
    start: { row: allRows ? used.start.row : a.start.row, col: allCols ? used.start.col : a.start.col },
    end: { row: allRows ? used.end.row : a.end.row, col: allCols ? used.end.col : a.end.col }
  }
  return r.start.row <= r.end.row && r.start.col <= r.end.col ? r : null
}

export function allPrintAreas(print: PrintSettings | undefined): RangeAddress[] {
  return print?.printArea ? [print.printArea, ...(print.extraPrintAreas ?? [])] : []
}

export function printAreas(sheet: SheetExtent, print: PrintSettings | undefined, opts: PaginateOptions = {}): RangeAddress[] {
  if (opts.areas?.length) {
    const used = usedPrintRange(sheet)
    return opts.areas.map((a) => clipToContent(a, used)).filter((a): a is RangeAddress => !!a)
  }
  if (!opts.ignorePrintArea && print?.printArea) return allPrintAreas(print)
  // Without a print area Excel prints from A1, empty lines before the first cell used included.
  const used = usedPrintRange(sheet, print?.comments === 'asDisplayed' ? (opts.allNotes ? 'all' : 'visible') : undefined)
  return used ? [{ start: { row: 0, col: 0 }, end: used.end }] : []
}

export function isFitToPage(print: PrintSettings | undefined): boolean {
  return print?.fitToWidth !== undefined || print?.fitToHeight !== undefined
}

const sum = (from: number, to: number, size: (i: number) => number) => {
  let t = 0
  for (let i = from; i <= to; i++) t += size(i)
  return t
}

/** Split [from, to] into bands that fit `avail(start)` px, honouring manual breaks. */
function bands(from: number, to: number, size: (i: number) => number, avail: (start: number) => number, breaks: Set<number>): Band[] {
  const out: Band[] = []
  let start = from, used = 0, room = avail(from), visible = false
  for (let i = from; i <= to; i++) {
    const s = size(i)
    if (i > start && (breaks.has(i) || (s > 0 && used + s > room + 0.01))) {
      // A band made only of hidden lines prints nothing.
      if (visible) out.push([start, i - 1])
      start = i; used = 0; room = avail(i); visible = false
    }
    used += s
    if (s > 0) visible = true
  }
  if (visible) out.push([start, to])
  return out
}

function headingSize(areas: RangeAddress[]): { width: number; height: number } {
  const maxRow = areas.reduce((m, a) => Math.max(m, a.end.row), 0)
  return { width: Math.max(26, 10 + 7 * String(maxRow + 1).length), height: 20 }
}

type Base = Omit<PageLayout, 'scale' | 'bands' | 'pageCount'>

function bandsAt(sheet: SheetGeometry, print: PrintSettings | undefined, areas: RangeAddress[], scale: number, useBreaks: boolean, base: Base): AreaBands[] {
  const titleRows = base.titleRows, titleCols = base.titleCols
  const rowSize = (i: number) => sheet.rowHeight(i), colSize = (i: number) => sheet.colWidth(i)
  const headings = !!print?.headings
  const availW = base.content.width / scale - (headings ? base.heading.width : 0)
  const availH = base.content.height / scale - (headings ? base.heading.height : 0)
  const titleH = titleRows ? sum(titleRows[0], titleRows[1], rowSize) : 0
  const titleW = titleCols ? sum(titleCols[0], titleCols[1], colSize) : 0
  const rowBreaks = new Set(useBreaks ? print?.rowBreaks ?? [] : [])
  const colBreaks = new Set(useBreaks ? print?.colBreaks ?? [] : [])
  return areas.map((a) => ({
    rows: bands(a.start.row, a.end.row, rowSize, (s) => Math.max(1, availH - (titleRows && s > titleRows[1] ? titleH : 0)), rowBreaks),
    cols: bands(a.start.col, a.end.col, colSize, (s) => Math.max(1, availW - (titleCols && s > titleCols[1] ? titleW : 0)), colBreaks)
  }))
}

const countOf = (b: AreaBands[]) => b.reduce((n, a) => n + a.rows.length * a.cols.length, 0)

export function paginate(sheet: SheetExtent, print: PrintSettings | undefined, opts: PaginateOptions = {}): PageLayout {
  const size = pageSizeInches(print, opts.paperFallback)
  const margins = marginsOf(print)
  const paper = { width: size.width * PX_PER_INCH, height: size.height * PX_PER_INCH }
  const content = {
    width: Math.max(PX_PER_INCH * 0.5, paper.width - (margins.left + margins.right) * PX_PER_INCH),
    height: Math.max(PX_PER_INCH * 0.5, paper.height - (margins.top + margins.bottom) * PX_PER_INCH)
  }
  const areas = printAreas(sheet, print, opts)
  const base: Base = { paper, margins, content, heading: headingSize(areas), areas, titleRows: print?.printTitlesRows ?? null, titleCols: print?.printTitlesCols ?? null, overThenDown: print?.pageOrder === 'overThenDown' }
  const done = (scale: number, b: AreaBands[]): PageLayout => ({ ...base, scale, bands: b, pageCount: countOf(b) })
  const scale = isFitToPage(print) ? 1 : Math.min(4, Math.max(0.1, (print?.scale ?? 100) / 100))
  if (!areas.length) return done(scale, [])
  if (!isFitToPage(print)) {
    return done(scale, bandsAt(sheet, print, areas, scale, true, base))
  }
  const wide = print?.fitToWidth ?? 0, tall = print?.fitToHeight ?? 0
  const fits = (b: AreaBands[]) => b.every((a) => (!wide || a.cols.length <= wide) && (!tall || a.rows.length <= tall))
  // Start from a direct estimate, then step down a percent at a time until it fits.
  const headings = !!print?.headings
  let estimate = 1
  for (const a of areas) {
    const w = sum(a.start.col, a.end.col, (i) => sheet.colWidth(i)) + (headings ? base.heading.width : 0)
    const h = sum(a.start.row, a.end.row, (i) => sheet.rowHeight(i)) + (headings ? base.heading.height : 0)
    if (wide && w > 0) estimate = Math.min(estimate, (wide * content.width) / w)
    if (tall && h > 0) estimate = Math.min(estimate, (tall * content.height) / h)
  }
  let pct = Math.max(10, Math.min(100, Math.floor(estimate * 100 + 1e-9)))
  let b = bandsAt(sheet, print, areas, pct / 100, false, base)
  while (pct > 10 && !fits(b)) {
    pct--
    b = bandsAt(sheet, print, areas, pct / 100, false, base)
  }
  return done(pct / 100, b)
}

/** The largest whole-percent scale (at least 10%) at which these lines fit on one page. */
export function scaleFor(sheet: SheetGeometry, print: PrintSettings | undefined, layout: PageLayout, axis: 'row' | 'col', [from, to]: Band): number {
  const size = axis === 'row' ? (i: number) => sheet.rowHeight(i) : (i: number) => sheet.colWidth(i), titles = axis === 'row' ? layout.titleRows : layout.titleCols
  const room = axis === 'row' ? layout.content.height : layout.content.width, heading = !print?.headings ? 0 : axis === 'row' ? layout.heading.height : layout.heading.width
  const px = sum(from, to, size) + heading + (titles && from > titles[1] ? sum(titles[0], titles[1], size) : 0)
  return px > 0 ? Math.max(0.1, Math.floor((room / px) * 100 + 1e-9) / 100) : 4
}

/** The page at 0-based `index` of the layout (null when out of range). */
export function pageAt(layout: PageLayout, index: number): PageDef | null {
  if (!Number.isInteger(index) || index < 0 || index >= layout.pageCount) return null
  let rest = index
  for (let area = 0; area < layout.bands.length; area++) {
    const { rows, cols } = layout.bands[area]
    const n = rows.length * cols.length
    if (rest >= n) { rest -= n; continue }
    const r = layout.overThenDown ? Math.floor(rest / cols.length) : rest % rows.length
    const c = layout.overThenDown ? rest % cols.length : Math.floor(rest / rows.length)
    const tr = layout.titleRows, tc = layout.titleCols
    return {
      index, area, rows: rows[r], cols: cols[c],
      titleRows: tr && rows[r][0] > tr[1] ? tr : null,
      titleCols: tc && cols[c][0] > tc[1] ? tc : null
    }
  }
  return null
}

/** Pages [from, to) of the layout (0-based, clamped). */
export function pageRange(layout: PageLayout, from = 0, to = layout.pageCount): PageDef[] {
  const out: PageDef[] = []
  for (let i = Math.max(0, from); i < Math.min(to, layout.pageCount); i++) out.push(pageAt(layout, i)!)
  return out
}

/** Page break positions for page-break lines on the grid: first row/col index of every page after the first. */
export function pageBreakLines(layout: PageLayout): { rows: number[]; cols: number[] } {
  const rows = new Set<number>(), cols = new Set<number>()
  layout.bands.forEach((b, i) => {
    const a = layout.areas[i]
    for (const [s] of b.rows) if (s > a.start.row) rows.add(s)
    for (const [s] of b.cols) if (s > a.start.col) cols.add(s)
  })
  return { rows: [...rows].sort((x, y) => x - y), cols: [...cols].sort((x, y) => x - y) }
}

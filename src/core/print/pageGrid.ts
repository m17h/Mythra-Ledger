/**
 * Pages over the whole sheet, for Page Layout view: the print area is cut into the pages it prints
 * on, and the sheet goes on in pages after it. Pure; positions are those of the view (px at its zoom).
 */
import type { Axis } from '../model/axis'
import type { PrintSettings } from '../model/types'
import { isFitToPage, type Band, type PageLayout } from './pagination'

/**
 * First lines of the pages along one direction. The same rules as `paginate`, by offsets instead of
 * line by line, so that a million rows cost no more than their pages.
 */
export function pageStarts(lines: Axis, room: (start: number) => number, forced: Iterable<number>): number[] {
  const stops = [...new Set(forced)].filter((i) => i > 0 && i < lines.count).sort((a, b) => a - b), out: number[] = []
  let start = 0, next = 0
  while (start < lines.count) {
    while (next < stops.length && stops[next] <= start) next++
    const stop = stops[next] ?? lines.count, from = lines.offset(start), to = from + room(start) + 0.01
    const over = lines.offset(stop) <= to ? stop : Math.min(stop, Math.max(lines.indexAt(to), lines.nextVisible(lines.nextVisible(start) + 1)))
    // Hidden lines alone make no page.
    if (lines.offset(over) > from) out.push(start)
    start = over
  }
  return out.length ? out : [0]
}

/** Starts of all pages of a sheet; the edges of its print areas start new ones. */
export function sheetPages(own: { rows: Axis; cols: Axis }, print: PrintSettings | undefined, layout: PageLayout): { rows: number[]; cols: number[] } {
  const manual = !isFitToPage(print), areas = print?.printArea ? layout.areas : []
  const along = (lines: Axis, room: number, titles: Band | null, breaks: number[] | undefined, edges: number[]) => {
    const px = titles ? lines.offset(titles[1] + 1) - lines.offset(titles[0]) : 0
    return pageStarts(lines, (s) => Math.max(1, room / layout.scale - (titles && s > titles[1] ? px : 0)), [...(manual ? breaks ?? [] : []), ...edges])
  }
  return {
    rows: along(own.rows, layout.content.height - (print?.headings ? layout.heading.height * layout.scale : 0), layout.titleRows, print?.rowBreaks, areas.flatMap((a) => [a.start.row, a.end.row + 1])),
    cols: along(own.cols, layout.content.width - (print?.headings ? layout.heading.width * layout.scale : 0), layout.titleCols, print?.colBreaks, areas.flatMap((a) => [a.start.col, a.end.col + 1]))
  }
}

/** Where the lines of a sheet stand when they are laid out on pages with a gap between them. */
export class PageAxis {
  /** `paper`: size of a page; `margin`: before its first line; `room`: between the margins. */
  constructor(readonly lines: Axis, readonly starts: readonly number[], readonly titles: Band | null, readonly paper: number, readonly margin: number, readonly room: number, readonly gap: number) {}

  get count(): number { return this.starts.length }
  /** Start of a page's paper; that after the last one is the end of all. */
  page(k: number): number { return this.gap + k * (this.paper + this.gap) }
  get total(): number { return this.page(this.count) }
  last(k: number): number { return (this.starts[k + 1] ?? this.lines.count) - 1 }
  /** Room of the repeated titles on a page. */
  titleSize(k: number): number { const t = this.titles; return t && this.starts[k] > t[1] ? this.lines.offset(t[1] + 1) - this.lines.offset(t[0]) : 0 }
  /** Where the first line of a page begins. */
  body(k: number): number { return this.page(k) + this.margin + this.titleSize(k) }
  size(k: number): number { return this.lines.offset(this.last(k) + 1) - this.lines.offset(this.starts[k]) }

  pageOf(line: number): number {
    let lo = 0, hi = this.starts.length - 1
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (this.starts[mid] <= line) lo = mid; else hi = mid - 1 }
    return lo
  }
  at(line: number): number { const k = this.pageOf(line); return this.body(k) + this.lines.offset(line) - this.lines.offset(this.starts[k]) }
  /** The page at a position; the gap between two belongs half to each. */
  pageAt(px: number): number { return Math.max(0, Math.min(this.count - 1, Math.floor((px - this.gap / 2) / (this.paper + this.gap)))) }
  /** The nearest line on the page there. */
  lineAt(px: number): number {
    const k = this.pageAt(px), into = Math.max(0, Math.min(px - this.body(k), this.size(k) - 0.01))
    return Math.max(this.starts[k], Math.min(this.last(k), this.lines.indexAt(this.lines.offset(this.starts[k]) + into)))
  }
  /** On a line (`slop` px around count too), not in a margin or between pages. */
  inside(px: number, slop = 0): boolean { const k = this.pageAt(px), d = px - this.body(k); return d >= -slop && d < this.size(k) + slop }
}

export interface PagePlace { index: number; count: number }
/** Which printed page a cell is on; null when it does not print. */
export function pageOfCell(layout: PageLayout, row: number, col: number): PagePlace | null {
  const on = (bands: Band[], i: number) => bands.findIndex((b) => i >= b[0] && i <= b[1])
  let before = 0
  for (const { rows, cols } of layout.bands) {
    const r = on(rows, row), c = on(cols, col)
    if (r >= 0 && c >= 0) return { index: before + (layout.overThenDown ? r * cols.length + c : c * rows.length + r), count: layout.pageCount }
    before += rows.length * cols.length
  }
  return null
}

/** Which header (and footer) a page shows, by its number on the sheet. */
export function headerKind(print: PrintSettings | undefined, index: number): 'first' | 'even' | 'normal' {
  return print?.differentFirst && index === 0 ? 'first' : print?.differentOddEven && (index + (print.firstPageNumber ?? 1)) % 2 === 0 ? 'even' : 'normal'
}

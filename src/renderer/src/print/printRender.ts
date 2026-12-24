/**
 * Renders printed pages as static HTML (absolutely positioned boxes in CSS px at 96 dpi). The same
 * markup is shown in File › Print's preview and placed in the print-only root for the system print
 * dialog / PDF export, so what you preview is what prints.
 *
 * Every page: header and footer (Excel codes), and up to four blocks (title rows/cols × page body)
 * plus optional headings. Each block clips its own cells so merges and overflowing text stop at the
 * block edge, like Excel. Colours are always "light": automatic text is black on white paper.
 */
import { commentsOf, isThread, NOTE_FILL, NOTE_FONT, noteRect, postsOf } from '@core/comments'
import { colToLetters, formatAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import { pictureOf, type BorderEdge, type Cell, type CellPicture, type CellStyle, type ChartDef, type FontStyle, type ImageDef, type PrintSettings } from '@core/model/types'
import { formatHeaderFooter, type HfRun, type HfSections } from '@core/print/headerFooter'
import { pageAt, paginate, type PageDef, type PageLayout, type PaginateOptions } from '@core/print/pagination'
import { paperOf } from '@core/print/paper'
import { mergeStyle } from '@core/model/styles'
import { checkboxSvg } from '../grid/checkbox'
import { showsCheckbox } from '@core/commands/checkboxes'
import { textLine } from '@core/model/rowHeight'
import { autoInk, fitNumber, fontCss as canvasFont, formatted, fontFamily, NUMBER_ROOM } from '../grid/render'
import { paintOf, paintSvg, type Paint } from '../grid/fills'
import { runsOf, segments } from '@core/model/richText'
import { cssFamily, fontNameOf } from '@core/model/theme'
import type { DeepReadonly } from '@core/model/styles'
import { CfEvaluator } from '../grid/cf'
import { overTable, tableLook } from '../grid/tableLook'
import { hasLive, liveData, NO_LIVE, type LiveData } from '@core/shapes/live'
import { boundsOf, placeAll, sheetAxes, type Axes, type Place, type Placed } from '@core/shapes/place'
import { imageHtml, placeCss, type CellsPicture, type ShapeContext } from '@core/shapes/render'
import { objectHtml } from '@core/shapes/controls'
import { resolveChartData, type ChartData } from '@core/charts/data'
import { buildScene } from '@core/charts/scene'
import { chartSvg } from '@core/charts/svg'
import { hostFor } from '../host/current'
import { tileCfEvaluator } from '../host/tileCf'

export interface PrintJobOptions {
  what: 'active' | 'workbook' | 'selection'
  ignorePrintArea?: boolean
  /** 1-based inclusive page range over the whole job. */
  from?: number
  to?: number
  /** Print Selection with a chart selected: that chart, on a page of its own. */
  chartId?: string
  /** Notes > Show All Notes is on: "As displayed" prints all of them. */
  allNotes?: boolean
}

/** Page setup of a sheet. A chart sheet is landscape unless it says otherwise, as in Excel. */
export const printOf = (sheet: Sheet): PrintSettings => (sheet.props.chartSheet ? { orientation: 'landscape', ...dropUnset(sheet.props.print) } : sheet.props.print ?? {})
const dropUnset = (p: PrintSettings | undefined): PrintSettings => Object.fromEntries(Object.entries(p ?? {}).filter(([, v]) => v !== undefined))

export interface JobPage {
  sheet: Sheet
  /** The page is this chart, filling the margins. */
  chart?: ChartDef
  /** A page of comments after the sheet. */
  notes?: readonly NoteLine[]
  layout: PageLayout
  page: PageDef
  /** Number printed by &P. */
  number: number
  /** First page of its sheet (for "Different first page"). */
  firstOfSheet: boolean
}

export interface JobSheet {
  sheet: Sheet
  chart?: ChartDef
  /** Comments at the end of the sheet, by pages. */
  notes: NoteLine[][]
  layout: PageLayout
  /** 0-based index of this sheet's first page within the job. */
  start: number
  /** &P number of this sheet's first page. */
  firstNumber: number
}

/**
 * A print job is compact: per-sheet layouts (row/column bands) and a page count. Pages are produced
 * on demand (jobPage / pagesInRange), so even a huge selection costs only its bands, not its pages.
 */
export interface PrintJob { sheets: JobSheet[]; total: number }

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const px = (n: number) => `${Math.round(n * 100) / 100}px`

/** One page, whatever its cells are like. */
function chartLayout(sheet: Sheet): PageLayout {
  const { paper, margins, content, heading } = paginate(sheet, printOf(sheet), { areas: [] })
  return { paper, margins, content, heading, scale: 1, areas: [], bands: [{ rows: [[0, 0]], cols: [[0, 0]] }], pageCount: 1, titleRows: null, titleCols: null, overThenDown: false }
}

/** Lay out the job (cheap: bands only, no page list and no HTML). */
export function buildJob(wb: Workbook, activeSheetId: string, selection: RangeAddress[], opts: PrintJobOptions): PrintJob {
  const list = opts.what === 'workbook' ? wb.sheets.filter((s) => !s.props.hidden) : [wb.getSheet(activeSheetId) ?? wb.sheets[0]]
  const sheets: JobSheet[] = []
  let total = 0, next = 1
  for (const sheet of list) {
    const chart = sheet.props.chartSheet ? sheet.props.charts[0] : opts.what === 'selection' && opts.chartId ? sheet.props.charts.find((c) => c.id === opts.chartId) : undefined
    const po: PaginateOptions = { ignorePrintArea: opts.ignorePrintArea, allNotes: opts.allNotes }
    if (opts.what === 'selection') po.areas = selection
    const layout = chart ? chartLayout(sheet) : paginate(sheet, sheet.props.print, po)
    const firstNumber = sheet.props.print?.firstPageNumber ?? next
    const notes = !chart && printOf(sheet).comments === 'atEnd' && layout.pageCount ? notePages(sheet, layout) : []
    sheets.push({ sheet, layout, notes, start: total, firstNumber, ...(chart ? { chart } : {}) })
    total += layout.pageCount + notes.length
    next = firstNumber + layout.pageCount + notes.length
  }
  return { sheets, total }
}

/** The job's page at 0-based `index` (null when out of range). */
export function jobPage(job: PrintJob, index: number): JobPage | null {
  if (!Number.isInteger(index) || index < 0 || index >= job.total) return null
  for (const js of job.sheets) {
    const local = index - js.start
    if (local < 0 || local >= js.layout.pageCount + js.notes.length) continue
    if (local >= js.layout.pageCount) return { sheet: js.sheet, layout: js.layout, page: { index: local, area: 0, rows: [0, 0], cols: [0, 0], titleRows: null, titleCols: null }, number: js.firstNumber + local, firstOfSheet: false, notes: js.notes[local - js.layout.pageCount] }
    const page = pageAt(js.layout, local)
    return page ? { sheet: js.sheet, layout: js.layout, page, number: js.firstNumber + local, firstOfSheet: local === 0, ...(js.chart ? { chart: js.chart } : {}) } : null
  }
  return null
}

// ----- comments at the end of a sheet

export interface NoteLine { text: string; /** Its first words, in bold. */ label?: string }
const NOTE_LINE = 17, NOTE_TEXT = '13.33px Arial, Helvetica, sans-serif'
/** The comments and notes on what prints, one after the other, cut into lines and pages. */
function notePages(sheet: Sheet, layout: PageLayout): NoteLine[][] {
  const lines: NoteLine[] = [], { width, height } = layout.content
  const add = (label: string, text: string) => {
    let first = true
    for (const part of text.split('\n')) for (const line of wrapped(`${first ? label : ''}${part}`, width)) { lines.push(first ? { text: line, label } : { text: line }); first = false }
  }
  for (const { row, col, comment } of commentsOf(sheet)) {
    if (!layout.areas.some((a) => row >= a.start.row && row <= a.end.row && col >= a.start.col && col <= a.end.col)) continue
    if (lines.length) lines.push({ text: '' })
    add('Cell: ', formatAddress({ row, col }))
    if (!isThread(comment)) add('Note: ', comment.text)
    else postsOf(comment).forEach((p, i) => add(i ? 'Reply: ' : 'Comment: ', `${p.author ? `${p.author}: ` : ''}${p.text}`))
  }
  const per = Math.max(1, Math.floor(height / NOTE_LINE)), out: NoteLine[][] = []
  for (let i = 0; i < lines.length; ) {
    while (lines[i]?.text === '') i++ // no page begins with the space between two
    if (i < lines.length) out.push(lines.slice(i, i + per))
    i += per
  }
  return out
}
function wrapped(text: string, width: number): string[] {
  const size = (t: string) => widthOf(NOTE_TEXT, t) ?? t.length * 6.8, out: string[] = []
  let line = ''
  for (const word of text.split(/(?<= )/)) {
    if (line && size((line + word).trimEnd()) > width) { out.push(line.trimEnd()); line = '' }
    let rest = word
    while (rest.length > 1 && size(rest.trimEnd()) > width) { let n = Math.max(1, Math.floor((rest.length * width) / size(rest))); while (n > 1 && size(rest.slice(0, n)) > width) n--; out.push(rest.slice(0, n)); rest = rest.slice(n) }
    line += rest
  }
  return [...out, line.trimEnd()]
}

/** Number of pages in a 1-based inclusive page range (no pages are built). */
export function rangeCount(job: PrintJob, from?: number, to?: number): number {
  const a = Math.max(1, from ?? 1), b = Math.min(job.total, to ?? job.total)
  return Math.max(0, b - a + 1)
}

/** Pages within the requested page range (1-based, inclusive), at most `limit` of them. */
export function pagesInRange(job: PrintJob, from?: number, to?: number, limit = Infinity): JobPage[] {
  const a = Math.max(1, from ?? 1), b = Math.min(job.total, to ?? job.total, a - 1 + limit)
  const out: JobPage[] = []
  for (let i = a - 1; i < b; i++) out.push(jobPage(job, i)!)
  return out
}

// ---------------------------------------------------------------------------
// geometry helpers
// ---------------------------------------------------------------------------

interface Axis { from: number; to: number; pos: number[]; size: number }
function axis(from: number, to: number, size: (i: number) => number): Axis {
  const pos: number[] = []
  let t = 0
  for (let i = from; i <= to; i++) { pos.push(t); t += size(i) }
  return { from, to, pos, size: t }
}
/** Offset of line `i` relative to the axis start (works outside the axis too, for merges). */
function offset(a: Axis, i: number, size: (i: number) => number): number {
  if (i >= a.from && i <= a.to) return a.pos[i - a.from]
  let t = 0
  if (i < a.from) { for (let k = i; k < a.from; k++) t -= size(k); return t }
  t = a.size
  for (let k = a.to + 1; k < i; k++) t += size(k)
  return t
}

function edgeCss(e: BorderEdge): string {
  const color = e.color ?? '#000000'
  switch (e.style) {
    case 'medium': return `2px solid ${color}`
    case 'thick': return `3px solid ${color}`
    case 'double': return `3px double ${color}`
    case 'dashed': return `1px dashed ${color}`
    case 'mediumDashed': case 'mediumDashDot': case 'mediumDashDotDot': case 'slantDashDot': return `2px dashed ${color}`
    case 'dotted': case 'hair': return `1px dotted ${color}`
    case 'dashDot': case 'dashDotDot': return `1px dashed ${color}`
    default: return `1px solid ${color}`
  }
}
const edgeWidth = (e: BorderEdge) => (e.style === 'thick' || e.style === 'double' ? 3 : /^medium|slant/.test(e.style) ? 2 : 1)

function fontCss(f: DeepReadonly<FontStyle>, wb: Workbook, scale = 1): string {
  const pt = Math.round((f.size ?? wb.props.defaultFont.size) * (f.vertAlign ? 0.75 : 1) * scale * 100) / 100
  return `font-family:${esc(fontFamily(fontNameOf(f, wb.theme), wb.props.defaultFont.name)).replace(/&quot;/g, "'")};font-size:${pt}pt;${f.bold ? 'font-weight:bold;' : ''}${f.italic ? 'font-style:italic;' : ''}${deco(f)}`
}
/** Underline and strikethrough. (Text decorations of a box cannot be switched off for a part of it.) */
function deco(f: DeepReadonly<FontStyle> | undefined): string {
  const lines = [f?.underline ? 'underline' : '', f?.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  return `${lines ? `text-decoration:${lines};` : ''}${f?.underline === 'double' || f?.underline === 'doubleAccounting' ? 'text-decoration-style:double;' : ''}`
}

/** A filled box: one colour as CSS, patterns and gradients as an image. */
function fillBox(fill: Paint, x: number, y: number, w: number, h: number): string {
  const at = `left:${px(x)};top:${px(y)};width:${px(w)};height:${px(h)}`
  return typeof fill === 'string' ? `<div class="pp-fill" style="${at};background:${esc(fill)}"></div>` : `<div class="pp-fill" style="${at}">${paintSvg(fill, w, h)}</div>`
}

let mctx: CanvasRenderingContext2D | null | undefined
/** Width of a text on screen metrics; null where nothing can measure (tests). */
function widthOf(font: string, text: string): number | null {
  if (mctx === undefined) mctx = typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d')
  if (!mctx) return null
  mctx.font = font
  return mctx.measureText(text).width
}

const isEmpty = (c: Cell | undefined) => !c || (c.formula === undefined && (c.value === null || c.value === ''))

// ---------------------------------------------------------------------------
// blocks
// ---------------------------------------------------------------------------

interface BlockCtx {
  wb: Workbook; sheet: Sheet; print: PrintSettings; cf: CfEvaluator | null; version: number | undefined
  charts?: ChartDataMap
  allNotes?: boolean
  /** What the shapes of a sheet show of cells, read beforehand where those live on the DocumentHost. */
  live?: ReadonlyMap<string, LiveData>
  /** HTML of the cells linked pictures show, by reference; without it they show their last picture. */
  cells?: ReadonlyMap<string, CellsPicture>
}

let lastPlaced: { wb: Workbook; sheet: Sheet; version: number | undefined; props: unknown; placed: Placed[]; axes: Axes } | null = null
/** The objects of a sheet that print, with their places (kept for the next block). */
function placedOn(wb: Workbook, sheet: Sheet, version: number | undefined): { placed: Placed[]; axes: Axes } {
  if (version === undefined || lastPlaced?.wb !== wb || lastPlaced.sheet !== sheet || lastPlaced.version !== version || lastPlaced.props !== sheet.props) {
    const axes = sheetAxes(sheet), off = new Set<string>()
    const placed = placeAll(sheet.props, axes).filter((p) => { const no = p.hidden || !!p.ref.obj.noPrint || p.groups.some((g) => off.has(g)); if (no) off.add(p.ref.obj.id); return !no })
    lastPlaced = { wb, sheet, version, props: sheet.props, placed, axes }
  }
  return lastPlaced!
}
const pictureHtml = (ctx: BlockCtx, im: ImageDef, p: Place): string => imageHtml(im, p.w, p.h, ctx.wb.theme.colors, p, im.source ? ctx.cells?.get(im.source) : undefined)

/** A block of cells as on paper, for pictures of cells. */
export function cellsHtml(wb: Workbook, sheet: Sheet, range: RangeAddress, version: number, gridlines = false): CellsPicture {
  const b = renderBlock({ wb, sheet, version, print: { gridlines }, cf: cfFor(wb, sheet, version) }, [range.start.row, range.end.row], [range.start.col, range.end.col], 0, 0)
  return { ...b, html: `<div style="font:11pt/1.2 Calibri,Carlito,'Segoe UI',Arial,sans-serif;color:#000">${b.html}</div>` }
}

function renderBlock(ctx: BlockCtx, rows: [number, number], cols: [number, number], x: number, y: number): { html: string; w: number; h: number } {
  const { wb, sheet, print } = ctx
  const rh = (i: number) => sheet.rowHeight(i), cw = (i: number) => sheet.colWidth(i)
  const ra = axis(rows[0], rows[1], rh), ca = axis(cols[0], cols[1], cw)
  const parts: string[] = []
  const merges = sheet.props.merges.filter((m) => m.start.row <= rows[1] && m.end.row >= rows[0] && m.start.col <= cols[1] && m.end.col >= cols[0])
  const mergeAt = (r: number, c: number) => merges.find((m) => r >= m.start.row && r <= m.end.row && c >= m.start.col && c <= m.end.col)
  const look = tableLook(sheet, { start: { row: rows[0], col: cols[0] }, end: { row: rows[1], col: cols[1] } }, ctx, wb.theme.colors, wb.props.tableStyles)
  const styleAt = (r: number, c: number) => {
    const own = wb.shownStyle(sheet.styleIdAt(r, c)) as CellStyle
    const base = look ? overTable(look(r, c), own) : own
    const res = ctx.cf?.evaluate(r, c) ?? null
    return { st: res?.style ? mergeStyle(base, res.style) : base, res }
  }

  // 1. fills (non-merged cells)
  for (let r = rows[0]; r <= rows[1]; r++) {
    const h = rh(r)
    if (!h) continue
    for (let c = cols[0]; c <= cols[1]; c++) {
      const w = cw(c)
      if (!w || mergeAt(r, c)) continue
      const { st, res } = styleAt(r, c)
      const fill = res?.fill ?? paintOf(st.fill, '#000000')
      if (fill && !print.blackAndWhite) parts.push(fillBox(fill, ca.pos[c - cols[0]], ra.pos[r - rows[0]], w, h))
    }
  }
  // 2. gridlines
  if (print.gridlines) {
    for (let c = cols[0]; c <= cols[1] + 1; c++) {
      if (c <= cols[1] && !cw(c)) continue
      parts.push(`<div class="pp-gv" style="left:${px(c > cols[1] ? ca.size - 1 : ca.pos[c - cols[0]])};height:${px(ra.size)}"></div>`)
    }
    for (let r = rows[0]; r <= rows[1] + 1; r++) {
      if (r <= rows[1] && !rh(r)) continue
      parts.push(`<div class="pp-gh" style="top:${px(r > rows[1] ? ra.size - 1 : ra.pos[r - rows[0]])};width:${px(ca.size)}"></div>`)
    }
  }
  // 3. merged cells (covering the gridlines inside them)
  for (const m of merges) {
    const mx = offset(ca, m.start.col, cw), my = offset(ra, m.start.row, rh)
    let w = 0, h = 0
    for (let c = m.start.col; c <= m.end.col; c++) w += cw(c)
    for (let r = m.start.row; r <= m.end.row; r++) h += rh(r)
    const { st, res } = styleAt(m.start.row, m.start.col)
    const fill = print.blackAndWhite ? '#ffffff' : res?.fill ?? paintOf(st.fill, '#000000') ?? '#ffffff'
    const inset = print.gridlines ? 1 : 0
    parts.push(fillBox(fill, mx + inset, my + inset, w - inset, h - inset))
    const cell = sheet.getCell(m.start.row, m.start.col)
    if (cell && !isEmpty(cell) && !res?.hideValue) parts.push(textBox(ctx, cell, st, mx, my, w, h, mx, mx + w, true))
    parts.push(bordersOf(st, mx, my, w, h))
  }
  // 4. borders, then text (non-merged)
  for (let r = rows[0]; r <= rows[1]; r++) {
    const h = rh(r)
    if (!h) continue
    const y0 = ra.pos[r - rows[0]]
    for (let c = cols[0]; c <= cols[1]; c++) {
      const w = cw(c)
      if (!w || mergeAt(r, c)) continue
      const x0 = ca.pos[c - cols[0]]
      const { st, res } = styleAt(r, c)
      if (st.border) parts.push(bordersOf(st, x0, y0, w, h))
      const cell = sheet.getCell(r, c)
      if (!cell || isEmpty(cell) || res?.hideValue) continue
      // Text spills into empty neighbours (not for numbers, wrapped or filled text), as on screen.
      let left = x0, right = x0 + w
      const al = st.alignment ?? {}
      const fv = formatted(cell, st.numberFormat)
      const spills = typeof cell.value === 'string' && !al.wrapText && !al.shrinkToFit && al.horizontal !== 'fill' && !fv.fill
      if (spills) {
        const h0 = al.horizontal && al.horizontal !== 'general' ? al.horizontal : fv.align
        if (h0 === 'left' || h0 === 'center' || h0 === 'justify' || h0 === 'distributed') for (let k = c + 1; k <= cols[1] && isEmpty(sheet.getCell(r, k)) && !mergeAt(r, k); k++) right += cw(k)
        if (h0 === 'right' || h0 === 'center') for (let k = c - 1; k >= cols[0] && isEmpty(sheet.getCell(r, k)) && !mergeAt(r, k); k--) left -= cw(k)
        if (h0 === 'center') { const half = Math.min(x0 - left, right - x0 - w); left = x0 - half; right = x0 + w + half }
      }
      parts.push(textBox(ctx, cell, st, x0, y0, w, h, left, right, false))
    }
  }
  // 5. charts, pictures and shapes on this block, from back to front
  {
    const { placed, axes } = placedOn(wb, sheet, ctx.version), x0 = axes.cols.offset(cols[0]), y0 = axes.rows.offset(rows[0])
    const live = !hasLive(sheet) ? NO_LIVE : ctx.live?.get(sheet.id) ?? (hostFor(wb) ? NO_LIVE : liveData(wb, sheet))
    const look: ShapeContext = { theme: wb.theme.colors, font: wb.theme.minor, linked: (ref) => live.texts[ref], styles: wb.props.slicerStyles }
    for (const p of placed) {
      const b = boundsOf(p.place)
      if (b.x > x0 + ca.size || b.y > y0 + ra.size || b.x + b.w < x0 || b.y + b.h < y0) continue
      const at = { ...p.place, x: p.place.x - x0, y: p.place.y - y0 }
      if (p.ref.kind === 'chart') {
        if (at.w >= 4 && at.h >= 4) parts.push(`<div class="pp-chart" style="${placeCss({ ...at, rot: 0 })}">${chartPicture(ctx, p.ref.obj, at.w, at.h)}</div>`)
      } else {
        const inner = p.ref.kind === 'image' ? pictureHtml(ctx, p.ref.obj, p.place) : objectHtml(p.ref.obj, p.place, look, live)
        if (inner) parts.push(`<div class="pp-object" style="${placeCss(at)}">${inner}</div>`)
      }
    }
  }
  // 6. notes, as displayed
  if (print.comments === 'asDisplayed' && sheet.comments.size) {
    const { axes } = placedOn(wb, sheet, ctx.version), x0 = axes.cols.offset(cols[0]), y0 = axes.rows.offset(rows[0])
    for (const { row, col, comment: c } of commentsOf(sheet, 'note')) {
      if (!c.visible && !ctx.allNotes) continue
      const b = noteRect(c, row, col, axes), left = b.x - x0, top = b.y - y0, cx = axes.cols.offset(col) + axes.cols.size(col) - x0, cy = axes.rows.offset(row) - y0
      if (Math.min(left, cx) > ca.size || Math.min(top, cy) > ra.size || Math.max(left + b.w, cx) < 0 || Math.max(top + b.h, cy) < 0) continue
      const words = segments(c.text, c.rich?.runs ?? [])
      parts.push(`<svg class="pp-note-line" style="left:0;top:0;width:${px(ca.size)};height:${px(ra.size)}"><line x1="${cx}" y1="${cy}" x2="${cx < left + b.w / 2 ? left : left + b.w}" y2="${cy < top + b.h / 2 ? top : top + b.h}" stroke="#000"/></svg><div class="pp-note" style="left:${px(left)};top:${px(top)};width:${px(b.w)};height:${px(b.h)};background:${esc(print.blackAndWhite ? '#ffffff' : c.fill ?? NOTE_FILL)}">${words.map((s) => `<span style="${s.font ? fontCss({ ...NOTE_FONT, ...s.font }, wb) : ''}${s.font?.color ? `color:${esc(s.font.color)}` : ''}">${esc(s.text)}</span>`).join('')}</div>`)
    }
  }
  return { html: `<div class="pp-block" style="left:${px(x)};top:${px(y)};width:${px(ca.size)};height:${px(ra.size)}">${parts.join('')}</div>`, w: ca.size, h: ra.size }
}

const touches = (a: ChartDef['anchor'], rows: readonly [number, number], cols: readonly [number, number]) => a.to.row >= rows[0] && a.from.row <= rows[1] && a.to.col >= cols[0] && a.from.col <= cols[1]

/** Data of charts by chart id, read beforehand where the cells live on the DocumentHost. */
export type ChartDataMap = ReadonlyMap<string, ChartData>
/** The same picture as on screen, in its light colours. */
function chartPicture(ctx: Pick<BlockCtx, 'wb' | 'sheet' | 'charts'>, chart: ChartDef, w: number, h: number): string {
  const data = ctx.charts?.get(chart.id) ?? (hostFor(ctx.wb) ? null : resolveChartData(ctx.wb, ctx.sheet.id, chart))
  return data ? chartSvg(buildScene(chart, data, w, h)) : ''
}
/** Charts a page shows. */
export function pageCharts(jp: JobPage): ChartDef[] {
  if (jp.chart) return [jp.chart]
  if (jp.notes) return []
  const { titleRows, titleCols, rows, cols } = jp.page
  return jp.sheet.props.charts.filter((c) => !c.hidden && !c.noPrint && (!!c.anchor.ext || [rows, titleRows].some((r) => r && [cols, titleCols].some((k) => k && touches(c.anchor, r, k)))))
}

function bordersOf(st: CellStyle, x: number, y: number, w: number, h: number): string {
  const b = st.border
  if (!b) return ''
  let out = ''
  if (b.top) out += `<div class="pp-b" style="left:${px(x)};top:${px(y - Math.floor(edgeWidth(b.top) / 2))};width:${px(w + 1)};border-top:${edgeCss(b.top)}"></div>`
  if (b.bottom) out += `<div class="pp-b" style="left:${px(x)};top:${px(y + h - Math.ceil(edgeWidth(b.bottom) / 2))};width:${px(w + 1)};border-top:${edgeCss(b.bottom)}"></div>`
  if (b.left) out += `<div class="pp-b" style="left:${px(x - Math.floor(edgeWidth(b.left) / 2))};top:${px(y)};height:${px(h + 1)};border-left:${edgeCss(b.left)}"></div>`
  if (b.right) out += `<div class="pp-b" style="left:${px(x + w - Math.ceil(edgeWidth(b.right) / 2))};top:${px(y)};height:${px(h + 1)};border-left:${edgeCss(b.right)}"></div>`
  if (b.diagonal) {
    const e = b.diagonal, sw = edgeWidth(e) === 3 && e.style === 'double' ? 1 : edgeWidth(e), dash = /ash/.test(e.style) ? ' stroke-dasharray="5 3"' : /dot|hair/.test(e.style) ? ' stroke-dasharray="1 1"' : ''
    const line = (y1: number, y2: number) => (e.style === 'double' ? [-1.5, 1.5] : [0]).map((d) => `<line x1="0" y1="${y1 + d}" x2="${w}" y2="${y2 + d}"/>`).join('')
    out += `<div class="pp-fill" style="left:${px(x)};top:${px(y)};width:${px(w)};height:${px(h)}"><svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" stroke="${esc(e.color ?? '#000000')}" stroke-width="${sw}"${dash}>${b.diagonalDown ? line(0, h) : ''}${b.diagonalUp || !b.diagonalDown ? line(h, 0) : ''}</svg></div>`
  }
  return out
}

/** A picture in a cell, placed as on screen (grid/cellPictures.ts). */
function pictureBoxHtml(pic: CellPicture, data: string, x: number, y: number, w: number, h: number, al: NonNullable<CellStyle['alignment']>, alt: string): string {
  const { sizing, width, height } = pic, side = (v: number | undefined) => (v ? px(v) : 'auto')
  const size = sizing < 2 ? `width:100%;height:100%;object-fit:${sizing ? 'fill' : 'contain'};` : sizing === 3 ? `width:${side(width)};height:${side(height)};` : ''
  const across = al.horizontal === 'left' || al.horizontal === 'right' ? al.horizontal : 'center', down = al.vertical === 'top' ? 'top' : !al.vertical || al.vertical === 'bottom' ? 'bottom' : 'center'
  const flex = (v: string) => (v === 'left' || v === 'top' ? 'flex-start' : v === 'center' ? v : 'flex-end')
  return `<div class="pp-cell" style="left:${px(x)};top:${px(y)};width:${px(w - 1)};height:${px(h - 1)};overflow:hidden;justify-content:${flex(across)};align-items:${flex(down)}"><img src="${esc(data)}" alt="${esc(alt)}" style="flex:none;max-width:none;object-position:${across} ${down};${size}"></div>`
}

function textBox(ctx: BlockCtx, cell: Cell, st: CellStyle, x0: number, y0: number, w: number, h: number, left: number, right: number, merged: boolean): string {
  const fv = formatted(cell, st.numberFormat)
  const al = st.alignment ?? {}
  const horiz = al.horizontal && al.horizontal !== 'general' ? al.horizontal : fv.align
  const ta = horiz === 'centerContinuous' || horiz === 'distributed' ? 'center' : horiz === 'fill' ? 'left' : horiz
  const va = al.vertical === 'top' ? 'flex-start' : al.vertical === 'middle' || al.vertical === 'justify' || al.vertical === 'distributed' ? 'center' : 'flex-end'
  const color = ctx.print.blackAndWhite ? '#000000' : fv.color ?? st.font?.color ?? autoInk(st, ctx.wb, { text: '#000000' })
  const indent = (al.indent ?? 0) * 9
  const pad = `padding:0 ${px(2 + (ta === 'right' ? indent : 0))} 1px ${px(2 + (ta === 'left' ? indent : 0))};`
  const pic = pictureOf(cell.value), data = pic && ctx.wb.online.pictures.get(pic.src)
  if (data) return pictureBoxHtml(pic, data, x0, y0, w, h, al, fv.text)
  let text = fv.text
  if (cell.value === true || cell.value === false) text = text.toUpperCase()
  if (showsCheckbox(st, cell.value)) return `<div class="pp-cell" style="left:${px(x0)};top:${px(y0)};width:${px(w)};height:${px(h)};justify-content:${ta === 'left' ? 'flex-start' : ta === 'right' ? 'flex-end' : 'center'};align-items:${va};${pad}${fontCss(st.font ?? {}, ctx.wb, 1)}">${checkboxSvg(cell.value, esc(color))}</div>`
  const wrap = !!al.wrapText
  const runs = text === cell.value ? runsOf(st, text, cell.formula) : undefined
  // Shrink to fit: as on screen, measured there.
  let scale = 1
  if (al.shrinkToFit && !wrap) {
    const parts = runs ? segments(text, runs) : [{ text, font: undefined }]
    const need = parts.reduce<number | null>((n, s) => { const k = n === null ? null : widthOf(canvasFont(s.font ?? st.font ?? {}, ctx.wb, 1).font, s.text); return k === null ? null : n! + k }, 0)
    if (need && need > w - 6 - indent) scale = Math.max(0.3, (w - 6 - indent) / need)
  }
  // A number too long for its column is shortened or hidden as on screen, never cut off: half a number is another one.
  if (typeof cell.value === 'number' && !runs && !fv.fill && !wrap && !merged && !al.textRotation && !al.shrinkToFit) {
    const { font } = canvasFont(st.font ?? {}, ctx.wb, 1)
    if (widthOf(font, text) !== null) text = fitNumber(mctx!, font, cell.value, text, w - indent - NUMBER_ROOM, !st.numberFormat || st.numberFormat === 'General')
  }
  // Lines as high as the rows allow for.
  const size = (st.font?.size ?? ctx.wb.props.defaultFont.size) * 4 / 3
  let inner: string
  if (runs) {
    const ink = ctx.print.blackAndWhite ? '#000000' : autoInk(st, ctx.wb, { text: '#000000' })
    inner = `<span class="pp-t">${segments(text, runs).map((s) => s.font
      ? `<span style="${fontCss(s.font, ctx.wb, scale)}${s.font.bold ? '' : 'font-weight:normal;'}${s.font.italic ? '' : 'font-style:normal;'}color:${esc(ctx.print.blackAndWhite ? ink : s.font.color ?? ink)};${s.font.vertAlign ? `vertical-align:${s.font.vertAlign === 'superscript' ? 'super' : 'sub'};` : ''}">${esc(s.text)}</span>`
      : `<span style="${deco(st.font)}">${esc(s.text)}</span>`).join('')}</span>`
  } else if (fv.fill && !wrap) {
    inner = `<span class="pp-fillrow"><span>${esc(text.slice(0, fv.fill.index))}</span><span>${esc(text.slice(fv.fill.index))}</span></span>`
  } else inner = `<span class="pp-t"${st.font?.vertAlign ? ` style="position:relative;top:${st.font.vertAlign === 'superscript' ? '-0.4em' : '0.2em'}"` : ''}>${esc(text)}</span>`
  const rot = al.textRotation
  const rotate = rot && rot !== 0 ? rot === 255 ? 'writing-mode:vertical-rl;text-orientation:upright;' : '' : ''
  const transform = rot && rot !== 255 ? `transform:rotate(${rot <= 90 ? -rot : rot - 90}deg);` : ''
  return `<div class="pp-cell${wrap ? ' wrap' : ''}" style="left:${px(merged ? x0 : left)};top:${px(y0)};width:${px(merged ? w : right - left)};height:${px(h)};justify-content:${ta === 'left' ? 'flex-start' : ta === 'right' ? 'flex-end' : ta === 'justify' ? 'stretch' : 'center'};align-items:${va};text-align:${ta === 'justify' ? 'justify' : ta};${pad}color:${esc(color)};${wrap ? `padding-bottom:0;line-height:${Math.round((textLine(size) / size) * 1e4) / 1e4};` : ''}${runs ? fontCss({ ...st.font, underline: undefined, strike: undefined }, ctx.wb, scale) : fontCss(st.font ?? {}, ctx.wb, scale)}${rotate}${transform}">${inner}</div>`
}

function headingsBlock(kind: 'cols' | 'rows', sheet: Sheet, segs: [number, number][], x: number, y: number, size: number): string {
  const out: string[] = []
  let t = 0
  for (const [a, b] of segs) for (let i = a; i <= b; i++) {
    const s = kind === 'cols' ? sheet.colWidth(i) : sheet.rowHeight(i)
    if (!s) continue
    const label = kind === 'cols' ? colToLetters(i) : String(i + 1)
    out.push(kind === 'cols'
      ? `<div class="pp-head" style="left:${px(t)};top:0;width:${px(s)};height:${px(size)}">${label}</div>`
      : `<div class="pp-head" style="left:0;top:${px(t)};width:${px(size)};height:${px(s)}">${label}</div>`)
    t += s
  }
  return `<div class="pp-block" style="left:${px(x)};top:${px(y)};width:${px(kind === 'cols' ? t : size)};height:${px(kind === 'cols' ? size : t)}">${out.join('')}</div>`
}

function runsHtml(runs: HfRun[], k = 1): string {
  return runs.map((r) => {
    const css = `${r.font ? `font-family:${cssFamily(r.font, "'")};` : ''}${r.size ? `font-size:${r.size * k}pt;` : ''}${r.bold ? 'font-weight:bold;' : r.bold === false ? 'font-weight:normal;' : ''}${r.italic ? 'font-style:italic;' : ''}${r.underline ? 'text-decoration:underline;' : ''}${r.strike ? 'text-decoration:line-through;' : ''}${r.color ? `color:${esc(r.color)};` : ''}${r.vertAlign ? `vertical-align:${r.vertAlign === 'superscript' ? 'super' : 'sub'};font-size:smaller;` : ''}`
    return css ? `<span style="${css}">${esc(r.text)}</span>` : esc(r.text)
  }).join('')
}

/** `k` scales the text (Scale with document). */
function hfHtml(s: HfSections, cls: string, style: string, k = 1): string {
  if (!s.left.length && !s.center.length && !s.right.length) return ''
  return `<div class="pp-hf ${cls}" style="${style}${k !== 1 ? `font-size:${11 * k}pt;` : ''}"><div class="l">${runsHtml(s.left, k)}</div><div class="c">${runsHtml(s.center, k)}</div><div class="r">${runsHtml(s.right, k)}</div></div>`
}

export interface RenderContext {
  wb: Workbook
  fileName: string
  filePath: string | null
  total: number
  now?: Date
  /** Notes > Show All Notes is on. */
  allNotes?: boolean
  charts?: ChartDataMap
  live?: ReadonlyMap<string, LiveData>
  cells?: ReadonlyMap<string, CellsPicture>
  /** Document version (bumps on every edit/recalc); conditional-format results are cached per version. */
  version?: number
}

const cfCache = new WeakMap<Sheet, { rules: unknown; version: number; cf: CfEvaluator }>()
function cfFor(wb: Workbook, sheet: Sheet, version: number | undefined): CfEvaluator | null {
  if (!sheet.props.conditionalFormats.length) return null
  const hit = cfCache.get(sheet)
  // Results depend on cell values (top 10, averages, …): reuse only within one document version.
  if (version !== undefined && hit && hit.rules === sheet.props.conditionalFormats && hit.version === version) return hit.cf
  // DocumentHost: conditional formats are evaluated there, against the whole sheet (per tile).
  const host = hostFor(wb)
  const cf = host ? tileCfEvaluator(host, sheet) : new CfEvaluator(wb, sheet)
  if (version !== undefined) cfCache.set(sheet, { rules: sheet.props.conditionalFormats, version, cf })
  return cf
}

/** The cell blocks a printed page reads (body plus repeated title rows / columns). */
export function pageRanges(jp: JobPage): RangeAddress[] {
  const { page } = jp
  if (jp.chart || jp.notes) return []
  const colSegs: [number, number][] = [...(page.titleCols ? [page.titleCols] : []), page.cols]
  const rowSegs: [number, number][] = [...(page.titleRows ? [page.titleRows] : []), page.rows]
  const out: RangeAddress[] = []
  for (const rs of rowSegs) for (const cs of colSegs) out.push({ start: { row: rs[0], col: cs[0] }, end: { row: rs[1], col: cs[1] } })
  return out
}

/** Header/footer left/right inset when "Align with page margins" is off (Excel's default margin). */
const HF_FIXED_INSET = 0.7

/** HTML for one printed page (a fixed-size .pp-page box). */
export function renderPage(jp: JobPage, rc: RenderContext): string {
  const { sheet, layout, page } = jp
  const print = printOf(sheet)
  const wb = rc.wb
  const m = layout.margins, P = 96
  const ctx: BlockCtx = { wb, sheet, print, allNotes: rc.allNotes, cf: cfFor(wb, sheet, rc.version), version: rc.version, charts: rc.charts, live: rc.live, cells: rc.cells }
  const s = jp.notes ? 1 : layout.scale, headings = print.headings && !jp.chart && !jp.notes
  const headW = headings ? layout.heading.width : 0, headH = headings ? layout.heading.height : 0
  const colSegs: [number, number][] = [...(page.titleCols ? [page.titleCols] : []), page.cols]
  const rowSegs: [number, number][] = [...(page.titleRows ? [page.titleRows] : []), page.rows]
  const blocks: string[] = []
  let bodyW = 0, bodyH = 0
  let y = headH
  if (jp.notes) blocks.push(`<div class="pp-notes" style="width:${px(layout.content.width)};font:${NOTE_TEXT};line-height:${NOTE_LINE}px">${jp.notes.map((l) => `<div>${l.label ? `<b>${esc(l.label)}</b>${esc(l.text.slice(l.label.length))}` : esc(l.text) || '&nbsp;'}</div>`).join('')}</div>`)
  else if (jp.chart) blocks.push(`<div class="pp-chart" style="left:0;top:0">${chartPicture(ctx, jp.chart, layout.content.width, layout.content.height)}</div>`)
  else for (const rs of rowSegs) {
    let x = headW, h = 0
    for (const cs of colSegs) {
      const b = renderBlock(ctx, rs, cs, x, y)
      blocks.push(b.html)
      x += b.w; h = b.h
    }
    bodyW = x; y += h
  }
  bodyH = y
  if (headings) {
    blocks.push(headingsBlock('cols', sheet, colSegs, headW, 0, headH))
    blocks.push(headingsBlock('rows', sheet, rowSegs, 0, headH, headW))
    blocks.push(`<div class="pp-head" style="left:0;top:0;width:${px(headW)};height:${px(headH)}"></div>`)
  }
  const cw = layout.content.width, ch = layout.content.height
  if (jp.chart || jp.notes) { bodyW = cw; bodyH = ch }
  const ox = print.centerHorizontally ? Math.max(0, (cw - bodyW * s) / 2) : 0
  const oy = print.centerVertically ? Math.max(0, (ch - bodyH * s) / 2) : 0
  const pick = (base?: string, first?: string, even?: string) => (print.differentFirst && jp.firstOfSheet ? first : print.differentOddEven && jp.number % 2 === 0 ? even : base)
  const hctx = { page: jp.number, pages: rc.total, sheet: sheet.name, file: rc.fileName, path: rc.filePath, now: rc.now }
  const header = formatHeaderFooter(pick(print.header, print.firstHeader, print.evenHeader), hctx)
  const footer = formatHeaderFooter(pick(print.footer, print.firstFooter, print.evenFooter), hctx)
  // Align with page margins (default): headers line up with the sheet's left/right margins.
  const align = print.hfAlignWithMargins !== false
  const sideStyle = `left:${px((align ? m.left : HF_FIXED_INSET) * P)};right:${px((align ? m.right : HF_FIXED_INSET) * P)};`
  // Scale with document (default): header text scales with the print scale.
  const k = print.hfScaleWithDoc !== false ? layout.scale : 1
  const paper = paperOf(print)
  return `<div class="pp-page${print.blackAndWhite ? ' bw' : ''}" data-paper="${paper.code}-${print.orientation ?? 'portrait'}" style="width:${px(layout.paper.width)};height:${px(layout.paper.height)}">`
    + hfHtml(header, 'pp-header', `${sideStyle}top:${px(m.header * P)};`, k)
    + `<div class="pp-content" style="left:${px(m.left * P)};top:${px(m.top * P)};width:${px(cw)};height:${px(ch)}"><div class="pp-sheet" style="left:${px(ox)};top:${px(oy)};width:${px(bodyW)};height:${px(bodyH)};transform:scale(${s})">${blocks.join('')}</div></div>`
    + hfHtml(footer, 'pp-footer', `${sideStyle}bottom:${px(m.footer * P)};`, k)
    + '</div>'
}

/** Distinct page sizes in a job, for named CSS @page rules. */
export function pageSizes(pages: JobPage[]): { key: string; width: number; height: number }[] {
  const out = new Map<string, { key: string; width: number; height: number }>()
  for (const p of pages) {
    const print = printOf(p.sheet)
    const key = `${paperOf(print).code}-${print.orientation ?? 'portrait'}`
    if (!out.has(key)) out.set(key, { key, width: p.layout.paper.width / 96, height: p.layout.paper.height / 96 })
  }
  return [...out.values()]
}


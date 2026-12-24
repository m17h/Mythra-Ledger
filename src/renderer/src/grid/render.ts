/**
 * Canvas renderer for the cell grid (base layer: cells, gridlines, headers).
 * The selection / marching ants / reference boxes are drawn by overlay.ts.
 */
import { cellKey, MAX_COLS, MAX_ROWS, rangesIntersect, type CellAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import { showLinks } from '@core/links'
import { localFormula } from '@core/locale/formulaText'
import { onRegionChange, region } from '@core/locale/region'
import { pictureOf, type BorderEdge, type Cell, type CellStyle, type CellValue, type FontStyle } from '@core/model/types'
import { drawCellPicture } from './cellPictures'
import { isFormulaHidden } from '@core/model/protection'
import { lineAt } from '@core/model/rowHeight'
import type { Workbook } from '@core/model/workbook'
import { formatCellValue, type FormattedValue } from '@core/format'
import { mergeStyle } from '@core/model/styles'
import type { Selection } from '../state/doc'
import type { CfEvaluator, CfResult } from './cf'
import { drawSparklines } from './sparklines'
import { overTable, tableLook, type TableLook } from './tableLook'
import { drawFold, foldAt, foldRect, foldWidth, hasPivotMarks, pivotButtonAt } from './pivotMarks'
import { drawPaint, isDark, mainColor, paintOf, type Paint } from './fills'
import { boxIn, drawCheckbox } from './checkbox'
import type { BreakLines } from '../print/pageBreaks'
import { drawPapers, drawUnused, titlePanes } from './pageLayout'
import { drawPreview, type PagePreview } from './pagePreview'
import { showsCheckbox } from '@core/commands/checkboxes'
import { layoutRuns, type RichBlock } from './richLayout'
import { runsOf, type Runs } from '@core/model/richText'
import { cssFamily, fontNameOf, tintColor } from '@core/model/theme'
import type { DeepReadonly } from '@core/model/styles'
import { cellRect, colX, filterButtonRect, frozenSize, pageParts, panes, rowY, paneRangeRect, visibleRangeBounds, rangeRect, type Pane, type Rect, type Viewport } from './layout'

export interface Theme {
  bg: string
  gridline: string
  text: string
  link: string
  headerBg: string
  headerText: string
  headerBorder: string
  headerSelBg: string
  headerSelText: string
  headerFullBg: string
  headerFullText: string
  accent: string
  frozenLine: string
  comment: string
  /** Mark of a comment people reply to; notes have the corner above. */
  thread: string
  claude: string
}

export const LIGHT_THEME: Theme = {
  bg: '#ffffff',
  gridline: '#d4d7db',
  text: '#000000',
  link: '#0563c1',
  headerBg: '#f6f7f8',
  headerText: '#3c4043',
  headerBorder: '#d5d7da',
  headerSelBg: '#e2e6ea',
  headerSelText: '#137333',
  headerFullBg: '#c7d6cd',
  headerFullText: '#0b5228',
  accent: '#1e7145',
  frozenLine: '#b5b8bc',
  comment: '#d93025',
  thread: '#7f50b8',
  claude: '#d97757'
}

export interface FilterButtons {
  row: number
  first: number
  last: number
  filtered: Set<number>
  /** Sorted columns (true = descending): the button shows an arrow. */
  sorted?: Map<number, boolean>
}

export interface RenderParams {
  wb: Workbook
  sheet: Sheet
  vp: Viewport
  theme: Theme
  selection: Selection
  showFormulas: boolean
  /** App preference (File › Options); the sheet's own View › Gridlines switch must also be on. */
  showGridlines?: boolean
  /** Interactive grid paints headers with selection chrome; print/test callers retain them. */
  headers?: boolean
  editingCell: CellAddress | null
  cf: CfEvaluator
  now: number
  /** One entry per filter on the sheet (its own and each table's). */
  filterButtons: FilterButtons | FilterButtons[] | null
  /** Normal view after a page break was inserted: first row/column of each new printed page. */
  pageBreaks?: BreakLines | null
  /** View › Page Break Preview and Page Layout. */
  preview?: PagePreview | null
}

// ---------------------------------------------------------------------------
// caches
// ---------------------------------------------------------------------------

const measureCache = new Map<string, number>()
function measure(ctx: Pick<CanvasRenderingContext2D, 'font'> & { measureText(text: string): { width: number } }, font: string, text: string): number {
  const key = font + '\u0001' + text
  let w = measureCache.get(key)
  if (w === undefined) {
    if (measureCache.size > 30000) measureCache.clear()
    ctx.font = font
    w = ctx.measureText(text).width
    measureCache.set(key, w)
  }
  return w
}

let fmtCache = new WeakMap<Cell, { v: CellValue; f: string | undefined; r: FormattedValue }>()
export const VIEWPORT_FORMAT_LIMIT = 4096
let viewportFormats = new WeakMap<Sheet, Map<number, { revision: number; value: CellValue; format: string | undefined; result: FormattedValue }>>()
/** Typed cells are snapshots, not stable object identities. Keep only a bounded viewport LRU. */
export function viewportFormatted(sheet: Sheet, row: number, col: number, cell: Cell, format: string | undefined): FormattedValue {
  let cache = viewportFormats.get(sheet)
  if (!cache) viewportFormats.set(sheet, (cache = new Map()))
  const key = cellKey(row, col), revision = sheet.blockRevision(row >>> 12)
  const hit = cache.get(key)
  cache.delete(key)
  if (hit && hit.revision === revision && hit.value === cell.value && hit.format === format) {
    cache.set(key, hit)
    return hit.result
  }
  const result = formatted(cell, format)
  cache.set(key, { revision, value: cell.value, format, result })
  if (cache.size > VIEWPORT_FORMAT_LIMIT) cache.delete(cache.keys().next().value!)
  return result
}
onRegionChange(() => { fmtCache = new WeakMap(); viewportFormats = new WeakMap() })
export function formatted(cell: Cell, fmt: string | undefined): FormattedValue {
  const hit = fmtCache.get(cell)
  if (hit && hit.v === cell.value && hit.f === fmt) return hit.r
  let r: FormattedValue
  try {
    r = formatCellValue(cell.value, fmt)
  } catch {
    r = { text: String(cell.value ?? ''), align: 'left' }
  }
  fmtCache.set(cell, { v: cell.value, f: fmt, r })
  return r
}

const FALLBACK_FONTS = '"Segoe UI", -apple-system, BlinkMacSystemFont, "Helvetica Neue", Arial, sans-serif'
export function fontFamily(name: string | undefined, def: string): string {
  const n = name || def
  return `${cssFamily(n)}, ${FALLBACK_FONTS}`
}

export function fontPx(pt: number, zoom: number): number {
  return (pt * 96) / 72 * zoom
}

export function cssFont(style: DeepReadonly<CellStyle>, wb: Workbook, zoom: number, scale = 1): { font: string; px: number } {
  return fontCss(style.font ?? NO_FONT, wb, zoom, scale)
}
const NO_FONT: FontStyle = Object.freeze({})
interface CssFont { zoom: number; scale: number; theme: object; def: object; css: { font: string; px: number } }
/** The last answer per font (fonts are never changed in place): most cells of a frame share a few. */
const cssFonts = new WeakMap<object, CssFont>()
export function fontCss(f: DeepReadonly<FontStyle>, wb: Workbook, zoom: number, scale = 1): { font: string; px: number } {
  const theme = wb.theme, def = wb.props.defaultFont, hit = cssFonts.get(f)
  if (hit && hit.zoom === zoom && hit.scale === scale && hit.theme === theme && hit.def === def) return hit.css
  const pt = f.size ?? def.size
  const px = fontPx(pt, zoom) * scale * (f.vertAlign ? 0.75 : 1)
  const css = { font: `${f.italic ? 'italic ' : ''}${f.bold ? 'bold ' : ''}${px.toFixed(2)}px ${fontFamily(fontNameOf(f, theme), def.name)}`, px }
  cssFonts.set(f, { zoom, scale, theme, def, css })
  return css
}

/** Colour of text without one: the default font's, else the sheet's ink, readable on the cell's own fill. */
export function autoInk(st: DeepReadonly<CellStyle>, wb: Workbook, theme: Pick<Theme, 'text'>, cfFill?: string): string {
  const own = wb.color(wb.props.defaultFont.color)
  if (!own && theme.text === '#000000') return theme.text
  if (own && own.toUpperCase() !== '#000000') return own
  const fill = cfFill ?? mainColor(st.fill)
  return fill && /^#[0-9a-f]{6}/i.test(fill) && theme.text.toUpperCase() !== '#000000' && !isDark(fill) ? '#000000' : theme.text
}

/**
 * A text colour as shown: the theme's two dark text colours stand for "text on the sheet", so on the
 * dark grid, without a fill behind them, they are drawn light. Every other colour is kept.
 */
export function shownInk(color: string, st: DeepReadonly<CellStyle>, wb: Workbook, theme: Pick<Theme, 'text'>, cfFill?: string): string {
  if (theme.text === '#000000' || theme.text.toUpperCase() === '#000000' || cfFill || mainColor(st.fill)) return color
  const { dk1, dk2 } = wb.theme.colors, c = color.toUpperCase()
  return c === dk2.toUpperCase() ? (isDark(dk2) ? tintColor(dk2, 0.6) : color) : c === dk1.toUpperCase() ? theme.text : color
}

const wrapCache = new Map<string, string[]>()
export function wrapLines(ctx: Pick<CanvasRenderingContext2D, 'font'> & { measureText(text: string): { width: number } }, font: string, text: string, maxW: number): string[] {
  const key = `${font}\u0001${Math.round(maxW)}\u0001${text}`
  const hit = wrapCache.get(key)
  if (hit) return hit
  const out: string[] = []
  for (const para of text.split('\n')) {
    const words = para.split(/(\s+)/)
    let line = ''
    for (const w of words) {
      const cand = line + w
      if (line && measure(ctx, font, cand.trimEnd()) > maxW) {
        out.push(line.trimEnd())
        line = w.trimStart()
        // break very long words
        while (line && measure(ctx, font, line) > maxW && line.length > 1) {
          let k = line.length - 1
          while (k > 1 && measure(ctx, font, line.slice(0, k)) > maxW) k--
          out.push(line.slice(0, k))
          line = line.slice(k)
        }
      } else line = cand
    }
    out.push(line.trimEnd())
  }
  if (wrapCache.size > 5000) wrapCache.clear()
  wrapCache.set(key, out)
  return out
}

/** Fonts arrived: texts are measured again. */
export function forgetTextWidths(): void {
  measureCache.clear()
  wrapCache.clear()
}

// ---------------------------------------------------------------------------
// helpers
// ---------------------------------------------------------------------------

export function effectiveStyle(wb: Workbook, sheet: Sheet, row: number, col: number, cf: CfResult | null, look: TableLook | null = null): CellStyle {
  const own = wb.shownStyle(sheet.styleIdAt(row, col)) as CellStyle
  const base = look ? overTable(look(row, col), own) : own
  return cf?.style ? mergeStyle(base, cf.style) : base
}

function isEmptyCell(cell: Cell | undefined): boolean {
  return !cell || ((cell.value === null || cell.value === '') && cell.formula === undefined)
}

function lineWidthFor(style: BorderEdge['style'], zoom: number): number {
  const z = Math.max(1, zoom)
  switch (style) {
    case 'medium': case 'mediumDashed': case 'mediumDashDot': case 'mediumDashDotDot': case 'slantDashDot': return Math.round(2 * z)
    case 'thick': return Math.round(3 * z)
    default: return 1
  }
}

function dashFor(style: BorderEdge['style']): number[] {
  switch (style) {
    case 'dashed': case 'mediumDashed': return [4, 2]
    case 'dotted': return [1, 1]
    case 'hair': return [1, 1]
    case 'dashDot': case 'mediumDashDot': case 'slantDashDot': return [6, 2, 2, 2]
    case 'dashDotDot': case 'mediumDashDotDot': return [6, 2, 2, 2, 2, 2]
    default: return []
  }
}

/** Draw a diagonal border from corner to corner. */
function strokeDiagonal(ctx: CanvasRenderingContext2D, e: BorderEdge, x1: number, y1: number, x2: number, y2: number, zoom: number): void {
  ctx.strokeStyle = e.color ?? autoBorderColor
  ctx.lineWidth = e.style === 'double' ? 1 : lineWidthFor(e.style, zoom)
  ctx.setLineDash(dashFor(e.style))
  ctx.beginPath()
  for (const d of e.style === 'double' ? [-1.5, 1.5] : [0]) { ctx.moveTo(x1, y1 + d); ctx.lineTo(x2, y2 + d) }
  ctx.stroke()
  ctx.setLineDash([])
}
export function drawDiagonals(ctx: CanvasRenderingContext2D, b: DeepReadonly<NonNullable<CellStyle['border']>>, x: number, y: number, w: number, h: number, zoom: number): void {
  if (!b.diagonal) return
  ctx.save()
  ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip()
  if (b.diagonalDown) strokeDiagonal(ctx, b.diagonal, x, y, x + w, y + h, zoom)
  if (b.diagonalUp || !b.diagonalDown) strokeDiagonal(ctx, b.diagonal, x, y + h, x + w, y, zoom)
  ctx.restore()
}

/** Draw one border edge along a pixel line. Horizontal when y1 === y2. */
function strokeEdge(ctx: CanvasRenderingContext2D, e: BorderEdge, x1: number, y1: number, x2: number, y2: number, zoom: number): void {
  // "Automatic" borders follow the theme's text colour (light in dark mode, like Excel).
  ctx.strokeStyle = e.color ?? autoBorderColor
  const lw = lineWidthFor(e.style, zoom)
  ctx.lineWidth = lw
  ctx.setLineDash(dashFor(e.style))
  const horizontal = y1 === y2
  const off = lw % 2 === 1 ? 0.5 : 0
  ctx.beginPath()
  if (e.style === 'double') {
    ctx.lineWidth = 1
    if (horizontal) {
      ctx.moveTo(x1, y1 - 1 + 0.5); ctx.lineTo(x2, y1 - 1 + 0.5)
      ctx.moveTo(x1, y1 + 1 + 0.5); ctx.lineTo(x2, y1 + 1 + 0.5)
    } else {
      ctx.moveTo(x1 - 1 + 0.5, y1); ctx.lineTo(x1 - 1 + 0.5, y2)
      ctx.moveTo(x1 + 1 + 0.5, y1); ctx.lineTo(x1 + 1 + 0.5, y2)
    }
  } else if (horizontal) {
    ctx.moveTo(x1, y1 + off); ctx.lineTo(x2, y2 + off)
  } else {
    ctx.moveTo(x1 + off, y1); ctx.lineTo(x2 + off, y2)
  }
  ctx.stroke()
  ctx.setLineDash([])
}

// ---------------------------------------------------------------------------
// icons for icon-set CF
// ---------------------------------------------------------------------------

const RED = '#d6452f', YELLOW = '#e9b210', GREEN = '#3a9b46', BLACK = '#444'

export function drawIcon(ctx: CanvasRenderingContext2D, set: string, index: number, count: number, x: number, y: number, s: number): void {
  const cx = x + s / 2, cy = y + s / 2, r = s / 2 - 1
  const pal3 = [RED, YELLOW, GREEN]
  const color = count === 3 ? pal3[index] : count === 4 ? [RED, YELLOW, YELLOW, GREEN][index] : [RED, '#e66c2c', YELLOW, '#8bbf3f', GREEN][index]
  ctx.save()
  if (/Arrows/.test(set)) {
    const gray = /Gray/.test(set)
    ctx.fillStyle = gray ? '#7f7f7f' : color
    // angle: lowest = down (90deg), highest = up (-90deg)
    const t = count === 1 ? 0.5 : index / (count - 1)
    const ang = Math.PI / 2 - t * Math.PI
    ctx.translate(cx, cy)
    ctx.rotate(ang)
    ctx.beginPath()
    ctx.moveTo(r, 0)
    ctx.lineTo(0, -r)
    ctx.lineTo(0, -r * 0.4)
    ctx.lineTo(-r, -r * 0.4)
    ctx.lineTo(-r, r * 0.4)
    ctx.lineTo(0, r * 0.4)
    ctx.lineTo(0, r)
    ctx.closePath()
    ctx.fill()
  } else if (/Symbols/.test(set)) {
    ctx.fillStyle = color
    ctx.beginPath(); ctx.arc(cx, cy, r, 0, Math.PI * 2); ctx.fill()
    ctx.strokeStyle = '#fff'; ctx.lineWidth = Math.max(1.5, s / 8)
    ctx.beginPath()
    if (index === 0) { ctx.moveTo(cx - r / 2, cy - r / 2); ctx.lineTo(cx + r / 2, cy + r / 2); ctx.moveTo(cx + r / 2, cy - r / 2); ctx.lineTo(cx - r / 2, cy + r / 2) }
    else if (index === count - 1) { ctx.moveTo(cx - r / 2, cy); ctx.lineTo(cx - r / 8, cy + r / 2); ctx.lineTo(cx + r / 2, cy - r / 2) }
    else { ctx.moveTo(cx, cy - r / 2); ctx.lineTo(cx, cy + r / 8); ctx.moveTo(cx, cy + r / 3); ctx.lineTo(cx, cy + r / 2) }
    ctx.stroke()
  } else if (/Flags/.test(set)) {
    ctx.fillStyle = color
    ctx.fillRect(x + s * 0.2, y + 1, 1.5, s - 2)
    ctx.beginPath(); ctx.moveTo(x + s * 0.25, y + 1); ctx.lineTo(x + s * 0.9, y + s * 0.3); ctx.lineTo(x + s * 0.25, y + s * 0.6); ctx.fill()
  } else if (/Rating|Quarters|Stars/.test(set)) {
    const frac = count === 1 ? 1 : index / (count - 1)
    ctx.strokeStyle = '#4472c4'; ctx.fillStyle = '#4472c4'; ctx.lineWidth = 1
    ctx.beginPath(); ctx.arc(cx, cy, r, 0, Math.PI * 2); ctx.stroke()
    if (frac > 0) { ctx.beginPath(); ctx.moveTo(cx, cy); ctx.arc(cx, cy, r, -Math.PI / 2, -Math.PI / 2 + frac * Math.PI * 2); ctx.closePath(); ctx.fill() }
  } else if (/Triangles/.test(set)) {
    ctx.fillStyle = color
    ctx.beginPath()
    if (index === count - 1) { ctx.moveTo(cx, y + 2); ctx.lineTo(x + s - 2, y + s - 3); ctx.lineTo(x + 2, y + s - 3) }
    else if (index === 0) { ctx.moveTo(cx, y + s - 2); ctx.lineTo(x + s - 2, y + 3); ctx.lineTo(x + 2, y + 3) }
    else { ctx.rect(x + 3, cy - 2, s - 6, 4) }
    ctx.fill()
  } else {
    // traffic lights / signs / default: circles
    ctx.fillStyle = set === '4RedToBlack' ? [BLACK, '#8a8a8a', '#e79a9a', RED][index] : count === 4 && /Traffic/.test(set) ? [BLACK, RED, YELLOW, GREEN][index] : color
    ctx.beginPath(); ctx.arc(cx, cy, r, 0, Math.PI * 2); ctx.fill()
  }
  ctx.restore()
}

// ---------------------------------------------------------------------------
// main draw
// ---------------------------------------------------------------------------

interface MergeInfo {
  range: RangeAddress
}

let autoBorderColor = '#000000'
export function drawGrid(ctx: CanvasRenderingContext2D, p: RenderParams): { animating: boolean } {
  const { vp, theme } = p
  autoBorderColor = theme.text
  const g = vp.geom
  ctx.fillStyle = theme.bg
  ctx.fillRect(0, 0, vp.width, vp.height)
  if (g.pages) drawPapers(ctx, vp, theme.bg, isDark(theme.bg))
  for (const pane of g.pages ? [...panes(vp), ...titlePanes(vp)] : panes(vp)) drawPane(ctx, pane.page ? { ...p, vp: pane.page.vp } : p, pane)
  // frozen pane separator lines
  const f = frozenSize(g)
  ctx.fillStyle = theme.frozenLine
  if (g.frozenRows > 0) ctx.fillRect(g.headerW, g.headerH + f.h - 1, vp.width - g.headerW, 1)
  if (g.frozenCols > 0) ctx.fillRect(g.headerW + f.w - 1, g.headerH, 1, vp.height - g.headerH)
  if (p.pageBreaks) drawPageBreaks(ctx, p)
  if (p.preview && g.pages) drawUnused(ctx, vp, p.preview.layout, !!p.sheet.props.print?.printArea, isDark(theme.bg))
  else if (p.preview) drawPreview(ctx, vp, p.preview, isDark(theme.bg))
  if (p.headers !== false && (g.headerH > 0 || g.headerW > 0)) drawHeaders(ctx, p)
  return { animating: false }
}

/** Dashed page-break lines (manual breaks a little darker and longer-dashed), like Excel. */
function drawPageBreaks(ctx: CanvasRenderingContext2D, p: RenderParams): void {
  const { vp } = p, g = vp.geom, b = p.pageBreaks!
  ctx.save()
  ctx.beginPath()
  ctx.rect(g.headerW, g.headerH, vp.width - g.headerW, vp.height - g.headerH)
  ctx.clip()
  ctx.lineWidth = 1
  const line = (horizontal: boolean, at: number, manual: boolean) => {
    ctx.strokeStyle = manual ? '#1f5fbf' : '#5b7fb8'
    ctx.setLineDash(manual ? [8, 3] : [4, 3])
    ctx.beginPath()
    const v = Math.round(at) - 0.5
    if (horizontal) { ctx.moveTo(g.headerW, v); ctx.lineTo(vp.width, v) } else { ctx.moveTo(v, g.headerH); ctx.lineTo(v, vp.height) }
    ctx.stroke()
  }
  for (const r of b.rows) line(true, rowY(vp, r), b.manualRows.has(r))
  for (const c of b.cols) line(false, colX(vp, c), b.manualCols.has(c))
  ctx.restore()
}

function drawPane(ctx: CanvasRenderingContext2D, p: RenderParams, pane: Pane): void {
  const { wb, sheet, vp, theme, cf } = p
  const g = vp.geom
  const zoom = g.zoom
  const clip = pane.clip
  const { first: r0, last: r1 } = pane.rows
  const { first: c0, last: c1 } = pane.cols
  if (r1 < r0 || c1 < c0) return
  ctx.save()
  ctx.beginPath()
  ctx.rect(clip.x, clip.y, clip.w, clip.h)
  ctx.clip()

  const window: RangeAddress = { start: { row: r0, col: c0 }, end: { row: r1, col: c1 } }
  const useCf = !cf.empty && cf.relevant(window)
  const look = tableLook(sheet, window, g.rows, wb.theme.colors, wb.props.tableStyles)
  const cfAt = (r: number, c: number) => (useCf ? cf.evaluate(r, c) : null)

  // merges in view
  const merges: MergeInfo[] = []
  const mergedCell = new Map<number, MergeInfo>()
  for (const m of sheet.props.merges) {
    if (!rangesIntersect(m, window)) continue
    const info = { range: m }
    merges.push(info)
    for (let r = g.rows.nextVisible(Math.max(r0, m.start.row)); r <= Math.min(r1, m.end.row); r = g.rows.nextVisible(r + 1)) for (let c = g.cols.nextVisible(Math.max(c0 - 24, m.start.col)); c <= Math.min(c1 + 24, m.end.col); c = g.cols.nextVisible(c + 1)) mergedCell.set(cellKey(r, c), info)
  }
  const inMerge = (r: number, c: number) => mergedCell.get(cellKey(r, c))

  // Visible rows/cols lists (skip hidden)
  const rows: number[] = []
  for (let r = g.rows.nextVisible(r0); r <= r1; r = g.rows.nextVisible(r + 1)) rows.push(r)
  const cols: number[] = []
  for (let c = g.cols.nextVisible(c0); c <= c1; c = g.cols.nextVisible(c + 1)) cols.push(c)
  const xs = new Map<number, number>()
  for (const c of cols) xs.set(c, colX(vp, c))
  const ys = new Map<number, number>()
  for (const r of rows) ys.set(r, rowY(vp, r))

  const cfCache = new Map<number, CfResult | null>()
  const cfFor = (r: number, c: number) => {
    if (!useCf) return null
    const k = cellKey(r, c)
    if (!cfCache.has(k)) cfCache.set(k, cfAt(r, c))
    return cfCache.get(k)!
  }

  const paint = (f: Paint, x: number, y: number, w: number, h: number) => drawPaint(ctx, f, x, y, w, h, theme.bg)

  // 1. fills
  for (const r of rows) {
    const y = ys.get(r)!
    const h = g.rows.size(r)
    for (const c of cols) {
      if (inMerge(r, c)) continue
      const res = cfFor(r, c)
      const st = effectiveStyle(wb, sheet, r, c, res, look)
      const fill = res?.fill ?? (st.fill ? paintOf(st.fill, theme.text) : null)
      if (fill) paint(fill, xs.get(c)!, y, g.cols.size(c), h)
    }
  }

  // 2. gridlines
  if (sheet.props.showGridlines && p.showGridlines !== false) {
    ctx.fillStyle = theme.gridline
    // Snap to device pixels: at 125%/150% display scaling a 1px line at a fractional position
    // is anti-aliased across two pixels and almost disappears.
    const dpr = (globalThis as { devicePixelRatio?: number }).devicePixelRatio || 1
    const lw = Math.max(1, Math.floor(dpr)) / dpr
    const snap = (v: number) => Math.round(v * dpr) / dpr
    const top = rows.length ? ys.get(rows[0])! : clip.y
    const bottom = rows.length ? ys.get(rows[rows.length - 1])! + g.rows.size(rows[rows.length - 1]) : clip.y + clip.h
    const left = cols.length ? xs.get(cols[0])! : clip.x
    const right = cols.length ? xs.get(cols[cols.length - 1])! + g.cols.size(cols[cols.length - 1]) : clip.x + clip.w
    for (const c of cols) ctx.fillRect(snap(xs.get(c)! + g.cols.size(c)) - lw, top, lw, bottom - top)
    for (const r of rows) ctx.fillRect(left, snap(ys.get(r)! + g.rows.size(r)) - lw, right - left, lw)
    // restore fills hidden by gridlines? Excel draws gridlines under fills: repaint filled cells' gridline pixels
    for (const r of rows) {
      const y = ys.get(r)!
      const h = g.rows.size(r)
      for (const c of cols) {
        if (inMerge(r, c)) continue
        const res = cfFor(r, c)
        const st = effectiveStyle(wb, sheet, r, c, res, look)
        const fill = res?.fill ?? (st.fill ? paintOf(st.fill, theme.text) : null)
        if (fill) paint(fill, xs.get(c)!, y, g.cols.size(c), h)
      }
    }
  }

  // 3. merged block backgrounds
  for (const m of merges) {
    const rr = mergeRect(vp, m.range, pane)
    const res = cfFor(m.range.start.row, m.range.start.col)
    const st = effectiveStyle(wb, sheet, m.range.start.row, m.range.start.col, res)
    paint(res?.fill ?? paintOf(st.fill, theme.text) ?? theme.bg, rr.x, rr.y, rr.w - 1, rr.h - 1)
  }

  // 3b. in-cell sparklines (behind text, like Excel)
  if (sheet.props.sparklines?.length) drawSparklines(ctx, wb, sheet, rows, cols, ys, xs, (r) => g.rows.size(r), (c) => g.cols.size(c), zoom, theme.text)

  // 5. text (with overflow scan margin)
  const OVF = 24
  const textCols: number[] = []
  for (let c = Math.max(0, c0 - OVF); c <= Math.min(MAX_COLS - 1, c1 + OVF); c++) {
    if (pane.frozenCols && c >= g.frozenCols) break
    if (!pane.frozenCols && c < g.frozenCols) continue
    if (g.cols.size(c) > 0) textCols.push(c)
  }
  for (const r of rows) {
    const y = ys.get(r)!
    const h = g.rows.size(r)
    for (let ci = 0; ci < textCols.length; ci++) {
      const c = textCols[ci]
      const cell = sheet.cells.peek(cellKey(r, c))
      if (!cell || isEmptyCell(cell)) continue
      if (inMerge(r, c)) continue
      const visible = c >= c0 && c <= c1
      if (!visible && sheet.props.merges.length && sheet.mergeAt(r, c)) continue
      if (p.editingCell && p.editingCell.row === r && p.editingCell.col === c) continue
      const res = visible ? cfFor(r, c) : null
      const st = effectiveStyle(wb, sheet, r, c, res, look)
      const x = colX(vp, c)
      const w = g.cols.size(c)
      drawCellText(ctx, p, r, c, cell, st, res, { x, y, w, h }, visible, textCols, ci, inMerge, false, look)
    }
  }
  for (const m of merges) {
    const a = m.range.start
    const cell = sheet.cells.peek(cellKey(a.row, a.col))
    if (!cell || isEmptyCell(cell)) continue
    if (p.editingCell && p.editingCell.row === a.row && p.editingCell.col === a.col) continue
    const res = cfFor(a.row, a.col)
    const st = effectiveStyle(wb, sheet, a.row, a.col, res)
    drawCellText(ctx, p, a.row, a.col, cell, st, res, mergeRect(vp, m.range, pane), true, [], 0, inMerge, true)
  }

  // 6. borders (one extra row/col each side so neighbours' edges show)
  const bRows = [...rows]
  if (r0 > 0) bRows.unshift(r0 - 1)
  if (r1 < MAX_ROWS - 1) bRows.push(r1 + 1)
  const bCols = [...cols]
  if (c0 > 0) bCols.unshift(c0 - 1)
  if (c1 < MAX_COLS - 1) bCols.push(c1 + 1)
  // The table styles' lines first, so that a cell's own borders stay on top.
  if (look) for (const r of bRows) {
    const h = g.rows.size(r)
    if (h <= 0) continue
    const y = rowY(vp, r)
    for (const c of bCols) {
      const b = look(r, c)?.border
      const w = g.cols.size(c)
      if (!b || w <= 0) continue
      const x = colX(vp, c)
      if (b.top) strokeEdge(ctx, b.top, x - 1, y - 1, x + w, y - 1, zoom)
      if (b.bottom) strokeEdge(ctx, b.bottom, x - 1, y + h - 1, x + w, y + h - 1, zoom)
      if (b.left) strokeEdge(ctx, b.left, x - 1, y - 1, x - 1, y + h, zoom)
      if (b.right) strokeEdge(ctx, b.right, x + w - 1, y - 1, x + w - 1, y + h, zoom)
    }
  }
  const normalBorder = wb.styles.get(0).border
  for (const r of bRows) {
    const h = g.rows.size(r)
    if (h <= 0) continue
    const y = rowY(vp, r)
    for (const c of bCols) {
      const sid = sheet.styleIdAt(r, c)
      if (!sid && !normalBorder) continue
      const b = wb.shownStyle(sid).border
      if (!b) continue
      const w = g.cols.size(c)
      if (w <= 0) continue
      const x = colX(vp, c)
      const m = inMerge(r, c)?.range
      if (b.top && (!m || r === m.start.row)) strokeEdge(ctx, b.top, x - 1, y - 1, x + w, y - 1, zoom)
      if (b.bottom && (!m || r === m.end.row)) strokeEdge(ctx, b.bottom, x - 1, y + h - 1, x + w, y + h - 1, zoom)
      if (b.left && (!m || c === m.start.col)) strokeEdge(ctx, b.left, x - 1, y - 1, x - 1, y + h, zoom)
      if (b.right && (!m || c === m.end.col)) strokeEdge(ctx, b.right, x + w - 1, y - 1, x + w - 1, y + h, zoom)
      if (b.diagonal && !m) drawDiagonals(ctx, b, x, y, w - 1, h - 1, zoom)
    }
  }
  // merged blocks: draw perimeter borders from anchor style when constituents have none
  for (const m of merges) {
    const st = wb.shownStyle(sheet.styleIdAt(m.range.start.row, m.range.start.col))
    const b = st.border
    if (!b) continue
    const rr = mergeRect(vp, m.range, pane)
    if (b.top) strokeEdge(ctx, b.top, rr.x - 1, rr.y - 1, rr.x + rr.w, rr.y - 1, zoom)
    if (b.left) strokeEdge(ctx, b.left, rr.x - 1, rr.y - 1, rr.x - 1, rr.y + rr.h, zoom)
    drawDiagonals(ctx, b, rr.x, rr.y, rr.w - 1, rr.h - 1, zoom)
  }

  // 7. indicators: comments, filter buttons
  if (sheet.comments.size) {
    for (const [key, note] of sheet.comments) {
      const r = Math.floor(key / MAX_COLS), c = key % MAX_COLS
      if (r < r0 || r > r1 || c < c0 || c > c1) continue
      const m = sheet.mergeAt(r, c)
      const rc = m ? mergeRect(vp, m, pane) : cellRect(vp, r, c)
      const s = Math.max(4, Math.round(6 * zoom))
      ctx.beginPath()
      if (note.id) {
        // A speech bubble in the corner; faint once the comment is resolved.
        const w = s + 4, h = s + 1, x = rc.x + rc.w - 1 - w, y = rc.y
        ctx.moveTo(x, y); ctx.lineTo(x + w, y); ctx.lineTo(x + w, y + h + 2); ctx.lineTo(x + w - 3, y + h); ctx.lineTo(x + 1.5, y + h); ctx.lineTo(x, y + h - 1.5)
        ctx.closePath()
        ctx.fillStyle = theme.thread
        ctx.globalAlpha = note.done ? 0.45 : 1
        ctx.fill()
        ctx.globalAlpha = 1
        continue
      }
      ctx.fillStyle = theme.comment
      ctx.moveTo(rc.x + rc.w - 1 - s, rc.y)
      ctx.lineTo(rc.x + rc.w - 1, rc.y)
      ctx.lineTo(rc.x + rc.w - 1, rc.y + s)
      ctx.closePath()
      ctx.fill()
    }
  }
  for (const fb of p.filterButtons ? [p.filterButtons].flat() : []) {
    if (fb.row < r0 || fb.row > r1 || g.rows.size(fb.row) <= 0) continue
    for (let c = Math.max(fb.first, c0); c <= Math.min(fb.last, c1); c++) {
      if (g.cols.size(c) <= 0) continue
      drawFilterButton(ctx, filterButtonRect(cellRect(vp, fb.row, c), zoom), fb.filtered.has(c), theme, fb.sorted?.get(c))
    }
  }
  if (hasPivotMarks(sheet, window)) for (const r of rows) for (const c of cols) {
    const b = pivotButtonAt(sheet, r, c)
    if (b) drawFilterButton(ctx, filterButtonRect(cellRect(vp, r, c), zoom), b.filtered, theme, b.descending)
  }
  ctx.restore()
}

export function mergeRect(vp: Viewport, m: RangeAddress, pane?: Pane): Rect {
  return pane ? paneRangeRect(vp, m, pane) : visibleRangeBounds(vp, m) ?? rangeRect(vp, m)
}

function drawFilterButton(ctx: CanvasRenderingContext2D, r: Rect, filtered: boolean, theme: Theme, descending?: boolean): void {
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(r.x, r.y, r.w, r.h)
  ctx.strokeStyle = '#9aa0a6'
  ctx.lineWidth = 1
  ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1)
  ctx.fillStyle = filtered ? theme.accent : '#5f6368'
  const cx = r.x + r.w / 2
  const cy = r.y + r.h / 2
  const s = r.w / 4
  ctx.beginPath()
  if (filtered) {
    // funnel
    ctx.moveTo(cx - s * 1.3, cy - s)
    ctx.lineTo(cx + s * 1.3, cy - s)
    ctx.lineTo(cx + s * 0.3, cy + s * 0.1)
    ctx.lineTo(cx + s * 0.3, cy + s * 1.2)
    ctx.lineTo(cx - s * 0.3, cy + s * 0.8)
    ctx.lineTo(cx - s * 0.3, cy + s * 0.1)
  } else {
    const ax = descending === undefined ? cx : cx - s * 0.7
    ctx.moveTo(ax - s, cy - s / 2)
    ctx.lineTo(ax + s, cy - s / 2)
    ctx.lineTo(ax, cy + s / 1.5)
  }
  ctx.closePath()
  ctx.fill()
  if (descending !== undefined) {
    // sorted: a small arrow, up for ascending
    const x = Math.round(cx + s * 1.2), top = Math.round(r.y + r.h * 0.25), bottom = Math.round(r.y + r.h * 0.75)
    const tip = descending ? bottom : top, back = descending ? -1 : 1
    ctx.fillRect(x, top, 1, bottom - top)
    ctx.beginPath()
    ctx.moveTo(x + 0.5, tip)
    ctx.lineTo(x + 0.5 - s * 0.6, tip + back * s * 0.8)
    ctx.lineTo(x + 0.5 + s * 0.6, tip + back * s * 0.8)
    ctx.closePath()
    ctx.fill()
  }
}

/** Numbers may use nearly all of their column: Excel (measured) shows them until about 2 pixels are left. */
export const NUMBER_ROOM = 2
/** Shrink a General-format number's display until it fits; returns '###' when impossible. */
export function fitNumber(ctx: Parameters<typeof measure>[0], font: string, value: number, text: string, avail: number, general: boolean): string {
  const local = (t: string) => t.replace('.', region().decimal)
  if (measure(ctx, font, text) <= avail) return text
  if (general) {
    const abs = Math.abs(value)
    if (abs >= 1e-4 && abs < 1e11) {
      const intDigits = Math.max(1, Math.floor(Math.log10(abs || 1)) + 1)
      for (let d = Math.max(0, 10 - intDigits); d >= 0; d--) {
        const t = local(String(Number(value.toFixed(d))))
        if (measure(ctx, font, t) <= avail) return t
      }
    }
    for (let d = 5; d >= 0; d--) {
      const t = local(value.toExponential(d).replace(/e\+?(-?)(\d)$/, 'E+$10$2').replace('E+-', 'E-').replace(/e/, 'E'))
      if (measure(ctx, font, t) <= avail) return t
    }
  }
  const hashW = measure(ctx, font, '#')
  return '#'.repeat(Math.max(1, Math.floor(avail / hashW)))
}

function drawCellText(
  ctx: CanvasRenderingContext2D,
  p: RenderParams,
  row: number,
  col: number,
  cell: Cell,
  st: CellStyle,
  res: CfResult | null,
  rc: Rect,
  visible: boolean,
  textCols: number[],
  ci: number,
  inMerge: (r: number, c: number) => MergeInfo | undefined,
  isMerge = false,
  look: TableLook | null = null
): void {
  const { wb, sheet, vp, theme } = p
  const g = vp.geom
  const zoom = g.zoom
  const al = st.alignment ?? {}
  const fmt = st.numberFormat
  let fv: FormattedValue
  if (p.showFormulas && cell.formula !== undefined && !isFormulaHidden(wb, sheet, row, col)) fv = { text: localFormula('=' + showLinks(wb.links, cell.formula)), align: 'left' }
  else if (p.showFormulas && typeof cell.value === 'number') fv = { text: String(cell.value).replace('.', region().decimal), align: 'right' }
  else fv = viewportFormatted(sheet, row, col, cell, fmt)
  let text = fv.text
  if (res?.hideValue) text = ''
  const pad = Math.max(2, Math.round(3 * zoom))
  const isLink = sheet.hyperlinks.has(cellKey(row, col))
  const color = fv.color ?? (st.font?.color && shownInk(st.font.color, st, wb, theme, res?.fill)) ?? (isLink ? theme.link : autoInk(st, wb, theme, res?.fill))
  // Formatting inside the text, unless a number format shows something else than the text.
  const runs = st.rich && text === cell.value ? runsOf(st, cell.value, cell.formula) : undefined
  const underline = st.font?.underline ?? (isLink ? 'single' : undefined)
  let { font, px } = cssFont(st, wb, zoom)
  const wrap = !!al.wrapText || al.horizontal === 'justify' || al.horizontal === 'distributed'
  const rotation = al.textRotation ?? 0
  const indent = (al.indent ?? 0) * Math.round(9 * zoom)
  let halign: 'left' | 'right' | 'center' = fv.align
  const h = al.horizontal
  if (h === 'left' || h === 'right' || h === 'center') halign = h
  else if (h === 'centerContinuous' || h === 'distributed') halign = 'center'
  else if (h === 'justify') halign = 'left'
  const valign = al.vertical ?? 'bottom'

  // data bars & icons (only for visible cells)
  let iconW = 0
  if (visible && res?.dataBar) {
    const db = res.dataBar
    const bw = Math.max(1, (rc.w - 4) * db.fraction)
    const by = rc.y + 2, bh = rc.h - 5
    if (db.gradient) {
      const grad = ctx.createLinearGradient(rc.x + 2, 0, rc.x + 2 + bw, 0)
      grad.addColorStop(0, db.color)
      grad.addColorStop(1, '#ffffff')
      ctx.fillStyle = grad
    } else ctx.fillStyle = db.color
    ctx.fillRect(rc.x + 2, by, bw, bh)
    ctx.strokeStyle = db.color
    ctx.lineWidth = 1
    ctx.strokeRect(rc.x + 2.5, by + 0.5, bw - 1, bh - 1)
  }
  if (visible && res?.icon) {
    const s = Math.min(rc.h - 4, Math.round(16 * zoom))
    drawIcon(ctx, res.icon.set, res.icon.index, res.icon.count, rc.x + pad, rc.y + (rc.h - s) / 2, s)
    iconW = s + pad
  }
  // The expand / collapse box of a PivotTable group
  const fold = sheet.props.pivots?.length ? foldAt(sheet, row, col) : null
  if (fold) {
    if (visible) drawFold(ctx, foldRect(rc, al.indent ?? 0, zoom), fold)
    iconW += foldWidth(zoom)
  }
  if (!text) return
  const pic = p.showFormulas && cell.formula !== undefined ? undefined : pictureOf(cell.value)
  if (pic && (!visible || drawCellPicture(ctx, wb, pic, { x: rc.x + iconW, y: rc.y, w: rc.w - iconW, h: rc.h }, zoom, h === 'left' || h === 'right' ? h : 'center', valign === 'top' || valign === 'bottom' ? valign : 'middle'))) return
  if (showsCheckbox(st, cell.value) && !(p.showFormulas && cell.formula !== undefined)) {
    if (!visible) return
    ctx.save()
    ctx.beginPath()
    ctx.rect(rc.x, rc.y, rc.w - 1, rc.h - 1)
    ctx.clip()
    drawCheckbox(ctx, boxIn(rc, st, cssFont(st, wb, zoom).px, zoom), cell.value, color)
    ctx.restore()
    return
  }

  const availW = rc.w - pad * 2 - indent - iconW
  ctx.fillStyle = color
  ctx.textBaseline = 'alphabetic'

  if (runs) {
    drawRuns(ctx, p, { row, st, runs, text, rc, ink: isLink ? theme.link : autoInk(st, wb, theme, res?.fill), cfFill: res?.fill, halign, valign, wrap, rotation, indent, pad, iconW, availW, isMerge, visible, fill: h === 'fill', link: isLink, spill })
    return
  }

  if (al.shrinkToFit && !wrap) {
    const tw = measure(ctx, font, text)
    if (tw > availW && tw > 0) {
      const scaled = cssFont(st, wb, zoom, Math.max(0.3, availW / tw))
      font = scaled.font
      px = scaled.px
    }
  }
  ctx.font = font

  // rotated / vertical text
  if (rotation) {
    ctx.save()
    ctx.beginPath()
    ctx.rect(rc.x, rc.y, rc.w - 1, rc.h - 1)
    ctx.clip()
    if (rotation === 255) {
      const lh = px * 1.15
      const chars = [...text]
      const total = chars.length * lh
      let yy = valign === 'top' ? rc.y + px : valign === 'middle' || valign === 'justify' || valign === 'distributed' ? rc.y + (rc.h - total) / 2 + px : rc.y + rc.h - total - pad + px
      ctx.textAlign = 'center'
      for (const ch of chars) {
        ctx.fillText(ch, rc.x + rc.w / 2, yy)
        yy += lh
      }
    } else {
      const deg = rotation > 90 ? -(rotation - 90) : rotation
      ctx.translate(rc.x + rc.w / 2, rc.y + rc.h / 2)
      ctx.rotate((-deg * Math.PI) / 180)
      ctx.textAlign = 'center'
      ctx.textBaseline = 'middle'
      ctx.fillText(text, 0, 0)
    }
    ctx.restore()
    ctx.textAlign = 'left'
    return
  }

  const isNumber = typeof cell.value === 'number' && !(p.showFormulas && cell.formula !== undefined && !isFormulaHidden(wb, sheet, row, col))
  const lineH = lineAt(px, zoom)

  if (wrap) {
    const lines = wrapLines(ctx, font, text, Math.max(4, availW))
    const total = lines.length * lineH
    const y0 = (valign === 'top' ? rc.y : valign === 'middle' || valign === 'justify' || valign === 'distributed' ? rc.y + (rc.h - total) / 2 : rc.y + rc.h - total) + lineH * BASE
    ctx.save()
    ctx.beginPath()
    ctx.rect(rc.x, rc.y, rc.w - 1, rc.h - 1)
    ctx.clip()
    lines.forEach((ln, i) => {
      const lw = measure(ctx, font, ln)
      const lx = halign === 'right' ? rc.x + rc.w - pad - lw - indent : halign === 'center' ? rc.x + (rc.w - lw) / 2 : rc.x + pad + indent + iconW
      const ly = y0 + i * lineH
      ctx.fillText(ln, lx, ly)
      decorate(ctx, st, underline, lx, ly, lw, px, color)
    })
    ctx.restore()
    return
  }

  text = text.replace(/\r?\n/g, ' ')
  if (h === 'fill') {
    const unit = measure(ctx, font, text) || 1
    const n = Math.max(1, Math.floor(availW / unit))
    text = text.repeat(n)
  }
  if (isNumber && !isMerge) text = fitNumber(ctx, font, cell.value as number, text, rc.w - indent - iconW - NUMBER_ROOM * zoom, !fmt || fmt === 'General')
  const tw = measure(ctx, font, text)
  const baseY =
    valign === 'top'
      ? rc.y + pad / 2 + px * 0.95
      : valign === 'middle' || valign === 'justify' || valign === 'distributed'
        ? rc.y + rc.h / 2 + px * 0.36
        : rc.y + rc.h - Math.max(3, Math.round(4 * zoom))

  // Overflow region for non-numeric text
  let left = rc.x
  let right = rc.x + rc.w
  if (tw > availW && !isNumber && !isMerge && h !== 'fill' && textCols.length > 0) {
    [left, right] = spill(tw)
    ctx.fillStyle = color
    ctx.font = font
  } else if (!visible) return

  let tx: number
  // A number that just fits stands between the lines of its cell.
  if (isNumber && tw > availW && !isMerge) tx = halign === 'right' ? rc.x + (rc.w - indent - tw) / 2 : rc.x + indent + iconW + (rc.w - indent - iconW - tw) / 2
  else if (halign === 'right') tx = rc.x + rc.w - pad - tw - indent
  else if (halign === 'center') tx = rc.x + (rc.w - tw) / 2
  else tx = rc.x + pad + indent + iconW
  const needsClip = tw > right - left - pad * 2 || baseY - px < rc.y || isMerge
  if (needsClip) {
    ctx.save()
    ctx.beginPath()
    ctx.rect(left, rc.y, right - left - 1, rc.h - 1)
    ctx.clip()
  }
  const vshift = st.font?.vertAlign === 'superscript' ? -px * 0.4 : st.font?.vertAlign === 'subscript' ? px * 0.2 : 0
  ctx.fillText(text, tx, baseY + vshift)
  decorate(ctx, st, underline, tx, baseY + vshift, tw, px, color)
  if (needsClip) ctx.restore()

  /** The room text of width `tw` gets: its cell and the empty ones next to it, whose gridlines go. */
  function spill(tw: number): [number, number] {
    let left = rc.x, right = rc.x + rc.w
    const needR = halign === 'left' ? tw - availW : halign === 'center' ? (tw - availW) / 2 : 0
    const needL = halign === 'right' ? tw - availW : halign === 'center' ? (tw - availW) / 2 : 0
    let j = ci + 1
    while (needR > right - (rc.x + rc.w) && j < textCols.length) {
      const cc = textCols[j]
      if (!isEmptyCell(sheet.cells.peek(cellKey(row, cc))) || inMerge(row, cc) || sheet.mergeAt(row, cc)) break
      right = colX(vp, cc) + g.cols.size(cc)
      j++
    }
    let k = ci - 1
    while (needL > rc.x - left && k >= 0) {
      const cc = textCols[k]
      if (!isEmptyCell(sheet.cells.peek(cellKey(row, cc))) || inMerge(row, cc) || sheet.mergeAt(row, cc)) break
      left = colX(vp, cc)
      k--
    }
    // erase gridlines under the overflow (neighbour cells are empty)
    if (right > rc.x + rc.w || left < rc.x) {
      ctx.save()
      for (let cc = 0; cc < textCols.length; cc++) {
        const c = textCols[cc]
        const cx = colX(vp, c)
        const cw = g.cols.size(c)
        if (c === col || cx + cw <= left || cx >= right) continue
        const nst = effectiveStyle(wb, sheet, row, c, null, look)
        ctx.fillStyle = mainColor(nst.fill) ?? theme.bg
        // cover the vertical gridline to the left of this neighbour
        if (cx > left) ctx.fillRect(cx - 1, rc.y, 1, rc.h - 1)
        if (cx + cw < right) ctx.fillRect(cx + cw - 1, rc.y, 1, rc.h - 1)
      }
      ctx.restore()
    }
    return [left, right]
  }
}

interface RunsJob {
  row: number; st: CellStyle; runs: Runs; text: string; rc: Rect; /** Colour of text without one. */ ink: string; cfFill?: string; halign: 'left' | 'right' | 'center'; valign: string
  wrap: boolean; rotation: number; indent: number; pad: number; iconW: number; availW: number; isMerge: boolean; visible: boolean; fill: boolean; link: boolean
  spill: (tw: number) => [number, number]
}

/** Text with formatting inside it: the same placement as plain text, piece by piece. */
/** Where letters stand in the height of their line. */
const BASE = 0.8
function drawRuns(ctx: CanvasRenderingContext2D, p: RenderParams, j: RunsJob): void {
  const { rc, st, pad } = j, { wb, theme } = p, zoom = p.vp.geom.zoom
  const lay = (maxW: number | null, scale = 1): RichBlock => layoutRuns(j.text, j.runs, st.font, wb, zoom, scale, fontCss, (f, t) => measure(ctx, f, t), maxW, maxW === null)
  let block = lay(j.wrap && !j.rotation ? Math.max(4, j.availW) : null)
  if (st.alignment?.shrinkToFit && !j.wrap && block.w > j.availW && block.w > 0) block = lay(null, Math.max(0.3, j.availW / block.w))
  const drawLine = (line: RichBlock['lines'][number], x: number, y: number) => {
    for (const s of line.pieces) {
      const c = s.look.color ? shownInk(s.look.color, st, wb, theme, j.cfFill) : j.ink
      ctx.font = s.font
      ctx.fillStyle = c
      const dy = s.look.vertAlign === 'superscript' ? -s.full * 0.33 : s.look.vertAlign === 'subscript' ? s.full * 0.14 : 0
      ctx.fillText(s.text, x + s.x, y + dy)
      decorate(ctx, { font: s.look as FontStyle }, s.look.underline ?? (j.link ? 'single' : undefined), x + s.x, y + dy, s.w, s.px, c)
    }
  }
  const middle = j.valign === 'middle' || j.valign === 'justify' || j.valign === 'distributed'
  ctx.save()
  ctx.beginPath()
  if (j.rotation) {
    ctx.rect(rc.x, rc.y, rc.w - 1, rc.h - 1)
    ctx.clip()
    if (j.rotation === 255) {
      const chars = block.lines.flatMap((l) => l.pieces.flatMap((s) => [...s.text].map((ch) => ({ ch, s }))))
      const total = chars.reduce((n, c) => n + c.s.full * 1.15, 0)
      let y = j.valign === 'top' ? rc.y : middle ? rc.y + (rc.h - total) / 2 : rc.y + rc.h - total - pad
      ctx.textAlign = 'center'
      for (const { ch, s } of chars) {
        ctx.font = s.font
        ctx.fillStyle = s.look.color ? shownInk(s.look.color, st, wb, theme, j.cfFill) : j.ink
        ctx.fillText(ch, rc.x + rc.w / 2, y + s.full)
        y += s.full * 1.15
      }
      ctx.textAlign = 'left'
    } else {
      const deg = j.rotation > 90 ? -(j.rotation - 90) : j.rotation
      ctx.translate(rc.x + rc.w / 2, rc.y + rc.h / 2)
      ctx.rotate((-deg * Math.PI) / 180)
      for (const l of block.lines) drawLine(l, -l.w / 2, l.px * 0.36)
    }
  } else if (j.wrap) {
    ctx.rect(rc.x, rc.y, rc.w - 1, rc.h - 1)
    ctx.clip()
    let y = j.valign === 'top' ? rc.y : middle ? rc.y + (rc.h - block.h) / 2 : rc.y + rc.h - block.h
    for (const l of block.lines) {
      drawLine(l, j.halign === 'right' ? rc.x + rc.w - pad - l.w - j.indent : j.halign === 'center' ? rc.x + (rc.w - l.w) / 2 : rc.x + pad + j.indent + j.iconW, y + lineAt(l.px, zoom) * BASE)
      y += lineAt(l.px, zoom)
    }
  } else {
    const l = block.lines[0]
    let left = rc.x, right = rc.x + rc.w
    if (l.w > j.availW && !j.isMerge && !j.fill && !st.alignment?.shrinkToFit) [left, right] = j.spill(l.w)
    else if (!j.visible) { ctx.restore(); return }
    const y = j.valign === 'top' ? rc.y + pad / 2 + l.px * 0.95 : middle ? rc.y + rc.h / 2 + l.px * 0.36 : rc.y + rc.h - Math.max(3, Math.round(4 * zoom))
    ctx.rect(left, rc.y, right - left - 1, rc.h - 1)
    ctx.clip()
    const n = j.fill ? Math.max(1, Math.floor(j.availW / (l.w || 1))) : 1
    const x = j.halign === 'right' ? rc.x + rc.w - pad - l.w * n - j.indent : j.halign === 'center' ? rc.x + (rc.w - l.w * n) / 2 : rc.x + pad + j.indent + j.iconW
    for (let i = 0; i < n; i++) drawLine(l, x + i * l.w, y)
  }
  ctx.restore()
  ctx.fillStyle = theme.text
}

function decorate(ctx: CanvasRenderingContext2D, st: CellStyle, underline: string | undefined, x: number, y: number, w: number, px: number, color: string): void {
  if (!underline && !st.font?.strike) return
  ctx.fillStyle = color
  const t = Math.max(1, Math.round(px / 14))
  if (underline) {
    ctx.fillRect(x, Math.round(y + px * 0.12), w, t)
    if (underline === 'double' || underline === 'doubleAccounting') ctx.fillRect(x, Math.round(y + px * 0.12) + t + 1, w, t)
  }
  if (st.font?.strike) ctx.fillRect(x, Math.round(y - px * 0.3), w, t)
}

// ---------------------------------------------------------------------------
// headers
// ---------------------------------------------------------------------------

function colLabel(c: number): string {
  let s = ''
  let n = c + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

export function drawHeaders(ctx: CanvasRenderingContext2D, p: Pick<RenderParams, 'vp' | 'theme' | 'selection'>): void {
  const { vp, theme, selection } = p
  const g = vp.geom
  const zoom = g.pages?.zoom ?? g.zoom, pages = g.pages && pageParts(vp)
  const f = frozenSize(g)
  const font = `${(11 * zoom).toFixed(1)}px ${FALLBACK_FONTS}`
  const ranges = selection.ranges
  const colSel = (c: number) => ranges.some((r) => c >= r.start.col && c <= r.end.col)
  const rowSel = (r: number) => ranges.some((x) => r >= x.start.row && r <= x.end.row)
  const colFull = (c: number) => ranges.some((r) => c >= r.start.col && c <= r.end.col && r.start.row === 0 && r.end.row === MAX_ROWS - 1)
  const rowFull = (r: number) => ranges.some((x) => r >= x.start.row && r <= x.end.row && x.start.col === 0 && x.end.col === MAX_COLS - 1)

  ctx.font = font
  ctx.textAlign = 'center'
  ctx.textBaseline = 'middle'
  // column header band
  if (g.headerH > 0) {
    ctx.fillStyle = theme.headerBg
    ctx.fillRect(g.headerW, 0, vp.width - g.headerW, g.headerH)
    const segments: { first: number; last: number; x: number; w: number }[] = []
    if (pages) for (const { body: b } of pages.cols) { if (b) segments.push({ ...b.lines, x: b.at, w: b.size }) }
    else for (const pane of panes(vp)) {
      if (segments.some((s) => s.x === pane.clip.x)) continue
      segments.push({ ...pane.cols, x: pane.clip.x, w: pane.clip.w })
    }
    for (const seg of segments) {
      ctx.save()
      ctx.beginPath()
      ctx.rect(seg.x, 0, seg.w, g.headerH)
      ctx.clip()
      for (let c = g.cols.nextVisible(seg.first); c <= seg.last; c = g.cols.nextVisible(c + 1)) {
        const w = g.cols.size(c)
        if (w <= 0) continue
        const x = colX(vp, c)
        const sel = colSel(c)
        const full = colFull(c)
        if (sel) {
          ctx.fillStyle = full ? theme.headerFullBg : theme.headerSelBg
          ctx.fillRect(x, 0, w, g.headerH)
          ctx.fillStyle = theme.accent
          ctx.fillRect(x, g.headerH - 2, w, 2)
        }
        ctx.fillStyle = theme.headerBorder
        ctx.fillRect(x + w - 1, 0, 1, g.headerH)
        ctx.fillStyle = sel ? (full ? theme.headerFullText : theme.headerSelText) : theme.headerText
        ctx.font = sel ? `bold ${font}` : font
        ctx.fillText(colLabel(c), x + w / 2, g.headerH / 2 + 0.5)
      }
      ctx.restore()
    }
    ctx.fillStyle = theme.headerBorder
    ctx.fillRect(0, g.headerH - 1, vp.width, 1)
  }
  // row header band
  if (g.headerW > 0) {
    ctx.fillStyle = theme.headerBg
    ctx.fillRect(0, g.headerH, g.headerW, vp.height - g.headerH)
    const segs: { first: number; last: number; y: number; h: number }[] = []
    if (pages) for (const { body: b } of pages.rows) { if (b) segs.push({ ...b.lines, y: b.at, h: b.size }) }
    else for (const pane of panes(vp)) {
      if (segs.some((s) => s.y === pane.clip.y)) continue
      segs.push({ ...pane.rows, y: pane.clip.y, h: pane.clip.h })
    }
    ctx.textAlign = 'center'
    for (const seg of segs) {
      ctx.save()
      ctx.beginPath()
      ctx.rect(0, seg.y, g.headerW, seg.h)
      ctx.clip()
      for (let r = g.rows.nextVisible(seg.first); r <= seg.last; r = g.rows.nextVisible(r + 1)) {
        const h = g.rows.size(r)
        if (h <= 0) continue
        const y = rowY(vp, r)
        const sel = rowSel(r)
        const full = rowFull(r)
        if (sel) {
          ctx.fillStyle = full ? theme.headerFullBg : theme.headerSelBg
          ctx.fillRect(0, y, g.headerW, h)
          ctx.fillStyle = theme.accent
          ctx.fillRect(g.headerW - 2, y, 2, h)
        }
        ctx.fillStyle = theme.headerBorder
        ctx.fillRect(0, y + h - 1, g.headerW, 1)
        if (h >= 8 * zoom) {
          ctx.fillStyle = sel ? (full ? theme.headerFullText : theme.headerSelText) : theme.headerText
          ctx.font = sel ? `bold ${font}` : font
          ctx.fillText(String(r + 1), g.headerW / 2, y + h / 2 + 0.5)
        }
      }
      ctx.restore()
    }
    ctx.fillStyle = theme.headerBorder
    ctx.fillRect(g.headerW - 1, 0, 1, vp.height)
  }
  // corner
  if (g.headerW > 0 && g.headerH > 0) {
    ctx.fillStyle = theme.headerBg
    ctx.fillRect(0, 0, g.headerW - 1, g.headerH - 1)
    ctx.fillStyle = '#b9bdc1'
    ctx.beginPath()
    const s = Math.min(g.headerW, g.headerH) * 0.55
    ctx.moveTo(g.headerW - 4, g.headerH - 4)
    ctx.lineTo(g.headerW - 4, g.headerH - 4 - s)
    ctx.lineTo(g.headerW - 4 - s, g.headerH - 4)
    ctx.closePath()
    ctx.fill()
  }
  // frozen separators across headers
  ctx.fillStyle = theme.frozenLine
  if (g.frozenCols > 0) ctx.fillRect(g.headerW + f.w - 1, 0, 1, g.headerH)
  if (g.frozenRows > 0) ctx.fillRect(0, g.headerH + f.h - 1, g.headerW, 1)
  ctx.textAlign = 'left'
  ctx.textBaseline = 'alphabetic'
}

export { colLabel, measure }

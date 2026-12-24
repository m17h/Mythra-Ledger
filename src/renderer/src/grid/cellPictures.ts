/** Pictures in cells (IMAGE, and pictures placed in a cell): where they go and how they are drawn. */
import type { CellPicture } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { gridCtl } from './controller'

export interface Box { x: number; y: number; w: number; h: number }
type Across = 'left' | 'center' | 'right'

/**
 * The place of a picture in a cell of w × h, before the cell cuts it off: whole and as large as it
 * fits (0), stretched over the cell (1), in its own size (2) or in a given one (3, where a side that
 * is not given follows the other).
 */
export function pictureBox(pic: CellPicture, own: { w: number; h: number }, w: number, h: number, zoom: number, across: Across = 'center', down: 'top' | 'middle' | 'bottom' = 'bottom'): Box {
  if (pic.sizing === 1) return { x: 0, y: 0, w, h }
  let pw = own.w * zoom, ph = own.h * zoom
  if (pic.sizing === 0) { const k = Math.min(w / own.w, h / own.h); pw = own.w * k; ph = own.h * k }
  else if (pic.sizing === 3) {
    const { width, height } = pic
    pw = (width ?? (height! * own.w) / own.h) * zoom
    ph = (height ?? (width! * own.h) / own.w) * zoom
  }
  return { x: across === 'left' ? 0 : across === 'right' ? w - pw : (w - pw) / 2, y: down === 'top' ? 0 : down === 'bottom' ? h - ph : (h - ph) / 2, w: pw, h: ph }
}

/** Decoded pictures by their data URL; more than a screen can show. */
const KEEP = 1500
const decoded = new Map<string, { img: HTMLImageElement; ok: boolean; bad: boolean }>()
let missing: { wb: Workbook; sources: Set<string> } | null = null
let finder: ((wb: Workbook, sources: string[]) => void) | null = null
/** Who looks for pictures whose bytes this window does not have. */
export function onMissingPictures(fn: (wb: Workbook, sources: string[]) => void): () => void {
  finder = fn
  return () => { if (finder === fn) finder = null }
}

/** The picture ready to draw; 'soon' while it is decoded, null when there is none (yet). */
export function cellPicture(wb: Workbook, src: string): HTMLImageElement | 'soon' | null {
  const data = wb.online.pictures.get(src)
  if (!data) {
    if (missing?.wb !== wb) {
      const mine = (missing = { wb, sources: new Set<string>() })
      setTimeout(() => { if (missing === mine) missing = null; finder?.(wb, [...mine.sources]) }, 0)
    }
    missing.sources.add(src)
    return null
  }
  const p = decoded.get(data)
  if (p) { decoded.delete(data); decoded.set(data, p); return p.ok ? p.img : p.bad ? null : 'soon' }
  if (typeof Image === 'undefined') return null
  const made = { img: new Image(), ok: false, bad: false }
  made.img.onload = () => { made.ok = made.img.naturalWidth > 0; made.bad = !made.ok; gridCtl.current?.redraw() }
  made.img.onerror = () => { made.bad = true; gridCtl.current?.redraw() }
  made.img.src = data
  decoded.set(data, made)
  if (decoded.size > KEEP) decoded.delete(decoded.keys().next().value!)
  return 'soon'
}

/** Draw the picture of a cell. False when it has to show its text instead. */
export function drawCellPicture(ctx: CanvasRenderingContext2D, wb: Workbook, pic: CellPicture, cell: Box, zoom: number, across?: Across, down?: 'top' | 'middle' | 'bottom'): boolean {
  const img = cellPicture(wb, pic.src)
  if (!img) return false
  if (img === 'soon') return true
  const w = cell.w - 1, h = cell.h - 1, b = pictureBox(pic, { w: img.naturalWidth, h: img.naturalHeight }, w, h, zoom, across, down)
  if (w <= 0 || h <= 0) return true
  ctx.save()
  ctx.beginPath()
  ctx.rect(cell.x, cell.y, w, h)
  ctx.clip()
  ctx.imageSmoothingQuality = 'high'
  ctx.drawImage(img, cell.x + b.x, cell.y + b.y, b.w, b.h)
  ctx.restore()
  return true
}

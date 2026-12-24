/** Pictures of cells: what linked pictures show, and Paste as Picture. */
import { parseSheetRange, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import type { CellsPicture } from '@core/shapes/render'
import { after, withRanges, type Maybe } from '../host/route'
import { cellsHtml } from './printRender'

/** More cells than this are not drawn as a picture. */
const MOST_CELLS = 60_000
const size = (r: RangeAddress) => (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1)

/** The cells a reference names, drawn as on paper; null when they are gone or too many. */
export function cellsPicture(wb: Workbook, on: Sheet, ref: string, version: number): Maybe<CellsPicture | null> {
  const p = parseSheetRange(ref.replace(/^=/, '')), sheet = p && (p.sheet ? wb.getSheetByName(p.sheet) : on)
  if (!p || !sheet || size(p.range) > MOST_CELLS) return null
  return after(withRanges(wb, sheet.id, [p.range], () => cellsHtml(wb, sheet, p.range, version)), (x) => x)
}

/** The style rules of printed cells (styles/features.css), for a picture that stands alone. */
const cellRules = (): string => [...document.styleSheets].flatMap((s) => { try { return [...s.cssRules] } catch { return [] } }).filter((r) => (r as CSSStyleRule).selectorText?.startsWith('.pp-')).map((r) => r.cssText).join('\n')

/** A PNG of cells, twice as fine as the screen. */
export async function cellsPng(wb: Workbook, sheet: Sheet, range: RangeAddress, version: number): Promise<{ src: string; w: number; h: number }> {
  if (size(range) > MOST_CELLS) throw new Error('That is too large for a picture. Copy fewer cells.')
  const { html, w, h } = await withRanges(wb, sheet.id, [range], () => cellsHtml(wb, sheet, range, version))
  if (w < 1 || h < 1) throw new Error('The copied cells are hidden.')
  const k = Math.min(2, 16000 / Math.max(w, h), Math.sqrt(6e7 / (w * h)))
  const root = document.createElement('div')
  root.setAttribute('xmlns', 'http://www.w3.org/1999/xhtml')
  root.innerHTML = html
  const body = new XMLSerializer().serializeToString(root)
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w * k}" height="${h * k}" viewBox="0 0 ${w} ${h}"><foreignObject width="${w}" height="${h}"><style>${cellRules().replace(/&/g, '&amp;').replace(/</g, '&lt;')}</style>${body}</foreignObject></svg>`
  const img = new Image()
  img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
  await img.decode()
  const canvas = document.createElement('canvas')
  canvas.width = Math.round(w * k); canvas.height = Math.round(h * k)
  const g = canvas.getContext('2d')!
  g.fillStyle = '#ffffff'
  g.fillRect(0, 0, canvas.width, canvas.height)
  g.drawImage(img, 0, 0)
  return { src: canvas.toDataURL('image/png'), w, h }
}

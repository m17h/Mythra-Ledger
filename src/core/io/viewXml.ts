/** How a sheet is shown, in the file: its view with the zoom of each, and split panes. */
import { formatAddress, parseAddress } from '../model/address'
import type { SheetProps, SheetViewMode, SplitPanes } from '../model/types'

export const viewModeFrom = (v: string | undefined): SheetViewMode | undefined => (v === 'pageBreakPreview' || v === 'pageLayout' ? v : undefined)
const ZOOMS = { normal: 'zoomScaleNormal', pageBreakPreview: 'zoomScaleSheetLayoutView', pageLayout: 'zoomScalePageLayoutView' } as const

/** Attributes of <sheetView>: the view, and the zoom of those not shown (`zoomScale` is that of the one shown). */
export function viewFromFile(a: Record<string, string | undefined>): Pick<SheetProps, 'view' | 'viewZooms'> {
  const view = viewModeFrom(a.view), zooms: NonNullable<SheetProps['viewZooms']> = {}
  for (const k of Object.keys(ZOOMS) as (keyof typeof ZOOMS)[]) {
    const n = Number(a[ZOOMS[k]] ?? 0)
    // 0 means "not chosen yet".
    if (k !== (view ?? 'normal') && n >= 10 && n <= 400) zooms[k] = n / 100
  }
  return { ...(view ? { view } : {}), ...(Object.keys(zooms).length ? { viewZooms: zooms } : {}) }
}
export function viewAttrs(p: Pick<SheetProps, 'view' | 'viewZooms' | 'zoom'>): string {
  if (!p.view && !p.viewZooms) return ''
  const zooms = { ...p.viewZooms, [p.view ?? 'normal']: p.zoom }
  return (p.view ? ` view="${p.view}"` : '') + (Object.keys(ZOOMS) as (keyof typeof ZOOMS)[]).map((k) => (zooms[k] === undefined ? '' : ` ${ZOOMS[k]}="${Math.round(zooms[k] * 100)}"`)).join('')
}
/** The same in XML of ExcelJS, which knows only a part of them. */
export function spliceView(xml: string, p: Pick<SheetProps, 'view' | 'viewZooms' | 'zoom'>): string {
  const attrs = viewAttrs(p)
  return attrs ? xml.replace(/<sheetView\b([^>]*?)(\/?)>/, (_m, a: string, close: string) => `<sheetView${a.replace(/\s+(view|zoomScaleNormal|zoomScaleSheetLayoutView|zoomScalePageLayoutView)="[^"]*"/g, '')}${attrs}${close}>`) : xml
}

/* Split panes: sizes in twentieths of a point (15 to the pixel), headings included. */
const TWIPS = 15

export function splitFromFile(x: number | undefined, y: number | undefined, topLeft: string | undefined): SplitPanes | undefined {
  const size = (v: number | undefined) => (v !== undefined && v > 0 ? Math.round(v / TWIPS) : undefined)
  const w = size(x), h = size(y), to = topLeft ? parseAddress(topLeft) : null
  if (!w && !h) return undefined
  return { ...(w ? { x: w } : {}), ...(h ? { y: h } : {}), ...(to ? { to: { row: to.row, col: to.col } } : {}) }
}

export function splitForFile(s: SplitPanes): { xSplit?: number; ySplit?: number; topLeftCell: string } {
  const size = (v: number | undefined) => (v ? Math.round(v * TWIPS) : undefined)
  return { xSplit: size(s.x), ySplit: size(s.y), topLeftCell: formatAddress(s.to ?? { row: 0, col: 0 }) }
}

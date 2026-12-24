/** Split panes in the file: sizes in twentieths of a point (15 to the pixel), headings included. */
import { formatAddress, parseAddress } from '../model/address'
import type { SplitPanes } from '../model/types'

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

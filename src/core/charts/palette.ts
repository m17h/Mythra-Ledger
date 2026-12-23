/**
 * Chart colour palettes (Chart Design › Change Colors). Office "Colorful" is the default.
 */
import { accentColor } from './colors'
import type { ChartColor } from './types'

export interface Palette {
  id: string
  label: string
  colors: string[]
}

export const PALETTES: Palette[] = [
  { id: 'office', label: 'Colorful', colors: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300', '#255E91', '#43682B'] },
  { id: 'office2023', label: 'Colorful (Office 2023)', colors: ['#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E', '#0B3041', '#7D3A13', '#0D3612', '#085B7E', '#5E1A56', '#29591B'] },
  { id: 'blue', label: 'Monochromatic Blue', colors: ['#264478', '#335AA1', '#4472C4', '#698ED0', '#8FAADC', '#B4C7E7', '#1E3762'] },
  { id: 'orange', label: 'Monochromatic Orange', colors: ['#9E480E', '#C55A11', '#ED7D31', '#F19C65', '#F4B183', '#F8CBAD', '#7F390B'] },
  { id: 'green', label: 'Monochromatic Green', colors: ['#43682B', '#548235', '#70AD47', '#8CBD6B', '#A9D18E', '#C5E0B4', '#355322'] },
  { id: 'gray', label: 'Grayscale', colors: ['#404040', '#595959', '#7F7F7F', '#A5A5A5', '#BFBFBF', '#D9D9D9', '#262626'] }
]

export function paletteColors(id: string | undefined): string[] {
  return (PALETTES.find((p) => p.id === id) ?? PALETTES[0]).colors
}

/** The automatic colours follow the workbook's theme; the other palettes are fixed. */
export const isThemePalette = (id: string | undefined): boolean => !id || id === 'office'
/** Automatic colour `i` as it is stored in files and painted: a theme colour, or the palette's own. */
export const autoColor = (i: number, id?: string): ChartColor => (isThemePalette(id) ? accentColor(i) : seriesColor(i, id))

/** Colour of series/point `i`: cycles the palette, darkening on each further lap like Office. */
export function seriesColor(i: number, paletteId?: string): string {
  const colors = paletteColors(paletteId)
  const base = colors[i % colors.length]
  const lap = Math.floor(i / colors.length)
  return lap ? shade(base, Math.max(0.35, 1 - lap * 0.25)) : base
}

/** Multiply RGB by `f` (< 1 darkens). */
export function shade(hex: string, f: number): string {
  const n = parseInt(hex.replace('#', ''), 16)
  const ch = (s: number) => Math.max(0, Math.min(255, Math.round(((n >> s) & 255) * f)))
  return '#' + [16, 8, 0].map((s) => ch(s).toString(16).padStart(2, '0')).join('')
}

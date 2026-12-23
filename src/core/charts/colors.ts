/**
 * Chart colours. `chartColor` is the one place that turns a ChartColor ("#RRGGBB" or a theme colour
 * with changes) into the colour to paint, and `chartTheme` the one place that knows a workbook's
 * theme colours: a real theme model only has to change that function.
 */
import type { Workbook } from '../model/workbook'
import { OFFICE_THEME, type ThemeColors, type ThemeSlot } from '../model/theme'
import type { ChartColor } from './types'

const SLOT: Record<string, ThemeSlot> = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2', dk1: 'dk1', lt1: 'lt1', dk2: 'dk2', lt2: 'lt2', accent1: 'accent1', accent2: 'accent2', accent3: 'accent3', accent4: 'accent4', accent5: 'accent5', accent6: 'accent6', hlink: 'hlink', folHlink: 'folHlink' }

const fileThemes = new WeakMap<Workbook, ThemeColors>()
/** Theme colours read from a file (palette in the order lt1, dk1, lt2, dk2, accent1 … folHlink). */
export function setChartTheme(wb: Workbook, palette: readonly string[]): void {
  const keys: ThemeSlot[] = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
  const theme = { ...OFFICE_THEME }
  keys.forEach((k, i) => { if (/^[0-9a-f]{6}$/i.test(palette[i] ?? '')) theme[k] = `#${palette[i].toUpperCase()}` })
  if (keys.some((k) => theme[k].toUpperCase() !== OFFICE_THEME[k].toUpperCase())) fileThemes.set(wb, theme)
}
export const chartTheme = (wb: Workbook): ThemeColors => fileThemes.get(wb) ?? OFFICE_THEME

type Hsl = [number, number, number]
function toHsl(r: number, g: number, b: number): Hsl {
  r /= 255; g /= 255; b /= 255
  const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min, l = (max + min) / 2
  if (!d) return [0, 0, l]
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  return [h / 6, s, l]
}
function fromHsl([h, s, l]: Hsl): [number, number, number] {
  if (!s) return [l * 255, l * 255, l * 255]
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q
  const f = (t: number) => {
    t = (t + 1) % 1
    return (t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p) * 255
  }
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)]
}
const clamp01 = (v: number) => Math.max(0, Math.min(1, v))
const hex2 = (v: number) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')

export const isHex = (c: string): boolean => /^#[0-9a-f]{6}$/i.test(c)
/** A colour this module understands. */
export const isChartColor = (c: string): boolean => isHex(c) || c.split(' ')[0] in SLOT

/** The colour to paint, as "#RRGGBB". Unknown text becomes mid grey instead of breaking a chart. */
export function chartColor(c: ChartColor, theme: ThemeColors = OFFICE_THEME): string {
  const [base, ...mods] = c.trim().split(/\s+/)
  const start = SLOT[base] ? theme[SLOT[base]] : /^#?[0-9a-f]{6}$/i.test(base) ? (base.startsWith('#') ? base : `#${base}`) : '#808080'
  if (!mods.length) return start.toUpperCase()
  const n = parseInt(start.slice(1), 16)
  let rgb: [number, number, number] = [(n >> 16) & 255, (n >> 8) & 255, n & 255]
  const lin = (v: number) => { v /= 255; return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4 }
  const gamma = (v: number) => (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055) * 255
  for (const m of mods) {
    const [name, raw] = m.split(':'), v = Number(raw) / 100000
    if (!Number.isFinite(v)) continue
    if (name === 'lumMod' || name === 'lumOff' || name === 'satMod' || name === 'satOff') {
      const hsl = toHsl(...rgb), k = name.startsWith('lum') ? 2 : 1
      hsl[k] = clamp01(name.endsWith('Mod') ? hsl[k] * v : hsl[k] + v)
      rgb = fromHsl(hsl)
    } else if (name === 'shade') rgb = rgb.map((x) => gamma(lin(x) * v)) as typeof rgb
    else if (name === 'tint') rgb = rgb.map((x) => gamma(1 - (1 - lin(x)) * v)) as typeof rgb
  }
  return ('#' + rgb.map(hex2).join('')).toUpperCase()
}

/** Changes Office makes to the six accents for series 7-12, 13-18 … */
const LAPS = ['', ' lumMod:60000', ' lumMod:80000 lumOff:20000', ' lumMod:80000', ' lumMod:60000 lumOff:40000', ' lumMod:50000', ' lumMod:70000 lumOff:30000', ' lumMod:70000', ' lumMod:50000 lumOff:50000']
/** Automatic colour number `i` of the theme. */
export const accentColor = (i: number): ChartColor => `accent${(i % 6) + 1}${LAPS[Math.floor(i / 6) % LAPS.length]}`

/** "dark" text and light lines on coloured areas: which of black / white reads better on `hex`. */
export function contrastText(hex: string): string {
  const n = parseInt(hex.slice(1), 16)
  return 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255) > 160 ? '#404040' : '#FFFFFF'
}

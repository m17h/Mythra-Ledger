/**
 * Theme colours. `themeColor` is the ONE place that turns a theme slot + tint into a hex colour for
 * built-in styles (table styles today). A workbook theme only has to pass its own palette here.
 */
export type ThemeSlot = 'lt1' | 'dk1' | 'lt2' | 'dk2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6' | 'hlink' | 'folHlink'

export type ThemeColors = Readonly<Record<ThemeSlot, string>>

/** The default "Office" theme (Excel 2013-2022). */
export const OFFICE_THEME: ThemeColors = {
  lt1: '#FFFFFF',
  dk1: '#000000',
  lt2: '#E7E6E6',
  dk2: '#44546A',
  accent1: '#4472C4',
  accent2: '#ED7D31',
  accent3: '#A5A5A5',
  accent4: '#FFC000',
  accent5: '#5B9BD5',
  accent6: '#70AD47',
  hlink: '#0563C1',
  folHlink: '#954F72'
}

/** The colour of a theme slot, lightened (tint > 0) or darkened (tint < 0) like Excel does. */
export function themeColor(slot: ThemeSlot, tint = 0, theme: ThemeColors = OFFICE_THEME): string {
  return tintColor(theme[slot], tint)
}

/**
 * Apply an OOXML tint (-1..1) to a "#RRGGBB" colour by changing its luminance. The integer arithmetic
 * (hue, luminance and saturation from 0 to 240, truncating) is the one Excel uses, so the results are
 * the exact colours Excel shows: accent 1 "Lighter 80%" is #D9E1F2.
 */
export function tintColor(hex: string, tint: number): string {
  if (!tint) return hex.toUpperCase()
  const n = parseInt(hex.slice(1), 16)
  const r = (n >> 16) & 255
  const g = (n >> 8) & 255
  const b = n & 255
  const div = (a: number, d: number) => Math.trunc(a / d)
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const sum = max + min
  const d = max - min
  let l = div(sum * 240 + 255, 510)
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + 240 * tint
  const out = (...v: number[]) => ('#' + v.map((x) => Math.min(255, Math.max(0, x)).toString(16).padStart(2, '0')).join('')).toUpperCase()
  if (!d) {
    const v = Math.round((l * 255) / 240)
    return out(v, v, v)
  }
  const s = sum <= 255 ? div(d * 240 + div(sum, 2), sum) : div(d * 240 + div(510 - sum, 2), 510 - sum)
  const delta = (v: number) => div((max - v) * 40 + div(d, 2), d)
  let h = r === max ? delta(b) - delta(g) : g === max ? 80 + delta(r) - delta(b) : 160 + delta(g) - delta(r)
  if (h < 0) h += 240
  l = Math.trunc(l + 1e-6)
  const m2 = l <= 120 ? div(l * (240 + s) + 120, 240) : l + s - div(l * s + 120, 240)
  const m1 = 2 * l - m2
  const channel = (hue: number) => {
    const u = ((hue % 240) + 240) % 240
    const v = u < 40 ? m1 + div((m2 - m1) * u + 20, 40) : u < 120 ? m2 : u < 160 ? m1 + div((m2 - m1) * (160 - u) + 20, 40) : m1
    return div(v * 255 + 120, 240)
  }
  return out(channel(h + 80), channel(h), channel(h - 80))
}

/**
 * Workbook themes: 12 colours and two fonts that formatting can refer to instead of naming a colour.
 *
 * A colour in the model is a string: "#RRGGBB", or a theme colour written "theme:<slot>" or
 * "theme:<slot>:<tint>" (`themeRef`). Such strings may stand wherever the model holds a colour: cell
 * styles, rich text runs, borders, conditional formats, sparklines, charts, sheet tabs. Whoever draws,
 * compares or exports a colour resolves it with `resolveColor` (or a whole style with `resolveStyle`)
 * against the workbook's theme, `wb.theme`. Because nothing stores the resolved colour, switching the
 * theme changes one workbook property and recolours everything.
 */
import type { CellStyle, FontStyle } from './types'
import type { DeepReadonly } from './styles'

export const THEME_SLOTS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const
/** Slots in the order of the `theme="n"` index in spreadsheet files. */
export type ThemeSlot = (typeof THEME_SLOTS)[number]

export type ThemeColors = Readonly<Record<ThemeSlot, string>>

export interface WorkbookTheme {
  readonly name: string
  /** Name of the colour set. */
  readonly colorScheme: string
  readonly colors: ThemeColors
  /** Name of the font pair. */
  readonly fontScheme: string
  /** Font for headings / for body text. */
  readonly major: string
  readonly minor: string
}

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

/** Theme of new workbooks, and of files without one. */
export const DEFAULT_THEME: WorkbookTheme = { name: 'Office Theme', colorScheme: 'Office', colors: OFFICE_THEME, fontScheme: 'Office', major: 'Calibri Light', minor: 'Calibri' }

// ---- references ---------------------------------------------------------------------------------

/** The tints of the five rows under a theme colour in a colour picker, as Excel stores them. */
export const TINTS = { '0.8': 0.79998168889431442, '0.6': 0.59999389629810485, '0.4': 0.39997558519241921, '-0.25': -0.249977111117893, '-0.5': -0.499984740745262 } as const

/** A theme colour as a colour string of the model. */
export const themeRef = (slot: ThemeSlot, tint = 0): string => (tint ? `theme:${slot}:${tint}` : `theme:${slot}`)

/** Slot and tint of a theme colour string; null for any other colour. */
export function parseThemeRef(color: string | undefined): { slot: ThemeSlot; tint: number } | null {
  if (!color || color.charCodeAt(0) !== 116 /* t */) return null
  const [kind, slot, tint] = color.split(':')
  if (kind !== 'theme' || !(THEME_SLOTS as readonly string[]).includes(slot)) return null
  const t = tint ? Number(tint) : 0
  return { slot: slot as ThemeSlot, tint: Number.isFinite(t) ? Math.max(-1, Math.min(1, t)) : 0 }
}

const resolved = new WeakMap<ThemeColors, Map<string, string>>()

/**
 * The "#RRGGBB" a colour of the model stands for. THE one place where theme colours become real ones;
 * other colours pass through untouched.
 */
export function resolveColor(color: string, theme: ThemeColors | undefined): string
export function resolveColor(color: string | undefined, theme: ThemeColors | undefined): string | undefined
export function resolveColor(color: string | undefined, theme: ThemeColors = OFFICE_THEME): string | undefined {
  if (!color || color.charCodeAt(0) !== 116) return color
  let map = resolved.get(theme)
  if (!map) resolved.set(theme, (map = new Map()))
  let hex = map.get(color)
  if (hex === undefined) {
    const ref = parseThemeRef(color)
    map.set(color, (hex = ref ? themeColor(ref.slot, ref.tint, theme) : color))
  }
  return hex
}

/** Font name of a model font: its own, its theme font, else undefined (the workbook's default font). */
export const fontNameOf = (f: Pick<FontStyle, 'name' | 'scheme'> | undefined, theme: WorkbookTheme): string | undefined =>
  f?.name ?? (f?.scheme ? theme[f.scheme] : undefined)

/**
 * A font name as CSS, with what stands in where it is not installed. Excel brings its default fonts along for itself
 * only: Aptos Narrow has the digits of Calibri and letters about as wide, and Carlito (which the app has) is as wide as Calibri.
 */
export const cssFamily = (name: string, quote = '"'): string =>
  `${quote}${name.replace(/['"\\;{}<>&]/g, '')}${quote}${/^(calibri( light)?|aptos( (narrow|display|light|semibold|extrabold|black))?)$/i.test(name) ? ',Calibri,Carlito' : ''}`

const styles = new WeakMap<WorkbookTheme, WeakMap<object, object>>()

/**
 * `style` for drawing: every colour a real one, every font by its name. Interned (frozen) styles are
 * cached, so this costs one lookup per cell; a style without theme references is returned as it is.
 * Never write the result back into the model: that would cut its tie to the theme.
 */
export function resolveStyle<T extends DeepReadonly<CellStyle>>(style: T, theme: WorkbookTheme): T {
  let cache = styles.get(theme)
  if (!cache) styles.set(theme, (cache = new WeakMap()))
  let out = cache.get(style)
  if (!out) {
    out = resolveDeep(style, theme) as object
    if (Object.isFrozen(style)) cache.set(style, out)
  }
  return out as T
}

function resolveDeep(v: unknown, theme: WorkbookTheme): unknown {
  if (typeof v === 'string') return resolveColor(v, theme.colors)
  if (v === null || typeof v !== 'object') return v
  if (Array.isArray(v)) {
    const list = v.map((x) => resolveDeep(x, theme))
    return list.some((x, i) => x !== v[i]) ? list : v
  }
  let out: Record<string, unknown> | null = null
  for (const [k, x] of Object.entries(v)) {
    if (k === 'native') continue
    // Only colours can look like theme references, but a number format is free text.
    const y = k === 'numberFormat' ? x : resolveDeep(x, theme)
    if (y !== x) (out ??= { ...v })[k] = y
  }
  const scheme = (v as FontStyle).scheme
  if (scheme && (v as FontStyle).name === undefined) (out ??= { ...v }).name = theme[scheme]
  return out ?? v
}

// ---- arithmetic ---------------------------------------------------------------------------------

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

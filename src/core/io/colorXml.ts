/** Colours of the model as XML: theme colours stay theme colours. */
import { parseThemeRef, themeRef, THEME_SLOTS, type ThemeSlot } from '../model/theme'

export const argb = (hex: string): string => `FF${hex.replace('#', '').slice(-6).toUpperCase()}`

/** Attributes of a SpreadsheetML colour element: `theme="4" tint="0.4"` or `rgb="FF..."`. */
export function colorAttrs(c: string): string {
  const ref = parseThemeRef(c)
  return ref ? `theme="${THEME_SLOTS.indexOf(ref.slot)}"${ref.tint ? ` tint="${ref.tint}"` : ''}` : `rgb="${argb(c)}"`
}

const SCHEME: Partial<Record<ThemeSlot, string>> = { lt1: 'bg1', dk1: 'tx1', lt2: 'bg2', dk2: 'tx2' }
const FROM_SCHEME: Record<string, ThemeSlot> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }
const pct = (v: number) => Math.round(v * 100000)

/** A DrawingML colour (charts, shapes). A tint is a change of luminance there. */
export function drawingColor(c: string): string {
  const ref = parseThemeRef(c)
  if (!ref) return `<a:srgbClr val="${c.replace('#', '').slice(-6).toUpperCase()}"/>`
  const t = ref.tint, mods = t < 0 ? `<a:lumMod val="${pct(1 + t)}"/>` : t > 0 ? `<a:lumMod val="${pct(1 - t)}"/><a:lumOff val="${pct(t)}"/>` : ''
  const name = SCHEME[ref.slot] ?? ref.slot
  return mods ? `<a:schemeClr val="${name}">${mods}</a:schemeClr>` : `<a:schemeClr val="${name}"/>`
}

/** The reverse, for a scheme colour with nothing but luminance changes; undefined for any other. */
export function schemeColor(name: string, mods: { name: string; val: number }[]): string | undefined {
  const slot = FROM_SCHEME[name] ?? (THEME_SLOTS as readonly string[]).find((s) => s === name)
  if (!slot || mods.some((m) => m.name !== 'lumMod' && m.name !== 'lumOff')) return undefined
  const get = (n: string, d: number) => { const m = mods.find((x) => x.name === n); return m ? m.val / 100000 : d }
  const mod = get('lumMod', 1), off = get('lumOff', 0)
  if (off && Math.abs(mod + off - 1) > 0.001) return undefined
  return themeRef(slot as ThemeSlot, Math.round((off || mod - 1) * 100000) / 100000)
}

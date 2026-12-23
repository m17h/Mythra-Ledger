/**
 * The theme part of a written file has the colours charts are drawn with, so that "accent1" is the
 * same colour here, in Excel and after opening the file again.
 */
import { chartTheme } from '../charts/colors'
import { OFFICE_THEME, type ThemeSlot } from '../model/theme'
import type { Workbook } from '../model/workbook'

const SCHEME = /<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/
const recolor = (xml: string, colors: Record<ThemeSlot, string>): string => xml.replace(SCHEME, (scheme) => scheme.replace(/(<a:(\w+)>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}(?=")/g, (m, head: string, slot: string) => (slot in colors ? head + colors[slot as ThemeSlot].slice(1).toUpperCase() : m)))

/** `raw` (the plain theme part) with the colours of this workbook. */
export const themeForCharts = (wb: Workbook, raw: string): string => recolor(raw, chartTheme(wb))

/** Two theme parts that differ at most in the colours of an otherwise equal scheme. */
export function sameButColors(a: string, b: string): boolean {
  const bare = (x: string) => recolor(x, OFFICE_THEME).replace(/\s+/g, '')
  return bare(a) === bare(b)
}

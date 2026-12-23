/** xl/theme/theme1.xml: the colours and fonts the model knows; effects, script fonts and the rest stay as they are. */
import { DEFAULT_THEME, THEME_SLOTS, type ThemeColors, type ThemeSlot, type WorkbookTheme } from '../model/theme'
import { elements, escapeXml, unescapeXml } from './ooxml'
import { THEME1_XML } from './save/theme1'

const latin = (xml: string, tag: string): string | undefined => {
  const face = elements(elements(xml, tag)[0]?.body ?? '', 'latin')[0]?.attrs.typeface
  return face ? unescapeXml(face) : undefined
}
const nameOf = (xml: string, tag: string): string | undefined => {
  const n = elements(xml, tag)[0]?.attrs.name
  return n === undefined ? undefined : unescapeXml(n)
}

export function themeFromXml(xml: string): WorkbookTheme {
  const scheme = elements(xml, 'clrScheme')[0]?.body
  if (!scheme) return DEFAULT_THEME
  const colors = Object.fromEntries(THEME_SLOTS.map((slot) => {
    const body = elements(scheme, slot)[0]?.body ?? ''
    const hex = elements(body, 'srgbClr')[0]?.attrs.val ?? elements(body, 'sysClr')[0]?.attrs.lastClr
    return [slot, hex && /^[0-9a-f]{6}$/i.test(hex) ? `#${hex.toUpperCase()}` : DEFAULT_THEME.colors[slot]]
  })) as Record<ThemeSlot, string>
  return {
    name: /<(?:[\w.-]+:)?theme\b[^>]*?\sname="([^"]*)"/.exec(xml)?.[1] ?? DEFAULT_THEME.name,
    colorScheme: nameOf(xml, 'clrScheme') ?? DEFAULT_THEME.colorScheme, colors,
    fontScheme: nameOf(xml, 'fontScheme') ?? DEFAULT_THEME.fontScheme,
    major: latin(xml, 'majorFont') ?? DEFAULT_THEME.major, minor: latin(xml, 'minorFont') ?? DEFAULT_THEME.minor
  }
}

export const sameColors = (a: ThemeColors, b: ThemeColors): boolean => THEME_SLOTS.every((s) => a[s].toUpperCase() === b[s].toUpperCase())
export const sameTheme = (a: WorkbookTheme, b: WorkbookTheme): boolean =>
  a.name === b.name && a.colorScheme === b.colorScheme && a.fontScheme === b.fontScheme && a.major === b.major && a.minor === b.minor && sameColors(a.colors, b.colors)

/** Exactly the theme part older versions wrote whatever the colours on screen were. */
export const isOldDefault = (xml: string): boolean => xml.replace(/\s+/g, '') === THEME1_XML.replace(/\s+/g, '')

/** A theme part with nothing in it but what the model holds: written again from the model it is the same. */
export const isPlainTheme = (xml: string): boolean => xml.replace(/\s+/g, '') === themeToXml(themeFromXml(xml)).replace(/\s+/g, '')

/** `raw` (the file's part, or a plain one) with the colours and fonts of `theme`. */
export function themeToXml(theme: WorkbookTheme, raw = THEME1_XML): string {
  const was = themeFromXml(raw)
  if (sameTheme(was, theme)) return raw
  let xml = raw
  const p = /<((?:[\w.-]+:)?)clrScheme\b/.exec(xml)?.[1] ?? 'a:'
  if (was.name !== theme.name) xml = xml.replace(/(<(?:[\w.-]+:)?theme\b[^>]*?\sname=")[^"]*"/, (_m, a: string) => `${a}${escapeXml(theme.name)}"`)
  if (was.colorScheme !== theme.colorScheme || !sameColors(was.colors, theme.colors)) {
    const order: ThemeSlot[] = ['dk1', 'lt1', 'dk2', 'lt2', ...THEME_SLOTS.slice(4)]
    // Black and white stay the system's, as Excel writes them.
    const value = (s: ThemeSlot) => {
      const hex = theme.colors[s].slice(1).toUpperCase()
      return s === 'dk1' && hex === '000000' ? `<${p}sysClr val="windowText" lastClr="000000"/>` : s === 'lt1' && hex === 'FFFFFF' ? `<${p}sysClr val="window" lastClr="FFFFFF"/>` : `<${p}srgbClr val="${hex}"/>`
    }
    const scheme = `<${p}clrScheme name="${escapeXml(theme.colorScheme)}">${order.map((s) => `<${p}${s}>${value(s)}</${p}${s}>`).join('')}</${p}clrScheme>`
    xml = xml.replace(/<((?:[\w.-]+:)?)clrScheme\b[\s\S]*?<\/\1clrScheme>/, () => scheme)
  }
  if (was.fontScheme !== theme.fontScheme) xml = xml.replace(/(<(?:[\w.-]+:)?fontScheme\b[^>]*?\sname=")[^"]*"/, (_m, a: string) => `${a}${escapeXml(theme.fontScheme)}"`)
  for (const [tag, now, old] of [['majorFont', theme.major, was.major], ['minorFont', theme.minor, was.minor]]) {
    if (now !== old) xml = xml.replace(new RegExp(`(<(?:[\\w.-]+:)?${tag}\\b[^>]*>[\\s\\S]*?)<((?:[\\w.-]+:)?)latin\\b[^>]*/>`), (_m, head: string, q: string) => `${head}<${q}latin typeface="${escapeXml(now)}"/>`)
  }
  return xml
}

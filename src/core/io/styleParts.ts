/** Reads formatting XML (fonts, fills, borders, rich text runs, named styles) into the model. */
import type { AlignmentStyle, BorderEdge, BorderStyle, CellStyle, FillStyle, FontStyle, GradientStop, WorkbookProps } from '../model/types'
import { DEFAULT_THEME, THEME_SLOTS, themeRef, tintColor, type WorkbookTheme } from '../model/theme'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, serialize, type El } from './preserve/xml'
import { elements } from './ooxml'
import { runText } from './fast/xmlText'
import { decodeXString } from './strings'
import type { RichRun } from '../model/types'
import { withRuns } from '../model/richText'
import type { Workbook } from '../model/workbook'

/** The palette of indexed colours. */
export const INDEXED = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCCC 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ')

export interface RawColor { argb?: string; theme?: number; tint?: number; indexed?: number; auto?: boolean }

/** A colour of a file as a colour of the model: theme colours stay theme colours. */
export function modelColor(c: RawColor | undefined | null): string | undefined {
  if (!c) return undefined
  if (c.argb === undefined && c.theme !== undefined) {
    const slot = THEME_SLOTS[c.theme]
    if (slot) return themeRef(slot, c.tint)
  }
  const hex = c.argb?.slice(-6) ?? INDEXED[c.indexed ?? -1] ?? (c.indexed === 64 || c.auto ? '000000' : undefined)
  return hex === undefined ? undefined : c.tint ? tintColor(`#${hex}`, c.tint) : `#${hex}`
}
/** The same from the attributes of a colour element. */
export const attrColor = (a: Record<string, string | undefined> | undefined): string | undefined => a && modelColor({
  argb: a.rgb, theme: a.theme === undefined ? undefined : Number(a.theme), tint: a.tint ? Number(a.tint) : undefined,
  indexed: a.indexed === undefined ? undefined : Number(a.indexed), auto: a.auto === '1' || a.auto === 'true'
})

/** What formatting is read against: the file's theme and the font of unformatted cells. */
export interface StyleBase { theme: WorkbookTheme; font: WorkbookProps['defaultFont'] }
export const NO_BASE: StyleBase = { theme: DEFAULT_THEME, font: { name: '', size: 0 } }

/**
 * Files repeat the whole font in every format. In the model a font says only what differs from the
 * workbook's default font, and uses the theme's font where the file does.
 */
export function modelFont(f: FontStyle & { scheme?: string }, base: StyleBase): FontStyle {
  const { name, scheme, size, color, ...rest } = f, d = base.font
  const role = (scheme === 'minor' || scheme === 'major') && (name === undefined || name === base.theme[scheme]) ? scheme : undefined
  const isDefault = role ? role === d.scheme : name === d.name && !d.scheme
  return {
    ...(isDefault ? {} : role ? { scheme: role } : { name }),
    ...(size === d.size ? {} : { size }), ...rest, ...(color !== undefined && color === d.color ? {} : { color })
  }
}

/** <font> or the <rPr> of a run. */
export function readFont(el: El, base: StyleBase): FontStyle {
  const val = (tag: string) => attr(kid(el, tag), 'val')
  const flag = (tag: string) => { const k = kid(el, tag); return k ? !/^(0|false)$/.test(attr(k, 'val') ?? '1') || undefined : undefined }
  const u = kid(el, 'u'), size = val('sz'), vert = val('vertAlign')
  const underline = u ? (attr(u, 'val') ?? 'single') : 'none'
  const f: FontStyle & { scheme?: string } = {
    name: val('name') ?? val('rFont'), scheme: val('scheme') as 'minor' | undefined, size: size === undefined ? undefined : Number(size),
    bold: flag('b'), italic: flag('i'), strike: flag('strike'), color: attrColor(kid(el, 'color')?.attrs),
    ...(underline !== 'none' ? { underline: underline as FontStyle['underline'] } : {}),
    ...(vert === 'superscript' || vert === 'subscript' ? { vertAlign: vert } : {})
  }
  return Object.fromEntries(Object.entries(modelFont(f, base)).filter(([, v]) => v !== undefined))
}

export function readGradient(g: El): FillStyle | undefined {
  const stops: GradientStop[] = kidsNamed(g, 'stop').map((s) => ({ position: Number(attr(s, 'position') ?? 0), color: attrColor(kid(s, 'color')?.attrs) ?? '#000000' }))
  if (!stops.length) return undefined
  const n = (k: string) => { const v = Number(attr(g, k) ?? 0); return v ? { [k]: v } : {} }
  return { gradient: attr(g, 'type') === 'path' ? { type: 'path', ...n('left'), ...n('right'), ...n('top'), ...n('bottom'), stops } : { type: 'linear', ...n('degree'), stops } }
}

export function readFill(el: El): FillStyle | undefined {
  const g = kid(el, 'gradientFill'), p = kid(el, 'patternFill')
  if (g) return readGradient(g)
  if (!p) return undefined
  const pattern = attr(p, 'patternType') ?? 'none'
  if (pattern === 'none') return undefined
  return cellFill({ color: attrColor(kid(p, 'fgColor')?.attrs), pattern, patternColor: attrColor(kid(p, 'bgColor')?.attrs) })
}
/** The second colour of a solid fill is never seen; Excel writes an automatic one into every such fill. */
export const cellFill = (f: FillStyle): FillStyle => {
  const { patternColor, ...rest } = f
  return f.color !== undefined && (f.pattern ?? 'solid') === 'solid' || patternColor === undefined ? rest : f
}

export function readBorder(el: El): CellStyle['border'] | undefined {
  const out: NonNullable<CellStyle['border']> = {}
  for (const k of ['top', 'right', 'bottom', 'left', 'diagonal'] as const) {
    const e = kid(el, k) ?? (k === 'left' ? kid(el, 'start') : k === 'right' ? kid(el, 'end') : undefined), style = attr(e, 'style')
    if (!style || style === 'none') continue
    const color = attrColor(kid(e, 'color')?.attrs)
    out[k] = { style: style as BorderStyle, ...(color ? { color } : {}) } satisfies BorderEdge
  }
  if (out.diagonal) Object.assign(out, diagonalFlags(attr(el, 'diagonalUp'), attr(el, 'diagonalDown')))
  return Object.keys(out).length ? out : undefined
}
const on = (v: unknown) => v === true || v === '1' || v === 'true'
export const diagonalFlags = (up: unknown, down: unknown): { diagonalUp?: true; diagonalDown?: true } => ({ ...(on(up) && on(down) ? { diagonalUp: true } : {}), ...(on(down) ? { diagonalDown: true } : {}) })

export function readAlignment(el: El): AlignmentStyle | undefined {
  const a = (k: string) => attr(el, k), flag = (k: string) => (on(a(k)) ? { [k]: true } : {})
  const vertical = a('vertical'), rotation = Number(a('textRotation') ?? 0)
  const out = {
    ...(a('horizontal') ? { horizontal: a('horizontal') } : {}), ...(vertical ? { vertical: vertical === 'center' ? 'middle' : vertical } : {}),
    ...flag('wrapText'), ...flag('shrinkToFit'), ...(Number(a('indent') ?? 0) ? { indent: Number(a('indent')) } : {}),
    ...(rotation ? { textRotation: rotation === 255 || rotation <= 90 ? rotation : 90 - rotation } : {})
  } as AlignmentStyle
  return Object.keys(out).length ? out : undefined
}

// ---- rich text ----------------------------------------------------------------------------------

const KNOWN_RUN = new Set(['rFont', 'name', 'scheme', 'sz', 'b', 'i', 'u', 'strike', 'color', 'vertAlign', 'family'])

/** The content of an <si> / <is> with runs. Undefined when it does not add up to `text`. */
export function readRuns(xml: string, text: string, base: StyleBase): { runs: RichRun[]; phonetic?: string } | undefined {
  const root = parseEl(`<is>${xml}</is>`)
  const runs: RichRun[] = []
  let all = ''
  for (const r of elementsOf(root)) {
    const tag = local(r.name)
    if (tag === 't') all += decodeXString(runText(serialize(r)))
    if (tag !== 'r') continue
    const pr = kid(r, 'rPr'), extra = elementsOf(pr).filter((k) => !KNOWN_RUN.has(local(k.name))).map(serialize).join('')
    runs.push({ at: all.length, ...(pr ? { font: readFont(pr, base) } : {}), ...(extra ? { extra } : {}) })
    all += decodeXString(runText(kidsNamed(r, 't').map(serialize).join('')))
  }
  if (all !== text) return undefined
  // Phonetic settings point at a font of the old style sheet; the default font always exists.
  const phonetic = elementsOf(root).filter((k) => local(k.name) === 'rPh' || local(k.name) === 'phoneticPr').map(serialize).join('').replace(/(<phoneticPr\b[^>]*?\bfontId=")[^"]*"/g, '$10"')
  return { runs, ...(phonetic ? { phonetic } : {}) }
}

/** The id of `styleId` with the runs in `xml` (content of <si> or <is>) for `text`; unreadable runs leave the text plain. */
export function richStyleId(wb: Workbook, styleId: number, text: string, xml: string, base: StyleBase): number {
  let r: ReturnType<typeof readRuns>
  try { r = readRuns(xml, text, base) } catch { return styleId }
  return r ? wb.styles.intern(withRuns(wb.styles.get(styleId), text, r.runs, r.phonetic)) : styleId
}

/** The font of unformatted cells: that of entry 0 of the cell formats. */
export function defaultFontFrom(stylesXml: string, theme: WorkbookTheme): WorkbookProps['defaultFont'] {
  const at = Number(elements(elements(stylesXml, 'cellXfs')[0]?.body ?? '', 'xf')[0]?.attrs.fontId ?? 0), fonts = elements(elements(stylesXml, 'fonts')[0]?.body ?? '', 'font')
  const src = (fonts[at] ?? fonts[0])?.source
  if (!src) return { name: 'Calibri', size: 11 }
  const f = readFont(parseEl(src), { theme, font: { name: '', size: 0 } })
  return { name: f.name ?? (f.scheme ? theme[f.scheme] : 'Calibri'), size: f.size ?? 11, ...(f.scheme ? { scheme: f.scheme } : {}), ...(isAutoInk(f.color) ? { color: f.color } : {}) }
}
/** The usual dark text colour; another one is formatting of the Normal style (preserve/styles.ts cellStyles). */
const isAutoInk = (c: string | undefined): boolean => c === 'theme:dk1' || c?.toUpperCase() === '#000000'

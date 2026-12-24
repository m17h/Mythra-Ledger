/**
 * Formatting beyond the model: character sets, outlined text, indexed colours, reading order, unknown
 * attributes. It travels inside CellStyle (`native`), so sorting, copying, undo, AutoRecover's journal
 * and the document host carry it without knowing about it.
 */
import type { CellStyle, NamedStyle, NativePart, NativeStyle, StylePart, WorkbookProps } from '../../model/types'
import type { DeepReadonly } from '../../model/styles'
import { builtinStyle, overDefaultFont, partKey, STYLE_PARTS } from '../../model/cellStyles'
import type { PreservedStyles } from './types'
import { readBag, XF_EXT, xfComplement, type FeatureBag } from '../featureBag'
import { BUILTIN_FORMATS } from '../../format'
import { unescapeXml, unprefixMain } from '../ooxml'
import { decodeXString } from '../strings'
import { readAlignment, readBorder, readFill, readFont, type StyleBase } from '../styleParts'
import { alignmentXml, borderXml, fillXml, fontXml, fullFont, hasBorder, hasFont, normalFontXml } from '../save/styleXml'
import { COLORS, elementsOf, kid, kidsNamed, local, mergeFormat, parseEl, serialize, sliceKids, type El } from './xml'

type Style = DeepReadonly<CellStyle>

// ---- writing: the file's version of each part, unless it was changed ----------------------------

const memo = new Map<string, string>()

/** merge3 on XML text; a changed colour replaces the old one (never theme + rgb in one element). */
function merged(native: Readonly<NativePart> | undefined, now: string): string {
  if (!native || !now) return now
  const { raw, was } = native
  if (was === now) return raw
  const key = `${raw}\n${was}\n${now}`
  let out = memo.get(key)
  if (out === undefined) {
    try { out = serialize(mergeFormat(parseEl(raw), parseEl(was), parseEl(now))) } catch { out = now }
    if (memo.size > 5000) memo.clear()
    memo.set(key, out)
  }
  return out
}

/** A new font name makes the old one's theme role, family and character set wrong. */
function withFontName(xml: string, native: Readonly<NativePart> | undefined, now: string): string {
  if (!native || native.was === now) return xml
  const name = (x: string) => /<name val="([^"]*)"/.exec(x)?.[1]
  return name(native.was) === name(now) ? xml : xml.replace(/<(scheme|family|charset)\b[^>]*\/>/g, '')
}

export const fontOf = (s: Style, now: string): string => withFontName(merged(s.native?.font, now), s.native?.font, now)
export function fillOf(s: Style, now: string): string {
  const n = s.native?.fill
  return n && n.was !== now && !n.raw.includes('patternFill') ? now : merged(n, now)
}
export const borderOf = (s: Style, now: string): string => merged(s.native?.border, now)
export function alignmentOf(s: Style, now: string): string {
  const n = s.native?.align
  if (!n) return now
  const empty = '<alignment/>'
  const out = merged({ raw: n.raw, was: n.was || empty }, now || empty)
  return out === empty ? '' : out
}
/** `checkbox`: the complement of the feature property bag that means one. */
export function extensionOf(s: Style, checkbox = 0): { attrs: string; numFmtId: number; ext: string } {
  const ext = `${s.checkbox ? xfComplement(checkbox) : ''}${s.checkbox && s.native?.ext?.includes(XF_EXT) ? '' : s.native?.ext ?? ''}`
  return { attrs: s.native?.xf ? ` ${s.native.xf}` : '', numFmtId: s.native?.numFmtId ?? 0, ext: ext && `<extLst>${ext}</extLst>` }
}
export function defaultFontOf(now: string, keep: PreservedStyles | undefined): string {
  return keep?.font && keep.font.was === now ? keep.font.raw : now
}

// ---- reading ------------------------------------------------------------------------------------

/** A colour our writer reproduces: RGB, a theme colour, or "automatic" (which it writes as black). */
const plainColor = (c: El): boolean => c.attrs.theme !== undefined
  ? Number(c.attrs.theme) < 12 && Object.keys(c.attrs).every((k) => k === 'theme' || k === 'tint')
  : Object.entries(c.attrs).every(([k, v]) => k === 'rgb' || (k === 'indexed' && v === '64') || k === 'auto')
const plainColors = (el: El): boolean => elementsOf(el).every((k) => (COLORS.has(local(k.name)) ? plainColor(k) : plainColors(k)))
const FONT_TAGS = new Set(['b', 'i', 'u', 'strike', 'vertAlign', 'sz', 'name', 'family', 'color', 'scheme'])

const plainFont = (el: El) => plainColors(el) && elementsOf(el).every((k) => FONT_TAGS.has(local(k.name)))
const plainFill = (el: El) => {
  const p = kid(el, 'patternFill'), g = kid(el, 'gradientFill')
  if (g) return elementsOf(g).every((s) => elementsOf(s).every(plainColor))
  if (!p) return false
  // Excel puts <bgColor indexed="64"/> or 65 into every solid fill, where it means nothing.
  const solid = p.attrs.patternType === 'solid' && !!kid(p, 'fgColor')
  return elementsOf(p).every((k) => plainColor(k) || (solid && local(k.name) === 'bgColor'))
}
const EDGES = new Set(['left', 'right', 'top', 'bottom', 'diagonal'])
const plainBorder = (el: El) => plainColors(el) && Object.entries(el.attrs).every(([k, v]) => k === 'diagonalUp' || k === 'diagonalDown' || v === '0') &&
  elementsOf(el).every((k) => EDGES.has(local(k.name)) || !Object.keys(k.attrs).length)
const ALIGN_MODEL = new Set(['horizontal', 'vertical', 'wrapText', 'shrinkToFit', 'indent', 'textRotation'])
const KNOWN_FORMAT = (id: number, custom: Set<number>) => id === 0 || custom.has(id) || BUILTIN_FORMATS[id] !== undefined

const APPLY: Record<StylePart, string> = { number: 'applyNumberFormat', alignment: 'applyAlignment', font: 'applyFont', border: 'applyBorder', fill: 'applyFill', protection: 'applyProtection' }

/** What new tables and PivotTables look like in a workbook nobody changed that in. */
const PLAIN_DEFAULTS = [['defaultTableStyle', 'TableStyleMedium2'], ['defaultPivotStyle', 'PivotStyleLight16']] as const

/** The parts of styles.xml this layer looks at, split up once. */
export class StyleSource {
  private root: Record<string, string> = {}
  private lists = new Map<string, string>()
  private items = new Map<string, string[]>()

  readonly bag: FeatureBag | undefined

  constructor(stylesXml: string, bagXml = '') {
    this.bag = readBag(bagXml)
    if (!stylesXml) return
    const s = sliceKids(unprefixMain(stylesXml))
    for (const [k, v] of Object.entries(s.open.attrs)) if (k !== 'xmlns') this.root[k] = v
    for (const k of s.kids) this.lists.set(k.tag, k.xml)
  }
  /** For a style sheet that may be broken: preserving nothing beats failing the open. */
  static of(stylesXml: string, bagXml?: string): StyleSource {
    try { return new StyleSource(stylesXml, bagXml) } catch { return new StyleSource('') }
  }

  /** Source text of every entry of a list (fonts, fills, cellXfs …). */
  list(tag: string): string[] {
    let l = this.items.get(tag)
    if (!l) { const xml = this.lists.get(tag); this.items.set(tag, (l = xml ? sliceKids(xml).kids.map((k) => k.xml) : [])) }
    return l
  }
  customFormats(): Map<number, string> {
    return new Map(this.list('numFmts').map((x) => { const e = parseEl(x); return [Number(e.attrs.numFmtId), unescapeXml(e.attrs.formatCode ?? '')] }))
  }

  /** Quick look: could any cell format hold more than the library that reads the file tells? */
  special(): boolean {
    const odd = (tag: string, plain: (el: El) => boolean) => this.list(tag).some((xml) => { try { return !plain(parseEl(xml)) } catch { return false } })
    return odd('fonts', plainFont) || odd('fills', plainFill) || odd('borders', plainBorder) || this.list('fills').some((xml) => xml.includes('gradientFill')) ||
      this.list('cellXfs').some((xml) => /\b(quotePrefix|pivotButton|readingOrder|relativeIndent|justifyLastLine)=/.test(xml) || /\bxfId="[1-9]/.test(xml) || xml.includes('extLst')) ||
      this.list('cellXfs').some((xml) => !KNOWN_FORMAT(Number(/\bnumFmtId="(\d+)"/.exec(xml)?.[1] ?? 0), new Set(this.customFormats().keys())))
  }

  /** Per cellXfs entry: what the library does not tell although the model has it (gradients, the name of the cell style). */
  extras(): (Pick<CellStyle, 'fill' | 'named' | 'checkbox'> | undefined)[] {
    const names = this.styleNames(), fills = this.list('fills')
    return this.list('cellXfs').map((xml) => {
      const a = sliceKids(xml).open.attrs, named = names.get(Number(a.xfId ?? 0)), src = fills[Number(a.fillId ?? 0)]
      const fill = src?.includes('gradientFill') ? readFill(parseEl(src)) : undefined
      const checkbox = this.isCheckbox(xml)
      return named !== undefined || fill || checkbox ? { ...(checkbox ? { checkbox } : {}), ...(named === undefined ? {} : { named }), ...(fill ? { fill } : {}) } : undefined
    })
  }
  /** Does an <xf> show TRUE and FALSE as a checkbox? */
  private isCheckbox(xf: string): true | undefined {
    const i = this.bag?.checkbox === undefined ? undefined : /<[\w.-]*:?xfComplement\b[^>]*\bi="(\d+)"/.exec(xf)?.[1]
    return i !== undefined && Number(i) === this.bag!.checkbox ? true : undefined
  }
  /** cellStyleXfs index -> name, without Normal. */
  private styleNames(): Map<number, string> {
    const out = new Map<number, string>()
    for (const xml of this.list('cellStyles')) {
      const a = parseEl(xml).attrs, xf = Number(a.xfId ?? 0)
      if (a.name !== undefined && a.builtinId !== '0' && !out.has(xf)) out.set(xf, decodeXString(unescapeXml(a.name)))
    }
    return out
  }

  /** The look of cells without a style, when it is more than the default font (see StyleTable.setNormal). */
  normal(base: StyleBase): CellStyle | undefined {
    return this.cellStyles(base).find((s) => s.builtinId === 0)?.style
  }

  /** The named cell styles of the file. */
  cellStyles(base: StyleBase): NamedStyle[] {
    const xfs = this.list('cellStyleXfs'), formats = this.customFormats(), out: NamedStyle[] = [], seen = new Set<string>()
    const list = (tag: string, id: string | undefined) => { const xml = this.list(tag)[Number(id ?? 0)]; return xml ? parseEl(xml) : undefined }
    const listed = this.list('cellStyles'), entries = listed.some((x) => /\bbuiltinId="0"/.test(x)) ? listed : ['<cellStyle name="Normal" xfId="0" builtinId="0"/>', ...listed]
    for (const xml of entries) {
      const a = parseEl(xml).attrs, name = decodeXString(unescapeXml(a.name ?? '')), isNormal = a.builtinId === '0'
      // Cells without a style show cellXfs entry 0, whatever stands in the style's own entry.
      const src = (isNormal ? this.list('cellXfs')[0] : undefined) ?? xfs[Number(a.xfId ?? 0)]
      if (!name || !src || seen.has(name.toLowerCase())) continue
      seen.add(name.toLowerCase())
      const xf = parseEl(src), x = xf.attrs, off = (k: string) => x[k] === '0' || x[k] === 'false'
      const parts = isNormal ? STYLE_PARTS : STYLE_PARTS.filter((p) => !off(APPLY[p]))
      const font = list('fonts', x.fontId), border = list('borders', x.borderId), fill = list('fills', x.fillId), al = kid(xf, 'alignment'), pr = kid(xf, 'protection')
      const id = Number(x.numFmtId ?? 0), code = formats.get(id) ?? BUILTIN_FORMATS[id]
      const native: NativeStyle = {}
      const style: CellStyle = {}
      const put = <K extends keyof CellStyle>(k: K, v: CellStyle[K] | undefined) => { if (v !== undefined && (typeof v !== 'object' || Object.keys(v as object).length)) style[k] = v }
      if (isNormal && font) put('font', overDefaultFont(readFont(font, base), base.font))
      else if (parts.includes('font') && font) { put('font', readFont(font, base)); if (style.font && !plainFont(font)) native.font = { raw: serialize(font), was: fontXml(fullFont(style.font, { theme: base.theme, defaultFont: base.font })) } }
      if (parts.includes('fill') && fill) { put('fill', readFill(fill)); if (style.fill && !plainFill(fill)) native.fill = { raw: serialize(fill), was: fillXml(style.fill) } }
      if (parts.includes('border') && border) { put('border', readBorder(border)); if (style.border && !plainBorder(border)) native.border = { raw: serialize(border), was: borderXml(style.border) } }
      if (parts.includes('number') && id) { if (code) put('numberFormat', code); else native.numFmtId = id }
      if (parts.includes('alignment') && al) { put('alignment', readAlignment(al)); if (Object.keys(al.attrs).some((k) => !ALIGN_MODEL.has(k))) native.align = { raw: serialize(al), was: style.alignment ? alignmentXml(style.alignment) : '' } }
      if (parts.includes('protection') && pr) put('protection', Object.fromEntries(['locked', 'hidden'].flatMap((k) => (pr.attrs[k] === undefined ? [] : [[k, pr.attrs[k] === '1' || pr.attrs[k] === 'true']]))))
      if (Object.keys(native).length && !isNormal) style.native = native
      if (isNormal && style.fill?.pattern === 'none') delete style.fill
      const flag = (k: string) => a[k] === '1' || a[k] === 'true'
      out.push({ name, style, parts, ...(a.builtinId === undefined ? {} : { builtinId: Number(a.builtinId) }), ...(a.iLevel === undefined ? {} : { iLevel: Number(a.iLevel) }), ...(flag('customBuiltin') ? { custom: true } : {}), ...(flag('hidden') ? { hidden: true } : {}) })
    }
    // A built-in style that is as Excel has it needs no entry.
    const props = { theme: base.theme, defaultFont: base.font }
    return out.filter((s) => {
      const b = s.builtinId !== undefined && !s.hidden && !s.style.native && s.iLevel === undefined ? builtinStyle(s.name) : undefined
      return !b || b.builtinId !== s.builtinId || s.custom || STYLE_PARTS.some((p) => s.parts.includes(p) !== b.parts.includes(p) || partKey(s.style, p, props) !== partKey(b.style, p, props))
    })
  }

  /**
   * NativeStyle per cellXfs entry (undefined: our writer loses nothing). `model` is what the
   * importer made of the entry.
   */
  natives(model: (xf: number) => Style, base: StyleBase): (NativeStyle | undefined)[] {
    const parts = { font: this.list('fonts'), fill: this.list('fills'), border: this.list('borders') }
    const seen = new Map<string, string | null>()
    /** The part's XML when it holds more than the model does. */
    const special = (tag: keyof typeof parts, id: number, plain: (el: El) => boolean): string | null => {
      const key = tag + id
      let v = seen.get(key)
      if (v === undefined) {
        const xml = parts[tag][id]
        try { const el = xml ? parseEl(xml) : null; v = el && !plain(el) ? serialize(el) : null } catch { v = null }
        seen.set(key, v)
      }
      return v
    }
    const custom = new Set(this.customFormats().keys())
    return this.list('cellXfs').map((xml, i) => {
      if (!i) return undefined // the default format has its own rules (defaultFontOf)
      const xf = parseEl(xml), a = xf.attrs, s = model(i), n: NativeStyle = {}
      const num = (k: string) => Number(a[k] ?? 0) || 0
      if (hasFont(s)) { const raw = special('font', num('fontId'), plainFont); if (raw) n.font = { raw, was: fontXml(fullFont(s.font!, { theme: base.theme, defaultFont: base.font })) } }
      if (num('fillId') && s.fill) { const raw = special('fill', num('fillId'), plainFill); if (raw) n.fill = { raw, was: fillXml(s.fill) } }
      if (num('borderId') && hasBorder(s)) { const raw = special('border', num('borderId'), plainBorder); if (raw) n.border = { raw, was: borderXml(s.border!) } }
      const al = kid(xf, 'alignment')
      if (al && Object.keys(al.attrs).some((k) => !ALIGN_MODEL.has(k))) n.align = { raw: serialize(al), was: s.alignment ? alignmentXml(s.alignment) : '' }
      const extra = ['quotePrefix', 'pivotButton'].filter((k) => a[k] === '1' || a[k] === 'true').map((k) => `${k}="1"`)
      if (extra.length) n.xf = extra.join(' ')
      const ext = elementsOf(kid(xf, 'extLst')).filter((e) => e.attrs.uri !== XF_EXT || (this.bag && !this.isCheckbox(xml))).map(serialize).join('')
      if (ext) n.ext = ext
      if (!KNOWN_FORMAT(num('numFmtId'), custom)) n.numFmtId = num('numFmtId')
      return Object.keys(n).length ? n : undefined
    })
  }

  /** Workbook-wide style content: named styles, dxfs for preserved parts, table styles, palettes. */
  preserved(props: Pick<WorkbookProps, 'theme' | 'defaultFont' | 'cellStyles'>): PreservedStyles | undefined {
    if (!this.lists.size) return undefined
    const out: PreservedStyles = { root: this.root, dxfs: this.list('dxfs') }
    const fonts = this.list('fonts'), own = fonts[Number(/\bfontId="(\d+)"/.exec(this.list('cellXfs')[0] ?? '')?.[1] ?? 0)] ?? fonts[0], first = own && parseEl(own)
    if (first && !plainFont(first)) out.font = { raw: serialize(first), was: normalFontXml(props) }
    const table = this.lists.get('tableStyles')
    if (table && (kidsNamed(parseEl(table), 'tableStyle').length || !PLAIN_DEFAULTS.every(([k, v]) => { const own = new RegExp(`\\b${k}="([^"]*)"`).exec(table)?.[1]; return own === undefined || own === v }))) out.tableStyles = table
    out.colors = this.lists.get('colors')
    out.ext = this.lists.get('extLst')
    if (this.bag && !this.bag.plain) out.bag = this.bag
    return out.bag || out.font || out.dxfs.length || out.tableStyles || out.colors || out.ext ? out : undefined
  }
}

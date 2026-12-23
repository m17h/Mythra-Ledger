/**
 * Formatting beyond the model: theme / tint / indexed colours, gradients, font schemes, named cell
 * styles, rich text. It travels inside CellStyle (`native`, `rich`), so sorting, copying, undo,
 * AutoRecover's journal and the document host carry it without knowing about it.
 *
 * A later real model (themes, gradients, rich-text editing) replaces this by reading the same XML
 * into fields and no longer setting the matching `native` part.
 */
import type { CellStyle, NativePart, NativeStyle } from '../../model/types'
import type { DeepReadonly } from '../../model/styles'
import type { Workbook } from '../../model/workbook'
import type { PreservedStyles, RichVariant } from './types'
import { BUILTIN_FORMATS } from '../../format'
import { unescapeXml, unprefixMain } from '../ooxml'
import { alignmentXml, borderXml, defaultFontXml, fillXml, fontXml, hasBorder, hasFont } from '../save/styleXml'
import type { RichTexts } from './richTexts'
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
export function extensionOf(s: Style, keep: PreservedStyles | undefined): { attrs: string; xfId: number; numFmtId: number } {
  const n = s.native, base = n?.base ?? 0
  return { attrs: n?.xf ? ` ${n.xf}` : '', xfId: keep && base < keep.styleXfs.length ? base : 0, numFmtId: n?.numFmtId ?? 0 }
}
export function defaultFontOf(now: string, keep: PreservedStyles | undefined): string {
  return keep?.font && keep.font.was === now ? keep.font.raw : now
}

// ---- reading ------------------------------------------------------------------------------------

/** A colour our writer reproduces: plain RGB, or "automatic" (which it writes as black). */
const plainColor = (c: El): boolean => Object.entries(c.attrs).every(([k, v]) => k === 'rgb' || (k === 'indexed' && v === '64') || k === 'auto')
const plainColors = (el: El): boolean => elementsOf(el).every((k) => (COLORS.has(local(k.name)) ? plainColor(k) : plainColors(k)))
const FONT_TAGS = new Set(['b', 'i', 'u', 'strike', 'vertAlign', 'sz', 'name', 'family', 'color'])

const plainFont = (el: El) => plainColors(el) && elementsOf(el).every((k) => FONT_TAGS.has(local(k.name)))
const plainFill = (el: El) => {
  const p = kid(el, 'patternFill')
  if (!p) return false
  // Excel puts <bgColor indexed="64"/> into every solid fill.
  return elementsOf(p).every((k) => plainColor(k))
}
const EDGES = new Set(['left', 'right', 'top', 'bottom', 'diagonal'])
const plainBorder = (el: El) => plainColors(el) && Object.entries(el.attrs).every(([k, v]) => k === 'diagonalUp' || v === '0') &&
  elementsOf(el).every((k) => EDGES.has(local(k.name)) || !Object.keys(k.attrs).length)
const ALIGN_MODEL = new Set(['horizontal', 'vertical', 'wrapText', 'shrinkToFit', 'indent', 'textRotation'])
const KNOWN_FORMAT = (id: number, custom: Set<number>) => id === 0 || custom.has(id) || BUILTIN_FORMATS[id] !== undefined

/** The parts of styles.xml this layer looks at, split up once. */
export class StyleSource {
  private root: Record<string, string> = {}
  private lists = new Map<string, string>()
  private items = new Map<string, string[]>()

  constructor(stylesXml: string) {
    if (!stylesXml) return
    const s = sliceKids(unprefixMain(stylesXml))
    for (const [k, v] of Object.entries(s.open.attrs)) if (k !== 'xmlns') this.root[k] = v
    for (const k of s.kids) this.lists.set(k.tag, k.xml)
  }
  /** For a style sheet that may be broken: preserving nothing beats failing the open. */
  static of(stylesXml: string): StyleSource {
    try { return new StyleSource(stylesXml) } catch { return new StyleSource('') }
  }

  /** Source text of every entry of a list (fonts, fills, cellXfs …). */
  list(tag: string): string[] {
    let l = this.items.get(tag)
    if (!l) { const xml = this.lists.get(tag); this.items.set(tag, (l = xml ? sliceKids(xml).kids.map((k) => k.xml) : [])) }
    return l
  }
  private customFormats(): Map<number, string> {
    return new Map(this.list('numFmts').map((x) => { const e = parseEl(x); return [Number(e.attrs.numFmtId), unescapeXml(e.attrs.formatCode ?? '')] }))
  }

  /** Quick look: could any cell format hold more than the model does? */
  special(): boolean {
    const odd = (tag: string, plain: (el: El) => boolean) => this.list(tag).some((xml) => { try { return !plain(parseEl(xml)) } catch { return false } })
    return odd('fonts', plainFont) || odd('fills', plainFill) || odd('borders', plainBorder) ||
      this.list('cellXfs').some((xml) => /\b(quotePrefix|pivotButton|readingOrder|relativeIndent|justifyLastLine)=/.test(xml) || /\bxfId="[1-9]/.test(xml)) ||
      this.list('cellXfs').some((xml) => !KNOWN_FORMAT(Number(/\bnumFmtId="(\d+)"/.exec(xml)?.[1] ?? 0), new Set(this.customFormats().keys())))
  }

  /**
   * NativeStyle per cellXfs entry (undefined: our writer loses nothing). `model` is what the
   * importer made of the entry.
   */
  natives(model: (xf: number) => Style): (NativeStyle | undefined)[] {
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
      if (hasFont(s)) { const raw = special('font', num('fontId'), plainFont); if (raw) n.font = { raw, was: fontXml(s.font!) } }
      if (num('fillId') && s.fill) { const raw = special('fill', num('fillId'), plainFill); if (raw) n.fill = { raw, was: fillXml(s.fill) } }
      if (num('borderId') && hasBorder(s)) { const raw = special('border', num('borderId'), plainBorder); if (raw) n.border = { raw, was: borderXml(s.border!) } }
      const al = kid(xf, 'alignment')
      if (al && Object.keys(al.attrs).some((k) => !ALIGN_MODEL.has(k))) n.align = { raw: serialize(al), was: s.alignment ? alignmentXml(s.alignment) : '' }
      const extra = ['quotePrefix', 'pivotButton'].filter((k) => a[k] === '1' || a[k] === 'true').map((k) => `${k}="1"`)
      if (extra.length) n.xf = extra.join(' ')
      if (num('xfId')) n.base = num('xfId')
      if (!KNOWN_FORMAT(num('numFmtId'), custom)) n.numFmtId = num('numFmtId')
      return Object.keys(n).length ? n : undefined
    })
  }

  /** Workbook-wide style content: named styles, dxfs for preserved parts, table styles, palettes. */
  preserved(defaultFont: { name: string; size: number }): PreservedStyles | undefined {
    if (!this.lists.size) return undefined
    const formats = this.customFormats()
    const fonts = this.list('fonts'), fills = this.list('fills'), borders = this.list('borders')
    const out: PreservedStyles = { root: this.root, styleXfs: [], cellStyles: this.list('cellStyles'), dxfs: this.list('dxfs') }
    const first = fonts[0] && parseEl(fonts[0])
    if (first && !plainFont(first)) out.font = { raw: serialize(first), was: defaultFontXml(defaultFont) }
    for (const xml of this.list('cellStyleXfs')) {
      const el = parseEl(xml), { numFmtId = '0', fontId = '0', fillId = '0', borderId = '0', ...attrs } = el.attrs
      // Entry 0 of each list is what our writer puts there anyway.
      out.styleXfs.push({ attrs, font: fontId === '0' ? '' : fonts[Number(fontId)] ?? '', fill: Number(fillId) < 2 ? (fillId === '1' ? fills[1] ?? '' : '') : fills[Number(fillId)] ?? '', border: borderId === '0' ? '' : borders[Number(borderId)] ?? '', format: formats.get(Number(numFmtId)) ?? (Number(numFmtId) || 0), kids: elementsOf(el).map(serialize).join('') })
    }
    const table = this.lists.get('tableStyles')
    if (table && kidsNamed(parseEl(table), 'tableStyle').length) out.tableStyles = table
    out.colors = this.lists.get('colors')
    out.ext = this.lists.get('extLst')
    return out.font || out.styleXfs.length > 1 || out.cellStyles.length > 1 || out.dxfs.length || out.tableStyles || out.colors || out.ext ? out : undefined
  }
}

// ---- rich text ----------------------------------------------------------------------------------

/** Remember the runs of a text and return its style with the mark that finds them again. */
export function markRich(wb: Workbook, store: Map<string, RichVariant[]>, styleId: number, text: string, xml: string): number {
  const style = wb.styles.get(styleId)
  const font = fontXml(style.font ?? {})
  // Phonetic settings point at a font of the old style sheet; the default font always exists.
  xml = xml.replace(/(<phoneticPr\b[^>]*?\bfontId=")[^"]*"/g, '$10"')
  let list = store.get(text)
  if (!list) store.set(text, (list = []))
  // The mark depends on the content only, so AutoRecover's journal fits a re-import of the file.
  let mark = (hash(xml + font) % 61) + 1
  while (list[mark] && (list[mark].xml !== xml || list[mark].font !== font)) mark++
  list[mark] = { xml, font }
  return wb.styles.intern({ ...(style as CellStyle), rich: mark })
}
function hash(s: string): number {
  let h = 2166136261
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619)
  return h >>> 0
}

export function richTexts(wb: Workbook): RichTexts | undefined {
  const store = wb.preserved?.rich
  if (!store?.size) return undefined
  const styles: RichTexts['styles'] = []
  wb.styles.all().forEach((s, id) => { if (s.rich) styles.push([id, s.rich, fontXml(s.font ?? {})]) })
  if (!styles.length) return undefined
  const texts: RichTexts['texts'] = []
  for (const [text, list] of store) list.forEach((v, mark) => { if (v) texts.push([text, mark, v.xml, v.font]) })
  return { texts, styles }
}

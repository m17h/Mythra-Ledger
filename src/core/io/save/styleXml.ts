/** xl/styles.xml from the model's style table (hand-written; used by leanPackage.ts). */
import type { Workbook } from '../../model/workbook'
import type { CellStyle, NamedStyle, StylePart, WorkbookProps } from '../../model/types'
import { builtinStyle, isNormal, NORMAL, partKey } from '../../model/cellStyles'
import { segments, type Runs } from '../../model/richText'
import { DEFAULT_THEME } from '../../model/theme'
import type { DeepReadonly } from '../../model/styles'
import type { PreservedStyles } from '../preserve/types'
import { BUILTIN_FORMATS } from '../../format'
import { colorAttrs } from '../colorXml'
import { escapeXml } from '../ooxml'
import { encodeXString } from '../strings'
import type { RichTexts } from './richTexts'
import { alignmentOf, borderOf, defaultFontOf, extensionOf, fillOf, fontOf } from '../preserve/styles'

export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

type Style = DeepReadonly<CellStyle>

const color = (tag: string, c: string | undefined) => (c ? `<${tag} ${colorAttrs(c)}/>` : '')

/** What a font is written against: the workbook's theme and default font. */
export type FontBase = Pick<WorkbookProps, 'theme' | 'defaultFont'>

/** Everything a font has. Files spell out what the model leaves to the default font. */
export function fullFont(f: NonNullable<Style['font']>, base: FontBase): NonNullable<Style['font']> {
  const d = base.defaultFont, theme = base.theme ?? DEFAULT_THEME
  const scheme = f.name === undefined ? f.scheme ?? d.scheme : undefined
  const color = f.color ?? d.color
  return { ...f, name: f.name ?? (f.scheme ? theme[f.scheme] : d.name), size: f.size ?? d.size, ...(scheme ? { scheme } : {}), ...(color ? { color } : {}) }
}

/** `tag` 'rPr': the properties of a text run, whose font name element has another name. */
export function fontXml(f: NonNullable<Style['font']>, differential = false, tag: 'font' | 'rPr' = 'font'): string {
  // In the order Excel writes.
  let x = `<${tag}>`
  const flag = (tag: string, v: boolean | undefined) => v === undefined ? '' : v ? `<${tag}/>` : differential ? `<${tag} val="0"/>` : ''
  x += flag('b', f.bold) + flag('i', f.italic) + flag('strike', f.strike)
  if (f.underline) x += f.underline === 'single' ? '<u/>' : `<u val="${f.underline}"/>`
  if (f.vertAlign) x += `<vertAlign val="${f.vertAlign}"/>`
  if (f.size !== undefined) x += `<sz val="${f.size}"/>`
  x += color('color', f.color)
  if (f.name) x += `<${tag === 'rPr' ? 'rFont' : 'name'} val="${escapeXml(f.name)}"/>`
  if (f.scheme && (f.name || differential)) x += `<scheme val="${f.scheme}"/>`
  return `${x}</${tag}>`
}
export function fillXml(f: NonNullable<Style['fill']>, dxf = false): string {
  if (f.gradient) {
    const g = f.gradient, n = (k: string, v: number | undefined) => (v ? ` ${k}="${v}"` : '')
    const attrs = g.type === 'path' ? ` type="path"${n('left', g.left)}${n('right', g.right)}${n('top', g.top)}${n('bottom', g.bottom)}` : n('degree', g.degree)
    return `<fill><gradientFill${attrs}>${g.stops.map((s) => `<stop position="${s.position}">${color('color', s.color)}</stop>`).join('')}</gradientFill></fill>`
  }
  const pattern = f.pattern ?? 'solid'
  // In differential formats Excel takes a solid fill's colour from bgColor; fgColor is kept for
  // readers that use the cell-fill convention.
  const bg = dxf && pattern === 'solid' ? f.patternColor ?? f.color : f.patternColor
  return `<fill><patternFill patternType="${escapeXml(pattern)}">${color('fgColor', f.color)}${color('bgColor', bg)}</patternFill></fill>`
}
export function borderXml(b: NonNullable<Style['border']>): string {
  const edge = (tag: string, e: { style: string; color?: string } | undefined) => (e?.style ? `<${tag} style="${e.style}">${color('color', e.color)}</${tag}>` : `<${tag}/>`)
  const down = b.diagonal?.style && b.diagonalDown, up = b.diagonal?.style && (b.diagonalUp || !down)
  return `<border${up ? ' diagonalUp="1"' : ''}${down ? ' diagonalDown="1"' : ''}>${edge('left', b.left)}${edge('right', b.right)}${edge('top', b.top)}${edge('bottom', b.bottom)}${edge('diagonal', b.diagonal)}</border>`
}
export function alignmentXml(a: NonNullable<Style['alignment']>, differential = false): string {
  let x = ''
  if (a.horizontal && (differential || a.horizontal !== 'general')) x += ` horizontal="${a.horizontal}"`
  if (a.vertical) x += ` vertical="${a.vertical === 'middle' ? 'center' : a.vertical}"`
  if (a.wrapText !== undefined && (differential || a.wrapText)) x += ` wrapText="${a.wrapText ? 1 : 0}"`
  if (a.shrinkToFit !== undefined && (differential || a.shrinkToFit)) x += ` shrinkToFit="${a.shrinkToFit ? 1 : 0}"`
  if (a.indent !== undefined && (differential || a.indent > 0)) x += ` indent="${Math.trunc(a.indent)}"`
  const tr = a.textRotation
  if (tr === 255) x += ' textRotation="255"'
  else if (tr !== undefined && (differential || tr !== 0) && tr >= -90 && tr <= 90) x += ` textRotation="${Math.round(tr) >= 0 ? Math.round(tr) : 90 - Math.round(tr)}"`
  return x ? `<alignment${x}/>` : ''
}
const protectionXml = (p: Style['protection']): string =>
  p && (p.locked !== undefined || p.hidden !== undefined) ? `<protection${p.locked !== undefined ? ` locked="${p.locked ? 1 : 0}"` : ''}${p.hidden !== undefined ? ` hidden="${p.hidden ? 1 : 0}"` : ''}/>` : ''

export const hasFont = (s: Style): boolean => !!s.font && Object.values(s.font).some(v => v !== undefined)
export const hasBorder = (s: Style): boolean => !!s.border && Object.values(s.border).some((e) => typeof e === 'object')
export const defaultFontXml = (f: WorkbookProps['defaultFont']): string => `<font><sz val="${f.size}"/>${color('color', f.color)}<name val="${escapeXml(f.name)}"/><family val="2"/>${f.scheme ? `<scheme val="${f.scheme}"/>` : ''}</font>`

/** Font 0: that of the Normal style. */
export const normalFontXml = (props: Pick<WorkbookProps, 'theme' | 'defaultFont' | 'cellStyles'>): string => {
  const own = props.cellStyles?.find(isNormal)?.style.font
  return own ? fontXml(fullFont(own as NonNullable<Style['font']>, props)) : defaultFontXml(props.defaultFont)
}

export const BUILTIN_IDS = new Map(Object.entries(BUILTIN_FORMATS).map(([id, code]) => [code, Number(id)]))

/** CT_Dxf order: font, numFmt, fill, alignment, border, protection, extLst. */
export function dxfXml(s: Style, customFmtId: (code: string) => number): string {
  let x = '<dxf>'
  if (hasFont(s)) x += fontXml(s.font!, true)
  if (s.numberFormat) {
    const id = BUILTIN_IDS.get(s.numberFormat) ?? customFmtId(s.numberFormat)
    x += `<numFmt numFmtId="${id}" formatCode="${escapeXml(s.numberFormat)}"/>`
  }
  if (s.fill) x += fillXml(s.fill, true)
  if (s.alignment) x += alignmentXml(s.alignment, true)
  if (hasBorder(s)) x += borderXml(s.border!)
  return x + protectionXml(s.protection) + '</dxf>'
}

class Pool {
  private index = new Map<string, number>()
  constructor(readonly list: string[]) {}
  add(xml: string): number {
    let i = this.index.get(xml)
    if (i === undefined) { i = this.list.length; this.list.push(xml); this.index.set(xml, i) }
    return i
  }
}

const block = (tag: string, items: string[]) => `<${tag} count="${items.length}">${items.join('')}</${tag}>`

const PART_FLAGS: [StylePart, string][] = [['number', 'applyNumberFormat'], ['font', 'applyFont'], ['fill', 'applyFill'], ['border', 'applyBorder'], ['alignment', 'applyAlignment'], ['protection', 'applyProtection']]

/** The named styles a file needs: Normal, those of the workbook, and built-in ones in use. */
function namedStyles(wb: Workbook): NamedStyle[] {
  const list = [...(wb.props.cellStyles ?? [])]
  const names = new Set(list.map((s) => s.name.toLowerCase()))
  for (const s of wb.styles.all()) {
    if (s.named === undefined || names.has(s.named.toLowerCase())) continue
    names.add(s.named.toLowerCase())
    const b = builtinStyle(s.named)
    if (b) list.push(b)
  }
  const normal = list.find(isNormal) ?? NORMAL
  return [normal, ...list.filter((s) => s !== normal && !isNormal(s))]
}

/**
 * Writes every interned style. Style id i is cellXfs index i, except in workbooks with rich text:
 * styles that differ only in the runs of a text share one entry (`xf` maps ids).
 */
export class StyleSheetWriter {
  private fonts: Pool
  /** The default font without what Normal adds to it. */
  private plain: number
  private fills = new Pool(['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'])
  private borders = new Pool(['<border><left/><right/><top/><bottom/><diagonal/></border>'])
  private numFmts: string[] = []
  private fmtIx = new Map<string, number>()
  private xfs: string[]
  private map: number[] | null = null
  private named: NamedStyle[]
  /** cellStyleXfs index by style name. */
  private base: Map<string, number>

  constructor(private wb: Workbook, private keep?: PreservedStyles) {
    this.fonts = new Pool([defaultFontOf(normalFontXml(wb.props), keep)])
    this.plain = hasFont(wb.styles.get(0)) ? this.fonts.add(defaultFontXml(wb.props.defaultFont)) : 0
    this.named = namedStyles(wb)
    this.base = new Map(this.named.map((s, i) => [s.name.toLowerCase(), i]))
    const all = wb.styles.all().map((s, id) => this.xfXml(s, id))
    if (wb.styles.hasRich) {
      const pool = new Pool([])
      this.map = all.map(x => pool.add(x))
      this.xfs = pool.list
    } else this.xfs = all
  }

  /** Id of a number format, for parts beside the style sheet. */
  numFmt(code: string | undefined): number { return this.fmtId(code) }

  /** cellXfs index of a style id. */
  xf(id: number): number {
    return this.map ? this.map[id] ?? 0 : id
  }

  private customFmt = (code: string): number => {
    let id = this.fmtIx.get(code)
    if (id === undefined) { id = 164 + this.numFmts.length; this.fmtIx.set(code, id); this.numFmts.push(`<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`) }
    return id
  }
  private fmtId = (code: string | undefined): number => code && code !== 'General' ? BUILTIN_IDS.get(code) ?? this.customFmt(code) : 0

  /** The parts of an <xf>: ids into the lists, and its children. */
  private parts(s: Style) {
    const fontId = hasFont(s) ? this.fonts.add(fontOf(s, fontXml(fullFont(s.font!, this.wb.props)))) : this.plain
    const fillId = s.fill ? this.fills.add(fillOf(s, fillXml(s.fill))) : 0
    const borderId = hasBorder(s) ? this.borders.add(borderOf(s, borderXml(s.border!))) : 0
    const align = alignmentOf(s, s.alignment ? alignmentXml(s.alignment) : '')
    const prot = protectionXml(s.protection)
    const ext = extensionOf(s, this.keep?.bag ? this.keep.bag.checkbox ?? this.keep.bag.count : 0)
    const numFmtId = s.numberFormat && s.numberFormat !== 'General' ? this.fmtId(s.numberFormat) : ext.numFmtId
    return { ids: `numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}"`, numFmtId, fontId, fillId, borderId, align, prot, attrs: ext.attrs, ext: ext.ext }
  }

  private xfXml(s: Style, id: number): string {
    const normal = this.wb.styles.get(0)
    if (id === 0 && !Object.keys(normal).length) return '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    if (id === 0) { const p = this.parts(s), body = p.align + p.prot; return `<xf ${this.normalIds(p)} xfId="0"${p.align ? ' applyAlignment="1"' : ''}${p.prot ? ' applyProtection="1"' : ''}${body ? `>${body}</xf>` : '/>'}` }
    const p = this.parts(s)
    const apply = `${p.numFmtId || normal.numberFormat ? ' applyNumberFormat="1"' : ''}${p.fontId ? ' applyFont="1"' : ''}${p.fillId || normal.fill ? ' applyFill="1"' : ''}${p.borderId || normal.border ? ' applyBorder="1"' : ''}${p.align || normal.alignment ? ' applyAlignment="1"' : ''}${p.prot || normal.protection ? ' applyProtection="1"' : ''}`
    const xfId = s.named === undefined ? 0 : this.base.get(s.named.toLowerCase()) ?? 0
    const body = p.align + p.prot + p.ext
    return `<xf ${p.ids} xfId="${xfId}"${p.attrs}${xfId ? this.applied(s, this.named[xfId]) : apply}${body ? `>${body}</xf>` : '/>'}`
  }

  private normalIds(p: { numFmtId: number; fillId: number; borderId: number }): string { return `numFmtId="${p.numFmtId}" fontId="0" fillId="${p.fillId}" borderId="${p.borderId}"` }

  /** For a cell with a named style the flags say what was formatted by hand since: Excel leaves that alone when the style changes. */
  private applied(s: Style, base: NamedStyle): string {
    return PART_FLAGS.map(([part, flag]) => {
      const own = partKey(s, part, this.wb.props), of = base.parts.includes(part) ? partKey(base.style, part, this.wb.props) : '{}'
      return own === of ? '' : ` ${flag}="1"`
    }).join('')
  }

  private namedXml(): { xfs: string[]; styles: string[] } {
    const xfs = this.named.map((s, i) => {
      const p = this.parts(i ? s.style : this.wb.styles.get(0)), body = p.align + p.prot
      if (!i) return `<xf ${this.normalIds(p)}${body ? `>${body}</xf>` : '/>'}`
      return `<xf ${p.ids}${p.attrs}${PART_FLAGS.map(([part, flag]) => (s.parts.includes(part) ? '' : ` ${flag}="0"`)).join('')}${body ? `>${body}</xf>` : '/>'}`
    })
    const styles = this.named.map((s, i) => `<cellStyle name="${escapeXml(encodeXString(s.name))}" xfId="${i}"${s.builtinId === undefined ? '' : ` builtinId="${s.builtinId}"`}${s.iLevel === undefined ? '' : ` iLevel="${s.iLevel}"`}${s.hidden ? ' hidden="1"' : ''}${s.custom ? ' customBuiltin="1"' : ''}/>`)
    return { xfs, styles }
  }

  /** The part. `dxfs` entries are styles (conditional formats of the model) or finished <dxf> XML. */
  xml(dxfs: (Style | string)[], tableStyles = this.keep?.tableStyles): string {
    const k = this.keep
    const dxfXmls = dxfs.map(s => typeof s === 'string' ? s : dxfXml(s, this.customFmt))
    const named = this.namedXml()
    const root = Object.entries(k?.root ?? {}).map(([n, v]) => ` ${n}="${v}"`).join('')
    return `${HEAD}<styleSheet xmlns="${MAIN}"${root}>${this.numFmts.length ? block('numFmts', this.numFmts) : ''}${block('fonts', this.fonts.list)}${block('fills', this.fills.list)}${block('borders', this.borders.list)}` +
      block('cellStyleXfs', named.xfs) + block('cellXfs', this.xfs) + block('cellStyles', named.styles) + block('dxfs', dxfXmls) +
      `${tableStyles ?? '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'}${k?.colors ?? ''}${k?.ext ?? ''}</styleSheet>`
  }
}

/** The content of <text> for a formatted note. */
export const runsXml = (wb: Workbook, text: string, runs: Runs): string =>
  segments(text, runs).map((s) => `<r>${s.font || s.extra ? fontXml(fullFont(s.font ?? {}, wb.props), false, 'rPr').replace('</rPr>', () => `${s.extra ?? ''}</rPr>`) : ''}<t xml:space="preserve">${escapeXml(encodeXString(s.text))}</t></r>`).join('')

/** The runs of formatted texts for whoever writes the cells (plain data, sent to the io-host). */
export function richTexts(wb: Workbook): RichTexts | undefined {
  if (!wb.styles.hasRich) return undefined
  const fonts = new Map<string, string>()
  const rPr = (r: Runs[number]): string => {
    if (!r.font && !r.extra) return ''
    const key = JSON.stringify([r.font, r.extra])
    let xml = fonts.get(key)
    if (xml === undefined) fonts.set(key, (xml = fontXml(fullFont(r.font ?? {}, wb.props), false, 'rPr').replace('</rPr>', () => `${r.extra ?? ''}</rPr>`)))
    return xml
  }
  const styles: RichTexts['styles'] = []
  wb.styles.all().forEach((s, id) => { if (s.rich) styles.push([id, s.rich.of, s.rich.runs.map((r) => [r.at, rPr(r)]), s.rich.phonetic ?? '']) })
  return { styles }
}

/** xl/styles.xml from the model's style table (hand-written; used by leanPackage.ts). */
import type { Workbook } from '../../model/workbook'
import type { CellStyle } from '../../model/types'
import type { DeepReadonly } from '../../model/styles'
import type { PreservedStyles } from '../preserve/types'
import { BUILTIN_FORMATS } from '../../format'
import { escapeXml } from '../ooxml'
import { alignmentOf, borderOf, defaultFontOf, extensionOf, fillOf, fontOf } from '../preserve/styles'

export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

type Style = DeepReadonly<CellStyle>

export const argb = (hex: string) => `FF${hex.replace('#', '').slice(-6).toUpperCase()}`
const color = (tag: string, hex: string | undefined) => (hex ? `<${tag} rgb="${argb(hex)}"/>` : '')

export function fontXml(f: NonNullable<Style['font']>, differential = false): string {
  let x = '<font>'
  const flag = (tag: string, v: boolean | undefined) => v === undefined ? '' : v ? `<${tag}/>` : differential ? `<${tag} val="0"/>` : ''
  x += flag('b', f.bold) + flag('i', f.italic)
  if (f.underline) x += f.underline === 'single' ? '<u/>' : `<u val="${f.underline}"/>`
  x += color('color', f.color)
  if (f.vertAlign) x += `<vertAlign val="${f.vertAlign}"/>`
  x += flag('strike', f.strike)
  if (f.size !== undefined) x += `<sz val="${f.size}"/>`
  if (f.name) x += `<name val="${escapeXml(f.name)}"/>`
  return x + '</font>'
}
export function fillXml(f: NonNullable<Style['fill']>, dxf = false): string {
  const pattern = f.pattern ?? 'solid'
  // In differential formats Excel takes a solid fill's colour from bgColor; fgColor is kept for
  // readers that use the cell-fill convention.
  const bg = dxf && pattern === 'solid' ? f.patternColor ?? f.color : f.patternColor
  return `<fill><patternFill patternType="${escapeXml(pattern)}">${color('fgColor', f.color)}${color('bgColor', bg)}</patternFill></fill>`
}
export function borderXml(b: NonNullable<Style['border']>): string {
  const edge = (tag: string, e: { style: string; color?: string } | undefined) => (e?.style ? `<${tag} style="${e.style}">${color('color', e.color)}</${tag}>` : `<${tag}/>`)
  return `<border${b.diagonal?.style ? ' diagonalUp="1"' : ''}>${edge('left', b.left)}${edge('right', b.right)}${edge('top', b.top)}${edge('bottom', b.bottom)}${edge('diagonal', b.diagonal)}</border>`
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
export const hasBorder = (s: Style): boolean => !!s.border && Object.values(s.border).some(Boolean)
export const defaultFontXml = (f: { name: string; size: number }): string => `<font><sz val="${f.size}"/><name val="${escapeXml(f.name)}"/><family val="2"/></font>`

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

/**
 * Writes every interned style. Style id i is cellXfs index i, except in workbooks with rich text:
 * styles that differ only in their rich-text mark share one entry (`xf` maps ids).
 */
export class StyleSheetWriter {
  private fonts: Pool
  private fills = new Pool(['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'])
  private borders = new Pool(['<border><left/><right/><top/><bottom/><diagonal/></border>'])
  private numFmts: string[] = []
  private fmtIx = new Map<string, number>()
  private xfs: string[]
  private map: number[] | null = null

  constructor(wb: Workbook, private keep?: PreservedStyles) {
    this.fonts = new Pool([defaultFontOf(defaultFontXml(wb.props.defaultFont), keep)])
    const all = wb.styles.all().map((s, id) => this.xfXml(s, id))
    if (wb.styles.all().some(s => s.rich)) {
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

  private xfXml(s: Style, id: number): string {
    if (id === 0) return '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    const fontId = hasFont(s) ? this.fonts.add(fontOf(s, fontXml(s.font!))) : 0
    const fillId = s.fill ? this.fills.add(fillOf(s, fillXml(s.fill))) : 0
    const borderId = hasBorder(s) ? this.borders.add(borderOf(s, borderXml(s.border!))) : 0
    const align = alignmentOf(s, s.alignment ? alignmentXml(s.alignment) : '')
    const prot = protectionXml(s.protection)
    const ext = extensionOf(s, this.keep)
    const numFmtId = s.numberFormat && s.numberFormat !== 'General' ? this.fmtId(s.numberFormat) : ext.numFmtId
    const apply = `${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${align ? ' applyAlignment="1"' : ''}${prot ? ' applyProtection="1"' : ''}`
    const body = align + prot
    return `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="${ext.xfId}"${ext.attrs}${apply}${body ? `>${body}</xf>` : '/>'}`
  }

  /** The part. `dxfs` entries are styles (conditional formats of the model) or finished <dxf> XML. */
  xml(dxfs: (Style | string)[], tableStyles = this.keep?.tableStyles): string {
    const k = this.keep
    const dxfXmls = dxfs.map(s => typeof s === 'string' ? s : dxfXml(s, this.customFmt))
    const base = k?.styleXfs.map(x => {
      const a = Object.entries(x.attrs).map(([n, v]) => ` ${n}="${v}"`).join('')
      return `<xf numFmtId="${typeof x.format === 'number' ? x.format : this.fmtId(x.format)}" fontId="${x.font ? this.fonts.add(x.font) : 0}" fillId="${x.fill ? this.fills.add(x.fill) : 0}" borderId="${x.border ? this.borders.add(x.border) : 0}"${a}${x.kids ? `>${x.kids}</xf>` : '/>'}`
    }) ?? []
    const root = Object.entries(k?.root ?? {}).map(([n, v]) => ` ${n}="${v}"`).join('')
    return `${HEAD}<styleSheet xmlns="${MAIN}"${root}>${this.numFmts.length ? block('numFmts', this.numFmts) : ''}${block('fonts', this.fonts.list)}${block('fills', this.fills.list)}${block('borders', this.borders.list)}` +
      block('cellStyleXfs', base.length ? base : ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>']) + block('cellXfs', this.xfs) +
      block('cellStyles', base.length && k!.cellStyles.length ? k!.cellStyles : ['<cellStyle name="Normal" xfId="0" builtinId="0"/>']) + block('dxfs', dxfXmls) +
      `${tableStyles ?? '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'}${k?.colors ?? ''}${k?.ext ?? ''}</styleSheet>`
  }
}

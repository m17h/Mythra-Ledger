/** Fonts, cell formats and differential formats of .xls files. */
import { Bytes, Damaged } from './bytes'
import type { Palette } from './look'
import { alignXml, attr, BORDERS, borderXml, fillXml, fontXml, gradientXml, HALIGN, PATTERNS, UNDERLINES, VALIGN, type Border, type Color, type Edge, type Font, type XfParts } from './package'
import type { XlsText } from './xlsRecords'

export interface Xf { font: number; format: number; unlocked: boolean; hidden: boolean; style: boolean; parent: number; align: ReturnType<typeof readAlign>; border: Border; pattern: number; fg?: Color; bg?: Color; ext?: XfExt }
/** What Excel 2007 and later add for themes. */
export interface XfExt { fg?: Color; bg?: Color; top?: Color; bottom?: Color; left?: Color; right?: Color; diagonal?: Color; font?: Color; scheme?: number; indent?: number; gradient?: string }

function readAlign(a: number, rotation: number, b: number) {
  const reading = b >> 6
  return { horizontal: HALIGN[a & 7], vertical: VALIGN[(a >> 4) & 7] ?? 'bottom', wrapText: !!(a & 8), justifyLastLine: !!(a & 0x80), textRotation: rotation === 255 || rotation <= 180 ? rotation : 0, indent: b & 15, shrinkToFit: !!(b & 16), readingOrder: reading < 3 ? reading : 0 }
}
const edge = (style: number, color: Color | undefined): Edge | undefined => (style && BORDERS[style] ? { style: BORDERS[style], color } : undefined)
function readBorder(a: number, b: number, p: Palette): Border {
  return {
    left: edge(a & 15, p.color((a >> 16) & 127)), right: edge((a >> 4) & 15, p.color((a >> 23) & 127)), top: edge((a >> 8) & 15, p.color(b & 127)), bottom: edge((a >> 12) & 15, p.color((b >> 7) & 127)),
    diagonal: edge((b >> 21) & 15, p.color((b >> 14) & 127)), down: !!((a >>> 30) & 1), up: !!(a >>> 31)
  }
}

export function readFont(r: Bytes, biff: 5 | 8, p: Palette, texts: XlsText): Font {
  const size = r.u16() / 20, flags = r.u16(), color = p.color(r.u16()), weight = r.u16(), script = r.u16(), underline = r.u8(), family = r.u8(), charset = r.u8()
  r.skip(1)
  const name = texts.short(r)
  return { name: name || undefined, size: size >= 1 && size <= 409 ? size : undefined, bold: weight >= 600, italic: !!(flags & 2), strike: !!(flags & 8), underline: UNDERLINES[underline], color, vert: script === 1 ? 'superscript' : script === 2 ? 'subscript' : undefined, family: family <= 5 ? family : 0, charset: biff === 8 ? charset : charset || undefined }
}

export function readXf(r: Bytes, biff: 5 | 8, p: Palette): Xf {
  const font = r.u16(), format = r.u16(), flags = r.u16(), base = { font, format, unlocked: !(flags & 1), hidden: !!(flags & 2), style: !!(flags & 4), parent: flags >> 4 }
  if (biff === 8) {
    const align = readAlign(r.u8(), r.u8(), r.u8())
    r.skip(1)
    const a = r.u32(), b = r.u32(), c = r.u16()
    return { ...base, align, border: readBorder(a, b, p), pattern: (b >>> 26) & 63, fg: p.color(c & 127), bg: p.color((c >> 7) & 127) }
  }
  const a = r.u16(), fill = r.u32(), lines = r.u32(), turn = (a >> 8) & 3
  return {
    ...base, align: { ...readAlign(a & 0x7f, [0, 255, 90, 180][turn], 0) }, pattern: (fill >> 16) & 63, fg: p.color(fill & 127), bg: p.color((fill >> 7) & 127),
    border: { bottom: edge((fill >> 22) & 7, p.color((fill >>> 25) & 127)), top: edge(lines & 7, p.color((lines >> 9) & 127)), left: edge((lines >> 3) & 7, p.color((lines >> 16) & 127)), right: edge((lines >> 6) & 7, p.color((lines >> 23) & 127)) }
  }
}

const rgba = (n: number): string => 'FF' + [n & 255, (n >> 8) & 255, (n >> 16) & 255].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase()
/** CFColor: conditional formats and sheet tabs. */
export function readCfColor(r: Bytes, p: Palette): Color | undefined {
  const type = r.u32(), value = r.u32(), tint = r.f64()
  if (type === 1) return p.color(value)
  if (type === 2) return { rgb: rgba(value), tint }
  return type === 3 && value < 12 ? { theme: value, tint } : undefined
}
function readFullColor(r: Bytes, p: Palette): Color | undefined {
  const type = r.u16(), tint = r.i16() / 32767, value = r.u32()
  r.skip(8)
  if (type === 1) return p.color(value)
  if (type === 2) return { rgb: rgba(value), tint }
  return type === 3 && value < 12 ? { theme: value, tint } : undefined
}
/** List of extra properties (XFEXT, and at the end of new conditional formats). */
export function readXfExt(r: Bytes, p: Palette): XfExt {
  const out: XfExt = {}
  r.skip(2)
  for (let n = r.u16(); n > 0; n--) {
    const type = r.u16(), size = r.u16()
    if (size < 4) throw new Damaged()
    const d = new Bytes(r.bytes(size - 4)), key = ({ 4: 'fg', 5: 'bg', 7: 'top', 8: 'bottom', 9: 'left', 10: 'right', 11: 'diagonal', 13: 'font' } as const)[type]
    if (key) out[key] = readFullColor(d, p)
    else if (type === 14) out.scheme = d.u8()
    else if (type === 15) out.indent = d.u16()
    else if (type === 6) {
      const kind = d.u32(), a = { degree: d.f64(), left: d.f64(), right: d.f64(), top: d.f64(), bottom: d.f64() }, stops: { at: number; color: Color }[] = []
      for (let k = Math.min(d.u32(), 256); k > 0; k--) { const type = d.u16(), value = d.u32(), at = d.f64(), tint = d.f64(); stops.push({ at, color: (type === 2 ? { rgb: rgba(value), tint } : type === 3 ? { theme: value, tint } : p.color(value)) ?? { rgb: 'FFFFFFFF' } }) }
      if (stops.length) out.gradient = gradientXml(kind === 1 ? 'path' : 'linear', kind === 1 ? { ...a, degree: undefined } : { degree: a.degree }, stops)
    }
  }
  return out
}

export function xfParts(x: Xf, fonts: Font[], format: (id: number) => number): XfParts {
  // Font number 4 does not exist: later ones are one further up.
  const font = fonts[x.font > 4 ? x.font - 1 : x.font] ?? fonts[0] ?? {}, e = x.ext ?? {}, b = x.border
  const side = (s: Edge | undefined, c: Color | undefined): Edge | undefined => (s && c ? { ...s, color: c } : s)
  const color = e.font ?? font.color
  return {
    font: fontXml({ ...font, ...(color ? { color } : {}), ...(e.scheme === 1 || e.scheme === 2 ? { scheme: e.scheme === 1 ? 'major' : 'minor' } : {}) }),
    fill: e.gradient ?? fillXml(PATTERNS[x.pattern] ?? 'none', x.pattern ? e.fg ?? x.fg : undefined, x.pattern ? e.bg ?? x.bg : undefined),
    border: borderXml({ ...b, left: side(b.left, e.left), right: side(b.right, e.right), top: side(b.top, e.top), bottom: side(b.bottom, e.bottom), diagonal: side(b.diagonal, e.diagonal) }),
    numFmt: format(x.format), align: alignXml({ ...x.align, indent: e.indent ?? x.align.indent }), unlocked: x.unlocked, hidden: x.hidden
  }
}

/** Formatting of a conditional format: only what it sets. */
export function readDxf(r: Bytes, p: Palette, texts: XlsText, format: (id: number) => string | undefined, addFormat: (code: string) => number, size?: number): string {
  const start = r.at, flags = r.u32(), more = r.u16()
  let numFmt = '', font = '', align = '', border: Border | undefined, fill: { pattern?: string; fg?: Color; bg?: Color } | undefined, protection = ''
  if (flags & 0x02000000) {
    if (more & 1) { const n = r.u16(), code = texts.long(new Bytes(r.bytes(Math.max(0, n - 2)))); numFmt = numFmtXml(addFormat(code), code) }
    else { r.skip(1); const id = r.u8(); numFmt = numFmtXml(id, format(id) ?? 'General') }
  }
  let own: Font | undefined
  if (flags & 0x04000000) {
    const d = new Bytes(r.bytes(118))
    d.skip(64)
    const height = d.i32(), style = d.u32(), weight = d.u16(), script = d.u16(), underline = d.u8()
    d.skip(3)
    const icv = d.i32()
    d.skip(4)
    const keepStyle = d.u32(), keepScript = d.u32(), keepUnderline = d.u32(), keepWeight = d.u32()
    own = { size: height > 0 ? height / 20 : undefined, bold: !keepWeight && weight !== 0xffff && weight >= 600, italic: !(keepStyle & 2) && !!(style & 2), strike: !(keepStyle & 0x80) && !!(style & 0x80), underline: keepUnderline ? undefined : UNDERLINES[underline], vert: keepScript ? undefined : script === 1 ? 'superscript' : script === 2 ? 'subscript' : undefined, color: icv >= 0 ? p.color(icv) : undefined }
    font = 'yes'
    // Explicitly not bold (or italic) over a bold cell.
    if (!keepWeight && weight !== 0xffff && weight < 600) font = 'plain'
  }
  if (flags & 0x08000000) { const a = readAlign(r.u8(), r.u8(), r.u8()); r.skip(5); align = alignXml(a) }
  if (flags & 0x10000000) border = readBorder(r.u32(), r.u32(), p)
  if (flags & 0x20000000) {
    const a = r.u16(), c = r.u16()
    fill = { pattern: flags & 0x10000 ? undefined : PATTERNS[a >> 10], fg: flags & 0x20000 ? undefined : p.color(c & 127), bg: flags & 0x40000 ? undefined : p.color((c >> 7) & 127) }
  }
  if (flags & 0x40000000) { const a = r.u16(); protection = `<protection${a & 1 ? '' : ' locked="0"'}${a & 2 ? ' hidden="1"' : ''}/>` }
  // The new form ends with theme colours.
  let ext: XfExt = {}
  if (size !== undefined && r.at - start < size) {
    const d = new Bytes(r.bytes(size - (r.at - start)))
    try { d.skip(4); ext = readXfExt(d, p) } catch (e) { if (!(e instanceof Damaged)) throw e }
  }
  if (ext.font || ext.scheme) { own = { ...own, ...(ext.font ? { color: ext.font } : {}) }; font ||= 'yes' }
  if (fill && ext.bg) fill.bg = ext.bg
  if (fill && ext.fg) fill.fg = ext.fg
  if (border) for (const k of ['left', 'right', 'top', 'bottom'] as const) if (border[k] && ext[k]) border[k] = { ...border[k]!, color: ext[k] }
  const fontText = font && own ? (font === 'plain' ? fontXml(own).replace('<font>', '<font><b val="0"/>') : fontXml(own)) : ''
  return `<dxf>${fontText}${numFmt}${fill ? fillXml(fill.pattern === 'solid' ? undefined : fill.pattern, fill.fg, fill.bg) : ''}${align}${border ? borderXml(border) : ''}${protection}</dxf>`
}
const numFmtXml = (id: number, code: string): string => `<numFmt numFmtId="${id}" formatCode="${attr(code)}"/>`

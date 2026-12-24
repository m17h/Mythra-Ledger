/** Formatting of the model as styles of an OpenDocument file: cells, texts and number formats. */
import { formatSections, type FormatSection } from '../../format'
import type { BorderEdge, CellStyle, FontStyle } from '../../model/types'
import type { DeepReadonly } from '../../model/styles'
import { attrs, plainXml as xmlText } from './package'

type Style = DeepReadonly<CellStyle>
type Attrs = Record<string, string>
export const pt = (n: number): string => `${Math.round(n * 1000) / 1000}pt`
/** Names of styles must be XML names; spaces and the like are written as `_20_`. */
export const ncName = (s: string): string => {
  const t = s.replace(/[^\p{L}\p{N}]/gu, (c) => `_${c.codePointAt(0)!.toString(16)}_`)
  return /^\p{L}/u.test(t) ? t : `_${t}`
}
const hex = (c: string | undefined): string | undefined => (/^#[\da-f]{6}/i.test(c ?? '') ? c!.slice(0, 7).toUpperCase() : undefined)

const LINES: Record<string, string> = {
  thin: '0.75pt solid', medium: '1.75pt solid', thick: '3pt solid', dashed: '0.75pt dashed', dotted: '0.75pt dotted', double: '2.5pt double', hair: '0.05pt solid',
  mediumDashed: '1.75pt dashed', dashDot: '0.75pt dash-dot', mediumDashDot: '1.75pt dash-dot', dashDotDot: '0.75pt dash-dot-dot', mediumDashDotDot: '1.75pt dash-dot-dot', slantDashDot: '1.75pt dash-dot'
}
const line = (e: DeepReadonly<BorderEdge> | undefined): string => (e && LINES[e.style] ? `${LINES[e.style]} ${hex(e.color) ?? '#000000'}` : 'none')

/** What a style says, in full, by the element it goes into. `cell` is empty for formats of texts. */
export interface Look { cell: Attrs; paragraph: Attrs; text: Attrs }
export function fontLook(f: DeepReadonly<FontStyle> | undefined, base: DeepReadonly<FontStyle>): Attrs {
  const color = hex(f?.color ?? base.color), name = f?.name ?? base.name ?? 'Calibri', size = pt(f?.size ?? base.size ?? 11), weight = f?.bold ? 'bold' : 'normal', slope = f?.italic ? 'italic' : 'normal', u = f?.underline
  return {
    'style:font-name': name, 'style:font-name-asian': name, 'style:font-name-complex': name, 'fo:font-size': size, 'style:font-size-asian': size, 'style:font-size-complex': size,
    'fo:font-weight': weight, 'style:font-weight-asian': weight, 'style:font-weight-complex': weight, 'fo:font-style': slope, 'style:font-style-asian': slope, 'style:font-style-complex': slope,
    'fo:color': color ?? '#000000', 'style:use-window-font-color': color ? 'false' : 'true',
    'style:text-underline-style': u ? 'solid' : 'none', 'style:text-underline-type': u ? (u.startsWith('double') ? 'double' : 'single') : 'none', 'style:text-underline-mode': u?.endsWith('Accounting') ? 'accounting' : 'continuous',
    'style:text-line-through-style': f?.strike ? 'solid' : 'none', 'style:text-line-through-type': f?.strike ? 'single' : 'none',
    'style:text-position': f?.vertAlign === 'superscript' ? 'super 58%' : f?.vertAlign === 'subscript' ? 'sub 58%' : '0% 100%'
  }
}
/** Colour that comes closest to a fill: patterns and gradients have no words in the format. */
export function plainFill(s: Style): string | undefined {
  const f = s.fill
  if (!f) return undefined
  if (f.gradient) return hex(f.gradient.stops[0]?.color)
  return !f.pattern || f.pattern === 'solid' ? hex(f.color) : hex(f.patternColor) ?? hex(f.color)
}
export function lookOf(s: Style, base: DeepReadonly<FontStyle>): Look {
  const a = s.alignment ?? {}, b = s.border ?? {}, diagonal = line(b.diagonal), turn = a.textRotation ?? 0, h = a.horizontal ?? 'general', locked = s.protection?.locked !== false, hidden = !!s.protection?.hidden
  return {
    cell: {
      'fo:background-color': plainFill(s) ?? 'transparent', 'fo:border-left': line(b.left), 'fo:border-right': line(b.right), 'fo:border-top': line(b.top), 'fo:border-bottom': line(b.bottom),
      'style:diagonal-bl-tr': b.diagonalUp || !b.diagonalDown ? diagonal : 'none', 'style:diagonal-tl-br': b.diagonalDown ? diagonal : 'none',
      'style:vertical-align': { top: 'top', middle: 'middle', bottom: 'bottom', justify: 'justify', distributed: 'middle' }[a.vertical ?? 'bottom'], 'fo:wrap-option': a.wrapText ? 'wrap' : 'no-wrap', 'style:shrink-to-fit': String(!!a.shrinkToFit),
      'style:text-align-source': h === 'general' ? 'value-type' : 'fix', 'style:repeat-content': String(h === 'fill'), 'style:direction': turn === 255 ? 'ttb' : 'ltr', 'style:rotation-angle': String(turn === 255 ? 0 : turn < 0 ? 360 + turn : turn),
      'style:cell-protect': locked ? (hidden ? 'protected formula-hidden' : 'protected') : hidden ? 'formula-hidden' : 'none'
    },
    paragraph: { ...(h !== 'general' && { 'fo:text-align': { fill: 'start', left: 'start', center: 'center', centerContinuous: 'center', right: 'end', justify: 'justify', distributed: 'justify' }[h] }), 'fo:margin-left': pt((a.indent ?? 0) * 10) },
    text: fontLook(s.font, base)
  }
}
/** The elements of a style; what `parent` says as well is left out. */
export function lookXml(l: Look, parent?: Look): string {
  const align = parent?.paragraph['fo:text-align']
  // Excel takes any alignment for one that was chosen, so it is only written where the parent has one.
  if (align && !l.paragraph['fo:text-align']) l = { ...l, paragraph: { ...l.paragraph, 'fo:text-align': 'start' } }
  const part = (kind: keyof Look, tag: string) => {
    const own = Object.fromEntries(Object.entries(l[kind]).filter(([k, v]) => parent?.[kind][k] !== v))
    return Object.keys(own).length ? `<style:${tag}-properties${attrs(own)}/>` : ''
  }
  return part('cell', 'table-cell') + part('paragraph', 'paragraph') + part('text', 'text')
}
/** Only what a conditional format changes. */
export function changesXml(s: Style): string {
  const f = s.font, u = f?.underline, fill = plainFill(s), b = s.border ?? {}, color = hex(f?.color)
  const cell: Attrs = { ...(fill && { 'fo:background-color': fill }), ...Object.fromEntries((['left', 'right', 'top', 'bottom'] as const).filter((k) => b[k]).map((k) => [`fo:border-${k}`, line(b[k])])) }
  const text: Attrs = {
    ...(f?.bold !== undefined && { 'fo:font-weight': f.bold ? 'bold' : 'normal' }), ...(f?.italic !== undefined && { 'fo:font-style': f.italic ? 'italic' : 'normal' }), ...(color && { 'fo:color': color }),
    ...(u && { 'style:text-underline-style': 'solid', 'style:text-underline-type': u.startsWith('double') ? 'double' : 'single' }), ...(f?.strike && { 'style:text-line-through-style': 'solid', 'style:text-line-through-type': 'single' })
  }
  return (Object.keys(cell).length ? `<style:table-cell-properties${attrs(cell)}/>` : '') + (Object.keys(text).length ? `<style:text-properties${attrs(text)}/>` : '')
}

// ---- number formats ------------------------------------------------------------------------------

/** Countries of the symbols in codes such as [$€-407]. */
const COUNTRIES: Record<string, string> = { '409': 'en-US', '809': 'en-GB', '407': 'de-DE', '40C': 'fr-FR', C0A: 'es-ES', '410': 'it-IT', '413': 'nl-NL', '816': 'pt-PT', '416': 'pt-BR', '411': 'ja-JP', '804': 'zh-CN', '412': 'ko-KR', '419': 'ru-RU', '415': 'pl-PL', '1009': 'en-CA', C0C: 'fr-CA', C09: 'en-AU', '4009': 'en-IN', '41D': 'sv-SE', '406': 'da-DK', '414': 'nb-NO', '40B': 'fi-FI', '807': 'de-CH', C07: 'de-AT', '405': 'cs-CZ', '41F': 'tr-TR' }
const words = (s: string): string => (s ? `<number:text>${xmlText(s)}</number:text>` : '')
interface Piece { kind: string; body: string; elapsed?: boolean }
type Tok = FormatSection['toks'][number]

/** One section as the elements of a style. `sign`: put a minus in front. */
function piece(sec: FormatSection, country: (symbol: string) => string | undefined, sign = false): Piece {
  const { toks } = sec, tint = sec.color ? `<style:text-properties${attrs({ 'fo:color': sec.color })}/>` : '', minus = sign ? words('-') : ''
  let currency = false
  const other = (t: Tok): string => {
    switch (t.t) {
      case 'lit': {
        if (currency || !/^[^\w\s]?[$€£¥₹₩₽₺]$|^(CHF|USD|EUR|GBP|kr|zł|Kč)$/.test(t.s)) return words(t.s)
        currency = true
        const [language, land] = country(t.s)?.split('-') ?? []
        return `<number:currency-symbol${attrs({ 'number:language': language, 'number:country': land })}>${xmlText(t.s)}</number:currency-symbol>`
      }
      case 'space': return words(' ')
      case 'fill': return `<number:fill-character>${xmlText(t.s)}</number:fill-character>`
      case 'percent': return words('%')
      case 'slash': return words('/')
      case 'point': return words('.')
      case 'comma': return words(',')
      case 'text': return '<number:text-content/>'
      case 'general': return '<number:number number:min-integer-digits="1"/>'
      default: return ''
    }
  }
  if (sec.kind === 'date') {
    let day = false, elapsed = false
    const long = (s: string, n = 2) => attrs({ 'number:style': s.length >= n ? 'long' : undefined })
    const body = toks.map((t, i): string => {
      if (t.t === 'elapsed') { elapsed = true; return `<number:${{ h: 'hours', m: 'minutes', s: 'seconds' }[t.s[0]]!}${long(t.s)}/>` }
      if (t.t === 'ampm') return '<number:am-pm/>'
      if (t.t !== 'date') return other(t)
      const next = toks[i + 1]
      switch (t.s[0]) {
        case 'y': case 'e': case 'b': day = true; return `<number:year${attrs({ 'number:style': t.s.length > 2 || t.s[0] === 'e' ? 'long' : undefined })}/>`
        case 'm': day = true; return `<number:month${attrs({ 'number:textual': t.s.length > 2 ? 'true' : undefined, 'number:style': t.s.length === 2 || t.s.length === 4 ? 'long' : undefined })}/>`
        case 'd': day = true; return t.s.length > 2 ? `<number:day-of-week${long(t.s, 4)}/>` : `<number:day${long(t.s)}/>`
        case 'h': return `<number:hours${long(t.s)}/>`
        case 'n': return `<number:minutes${long(t.s)}/>`
        default: return `<number:seconds${attrs({ 'number:style': t.s.length > 1 ? 'long' : undefined, 'number:decimal-places': next?.t === 'subsec' ? String(next.n) : undefined })}/>`
      }
    }).join('')
    return { kind: day ? 'date' : 'time', body: tint + body, elapsed }
  }
  if (sec.kind === 'text') return { kind: 'text', body: tint + toks.map(other).join('') }
  if (sec.kind !== 'number') { const body = toks.map(other).join(''); return { kind: currency ? 'currency' : 'number', body: tint + minus + (body || '<number:text/>') } }

  // Everything between the first and the last placeholder is one number.
  const isDigit = (t: Tok | undefined) => t?.t === 'digit', first = toks.findIndex(isDigit), last = toks.reduce((n, t, i) => (isDigit(t) ? i : n), -1), point = toks.findIndex((t) => t.t === 'point'), exp = toks.findIndex((t) => t.t === 'exp'), slash = toks.findIndex((t) => t.t === 'slash')
  const start = point >= 0 && point < first ? point : first, digits = (a: number, b: number) => toks.slice(a, b).filter((t) => t.t === 'digit') as { s: string }[], zeros = (l: { s: string }[]) => l.filter((t) => t.s === '0').length
  let end = last + 1, number: string
  while (toks[end]?.t === 'comma') end++
  if (sec.fraction && slash > 0) {
    let a = slash - 1
    while (a > 0 && !isDigit(toks[a])) a--
    while (a > 0 && isDigit(toks[a - 1])) a--
    const whole = digits(0, a), over = digits(a, slash), under = toks.slice(slash + 1).map((t) => ('s' in t ? t.s : '')).join('').replace(/\s+/g, ''), fixed = Number(under) > 0 && /^[1-9]\d*$/.test(under) ? under : undefined
    if (fixed) for (end = slash + 1; end < toks.length && /^\d$/.test('s' in toks[end] ? (toks[end] as { s: string }).s : ''); ) end++
    number = `<number:fraction${attrs({ 'number:min-integer-digits': whole.length ? String(zeros(whole)) : undefined, 'number:min-numerator-digits': String(over.length || 1), 'number:min-denominator-digits': String(digits(slash, toks.length).length || (fixed?.length ?? 1)), 'number:denominator-value': fixed })}/>`
  } else {
    const intEnd = point >= 0 ? point : exp >= 0 ? exp : end, int = digits(0, intEnd), dec = point >= 0 ? digits(point, exp >= 0 ? exp : end) : [], common = { 'number:min-integer-digits': String(zeros(int)), 'number:decimal-places': String(dec.length), 'number:min-decimal-places': String(zeros(dec)), 'number:grouping': sec.grouping ? 'true' : undefined }
    if (exp >= 0) number = `<number:scientific-number${attrs({ ...common, 'number:min-exponent-digits': String(digits(exp, toks.length).length || 1), 'number:exponent-interval': int.length > 1 ? String(int.length) : undefined, 'number:forced-exponent-sign': String((toks[exp] as { sign: string }).sign === '+') })}/>`
    else {
      // Texts between digits, as in 000-0000.
      let inside = '', left = int.length
      for (let i = first; i < intEnd && i <= last; i++) { const t = toks[i]; if (t.t === 'digit') left--; else if (t.t === 'lit' || t.t === 'space') inside += `<number:embedded-text number:position="${left}">${xmlText(t.s)}</number:embedded-text>` }
      number = `<number:number${attrs({ ...common, 'number:display-factor': sec.scale ? String(1000 ** sec.scale) : undefined })}>${inside}</number:number>`
    }
  }
  const body = toks.slice(0, start).map(other).join('') + number + toks.slice(end).map(other).join('')
  return { kind: sec.percent ? 'percentage' : currency ? 'currency' : 'number', body: tint + minus + body }
}

/** Number formats of a file, by code. */
export class NumberStyles {
  private names = new Map<string, string>()
  xml = ''
  constructor() { this.name('General') }
  /** What a value of this format is: decides how a cell's value is written. */
  kind(code: string | undefined): string {
    const s = code && code !== 'General' ? formatSections(code)[0] : undefined
    if (!s) return 'float'
    const p = piece(s, () => undefined)
    return p.elapsed ? 'time' : p.kind
  }
  name(code: string | undefined): string {
    const key = code || 'General'
    let name = this.names.get(key)
    if (name !== undefined) return name
    this.names.set(key, (name = `N${this.names.size}`))
    if (key === 'General') { this.xml += `<number:number-style style:name="${name}"><number:number number:min-integer-digits="1"/></number:number-style>`; return name }
    const land = (symbol: string) => { for (const m of key.matchAll(/\[\$([^\]-]*)-([\da-f]+)\]/gi)) if (m[1] === symbol) return COUNTRIES[m[2].replace(/^0+/, '').toUpperCase()]; return undefined }
    const secs = formatSections(key), make = (id: string, p: Piece, maps = '') => `<number:${p.kind}-style${attrs({ 'style:name': id, 'style:volatile': id === name ? undefined : 'true', 'number:truncate-on-overflow': p.elapsed ? 'false' : undefined })}>${p.body}${maps}</number:${p.kind}-style>`
    const text = secs.length === 4 ? secs[3] : secs.length > 1 && secs[secs.length - 1].kind === 'text' ? secs[secs.length - 1] : undefined, numeric = text ? secs.slice(0, secs.indexOf(text)) : [...secs]
    const list: { when?: string; p: Piece }[] = []
    if (secs.some((s) => s.cond)) {
      const op = (s: FormatSection) => `value()${s.cond!.op === '<>' ? '!=' : s.cond!.op}${s.cond!.v}`
      numeric.slice(0, 2).forEach((s, i) => { if (s.cond) list.push({ when: op(s), p: piece(s, land) }); else if (i === 0) list.push({ when: 'value()>=0', p: piece(s, land) }); else list.push({ p: piece(s, land) }) })
      if (numeric[2]) list.push({ p: piece(numeric[2], land) })
    } else if (numeric.length === 1) list.push({ p: piece(numeric[0], land) })
    else if (numeric.length === 2) list.push({ when: 'value()>=0', p: piece(numeric[0], land) }, { p: piece(numeric[1], land) })
    else list.push({ when: 'value()>0', p: piece(numeric[0], land) }, { when: 'value()<0', p: piece(numeric[1], land) }, { p: piece(numeric[2], land) })
    let own = list.findIndex((x) => x.when === undefined)
    const base = own >= 0 ? list.splice(own, 1)[0].p : { kind: 'number', body: '<number:number number:min-integer-digits="1"/>' }
    own = 0
    if (text) {
      // All numbers need a condition here: the style itself is for texts.
      if (list.length === 2) list.push({ when: 'value()=0', p: base })
      else if (list.length === 1) list.push({ when: 'value()<0', p: base })
      else list.push({ when: 'value()>0', p: base }, { when: 'value()<0', p: piece(numeric[0], land, base.kind !== 'date' && base.kind !== 'time') }, { when: 'value()=0', p: base })
    }
    let maps = ''
    for (const x of list) { const id = `${name}P${own++}`; this.xml += make(id, x.p); maps += `<style:map${attrs({ 'style:condition': x.when, 'style:apply-style-name': id })}/>` }
    this.xml += make(name, text ? { ...piece(text, land), kind: 'text' } : base, maps)
    return name
  }
}

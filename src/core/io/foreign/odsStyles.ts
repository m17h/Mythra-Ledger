/** Styles of OpenDocument files: cell formats with their inheritance, and number formats. */
import { styleName } from './look'
import { alignXml, borderXml, fillXml, fontXml, Styles, type Align, type Border, type Color, type Edge, type Font, type XfParts } from './package'
import { kid, kids, type XmlNode } from './pull'

/** Points of a length ("0.5cm"); undefined for percentages and the like. */
export function points(s: string | undefined): number | undefined {
  const m = /^\s*(-?[\d.]+)\s*(pt|cm|mm|in|inch|pc|px)\s*$/i.exec(s ?? '')
  if (!m) return undefined
  const n = Number(m[1]) * { pt: 1, cm: 72 / 2.54, mm: 72 / 25.4, in: 72, inch: 72, pc: 12, px: 0.75 }[m[2].toLowerCase()]!
  return Number.isFinite(n) ? n : undefined
}
const color = (s: string | undefined): Color | undefined => (/^#[\da-f]{6}$/i.test(s ?? '') ? { rgb: 'FF' + s!.slice(1).toUpperCase() } : undefined)

function edge(s: string | undefined): Edge | undefined {
  if (!s || /\b(none|hidden)\b/.test(s)) return undefined
  const words = s.trim().split(/\s+/), kind = words.find((w) => /^(solid|dotted|dashed|double|groove|ridge|inset|outset|fine-dashed|dash-dot|dash-dot-dot|double-thin)$/.test(w)) ?? 'solid', named: Record<string, number> = { thin: 0.75, medium: 1.75, thick: 2.5 }
  const width = words.map((w) => named[w] ?? points(w)).find((w) => w !== undefined) ?? 0.75
  if (width <= 0) return undefined
  const medium = width >= 1.7, style = kind.startsWith('double') ? 'double' : kind === 'dotted' ? 'dotted' : kind === 'dashed' || kind === 'fine-dashed' ? (medium ? 'mediumDashed' : 'dashed') : kind === 'dash-dot' ? (medium ? 'mediumDashDot' : 'dashDot') : kind === 'dash-dot-dot' ? (medium ? 'mediumDashDotDot' : 'dashDotDot') : width >= 2.4 ? 'thick' : medium ? 'medium' : width <= 0.051 ? 'hair' : 'thin'
  return { style, color: color(words.find((w) => w.startsWith('#'))) }
}

/** Properties of a style by kind, all of its ancestors' under its own. */
type Props = Record<string, string>
interface Style { name: string; family: string; parent?: string; data?: string; a: Props; master?: string; common: boolean; maps: { condition: string; apply: string; base?: string }[] }
const PROPERTY = /^style:(table-cell|text|paragraph|table-column|table-row|table)-properties$/

export class OdsStyles {
  private styles = new Map<string, Style>()
  private defaults = new Map<string, Props>()
  private faces = new Map<string, string>()
  private formats = new Map<string, XmlNode>()
  private codes = new Map<string, string>()
  private ids = new Map<string, number>()
  private named = new Map<string, number>()
  readonly layouts = new Map<string, XmlNode>()
  readonly masters = new Map<string, XmlNode>()
  out!: Styles

  /** Takes in <office:font-face-decls>, <office:styles>, <office:automatic-styles> or <office:master-styles>. */
  read(root: XmlNode): void {
    const common = root.name === 'office:styles'
    for (const n of kids(root)) {
      const name = n.a['style:name']
      if (n.name === 'style:font-face') { if (name) this.faces.set(name, (n.a['svg:font-family'] ?? name).split(',')[0].trim().replace(/^['"]|['"]$/g, '')) }
      else if (n.name === 'style:default-style') this.defaults.set(n.a['style:family'] ?? '', props(n))
      else if (n.name === 'style:style' && name) {
        const family = n.a['style:family'] ?? ''
        this.styles.set(`${family}/${name}`, {
          name: n.a['style:display-name'] ?? name.replace(/_([\da-f]{2})_/gi, (_, x: string) => String.fromCharCode(parseInt(x, 16))), family, parent: n.a['style:parent-style-name'], data: n.a['style:data-style-name'], master: n.a['style:master-page-name'], common, a: props(n),
          maps: kids(n, 'style:map').map((m) => ({ condition: m.a['style:condition'] ?? '', apply: m.a['style:apply-style-name'] ?? '', base: m.a['style:base-cell-address'] }))
        })
      } else if (n.name === 'style:page-layout' && name) this.layouts.set(name, n)
      else if (n.name === 'style:master-page' && name) this.masters.set(name, n)
      else if (n.name.startsWith('number:') && name) this.formats.set(name, n)
    }
  }
  get(family: string, name: string | undefined): Style | undefined { return name === undefined ? undefined : this.styles.get(`${family}/${name}`) }
  private chain(s: Style | undefined): Style[] {
    const out: Style[] = []
    for (let x = s; x && out.length < 20 && !out.includes(x); x = this.get(x.family, x.parent)) out.push(x)
    return out
  }
  props(family: string, name: string | undefined): Props {
    // Excel leaves out that a style is based on the default one.
    const base = family === 'table-cell' ? this.styles.get('table-cell/Default')?.a : undefined
    return Object.assign({}, this.defaults.get(family), base, ...this.chain(this.get(family, name)).reverse().map((s) => s.a))
  }

  /** Needs all styles; the first call of the ones below. */
  start(): Styles {
    this.out = new Styles(fontXml(this.font(this.props('table-cell', 'Default'))))
    this.named.set('Default', this.out.style('Normal', { ...this.parts(this.props('table-cell', 'Default')), numFmt: this.number('Default') }, { builtinId: 0 }))
    this.cell('Default')
    return this.out
  }
  private number(name: string | undefined): number { const data = this.chain(this.get('table-cell', name)).find((s) => s.data !== undefined)?.data; return data === undefined ? 0 : this.format(data) }
  private format(name: string): number {
    const code = this.code(name)
    const known = code === undefined || code === 'General' ? 0 : BUILTIN[code]
    return known ?? this.out.format(code!)
  }
  /** `s` of a cell style. */
  cell(name: string | undefined): number {
    if (name === undefined || !this.styles.has(`table-cell/${name}`)) name = 'Default'
    let s = this.ids.get(name)
    if (s === undefined) {
      const chain = this.chain(this.get('table-cell', name)), base = chain.find((x) => x.common), key = base && [...this.styles].find(([, x]) => x === base)?.[0].slice(11)
      s = this.out.cell({ ...this.parts(this.props('table-cell', name)), numFmt: this.number(name), style: this.style(key) })
      this.ids.set(name, s)
    }
    return s
  }
  /** Styles with names of their own come along when cells use them. */
  private style(name: string | undefined): number {
    if (name === undefined || name === 'Default') return 0
    let i = this.named.get(name)
    if (i === undefined) {
      const label = this.get('table-cell', name)?.name ?? name, id = Array.from({ length: 54 }, (_, k) => k).find((k) => k !== 1 && k !== 2 && styleName(k, 0).toLowerCase() === label.toLowerCase())
      i = this.out.style(label.slice(0, 255), { ...this.parts(this.props('table-cell', name)), numFmt: this.number(name) }, { builtinId: id || undefined })
      this.named.set(name, i)
    }
    return i
  }
  private family(p: Props): string | undefined { const f = p['fo:font-family']; return p['style:font-name'] !== undefined ? this.faces.get(p['style:font-name']) ?? p['style:font-name'] : f?.split(',')[0].trim().replace(/^['"]|['"]$/g, '') }
  /** `own`: only what is said, for a conditional format. */
  font(p: Props, own = false): Font {
    const size = points(p['fo:font-size']), under = p['style:text-underline-style'], weight = p['fo:font-weight'], position = p['style:text-position'] ?? '', strike = p['style:text-line-through-style'] ?? p['style:text-line-through-type']
    return {
      name: this.family(p) ?? (own ? undefined : 'Arial'), size: size && size >= 1 && size <= 409 ? Math.round(size * 100) / 100 : own ? undefined : 10,
      bold: weight === 'bold' || Number(weight) >= 600, italic: p['fo:font-style'] === 'italic' || p['fo:font-style'] === 'oblique', strike: !!strike && strike !== 'none',
      underline: under && under !== 'none' ? (p['style:text-underline-type'] === 'double' ? 'double' : 'single') + (p['style:text-underline-mode'] === 'accounting' ? 'Accounting' : '') : undefined,
      color: p['style:use-window-font-color'] === 'true' ? undefined : color(p['fo:color']), vert: /^(super|[1-9])/.test(position) && !position.startsWith('0') ? 'superscript' : /^(sub|-)/.test(position) ? 'subscript' : undefined
    }
  }
  private border(p: Props): Border {
    const all = p['fo:border'], up = edge(p['style:diagonal-bl-tr']), down = edge(p['style:diagonal-tl-br'])
    const side = (k: string) => edge(p[`fo:border-${k}`] ?? all)
    return { left: side('left'), right: side('right'), top: side('top'), bottom: side('bottom'), diagonal: up ?? down, up: !!up, down: !!down }
  }
  private align(p: Props): Align {
    const h = p['fo:text-align'], angle = Math.round(Number(/^-?[\d.]+/.exec(p['style:rotation-angle'] ?? '')?.[0] ?? 0)), turn = ((angle % 360) + 360) % 360, indent = points(p['fo:margin-left']) ?? 0
    const horizontal = p['style:repeat-content'] === 'true' ? 'fill' : p['style:text-align-source'] === 'value-type' ? undefined : { start: 'left', left: 'left', center: 'center', end: 'right', right: 'right', justify: 'justify' }[h ?? '']
    return {
      horizontal, vertical: { top: 'top', middle: 'center', justify: 'justify' }[p['style:vertical-align'] ?? ''], wrapText: p['fo:wrap-option'] === 'wrap', shrinkToFit: p['style:shrink-to-fit'] === 'true',
      indent: indent > 0 && (horizontal === 'left' || horizontal === 'right') ? Math.min(250, Math.round(indent / 10)) : undefined,
      textRotation: p['style:direction'] === 'ttb' ? 255 : turn > 0 && turn <= 90 ? turn : turn >= 270 ? 450 - turn : undefined, readingOrder: p['style:writing-mode'] === 'rl-tb' ? 2 : undefined
    }
  }
  private parts(p: Props): XfParts {
    const back = color(p['fo:background-color']), protect = p['style:cell-protect'] ?? ''
    return { font: fontXml(this.font(p)), fill: back ? fillXml('solid', back) : fillXml('none'), border: borderXml(this.border(p)), numFmt: 0, align: alignXml(this.align(p)) || undefined, unlocked: protect === 'none' || protect === 'formula-hidden', hidden: /hidden/.test(protect) }
  }
  /** Number of the format of cells that meet a condition. */
  dxf(name: string): number | undefined {
    const chain = this.chain(this.get('table-cell', name)).filter((s) => s.name !== 'Default')
    if (!chain.length) return undefined
    const p: Props = Object.assign({}, ...[...chain].reverse().map((s) => s.a)), f = this.font(p, true), back = color(p['fo:background-color']), border = this.border(p), data = chain.find((s) => s.data !== undefined)?.data, code = data === undefined ? undefined : this.code(data)
    const font = fontXml(f), xml = (font === '<font></font>' ? '' : font) + (code && code !== 'General' ? `<numFmt numFmtId="${this.format(data!)}" formatCode="${code.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')}"/>` : '') + (back ? fillXml(undefined, undefined, back) : '') + (border.left || border.right || border.top || border.bottom ? borderXml(border) : '')
    return this.out.dxfs.id(`<dxf>${xml}</dxf>`)
  }

  /** Excel's code for a number style. */
  code(name: string): string | undefined {
    let code = this.codes.get(name)
    if (code === undefined) {
      const n = this.formats.get(name)
      if (!n) return undefined
      const own = section(n), maps = kids(n, 'style:map').slice(0, 3).map((m) => ({ when: (m.a['style:condition'] ?? '').replace(/\s|value\(\)/g, ''), code: this.formats.get(m.a['style:apply-style-name'] ?? '') })).filter((m) => m.code).map((m) => ({ when: m.when, code: section(m.code!) })), whens = maps.map((m) => m.when).join()
      const text = n.name === 'number:text-style'
      code = !maps.length ? own
        : (whens === '>=0' && !text) || (whens === '>0,<0' && !text) || (text && (whens === '>0,<0,=0')) ? [...maps.map((m) => m.code), own].join(';')
        : text && whens === '>=0,<0' ? `${maps[0].code};${maps[1].code};;${own}`
        : text ? `${maps.map((m) => `[${m.when.replace('!=', '<>')}]${m.code}`).slice(0, 2).join(';')};General;${own}` : [...maps.slice(0, 2).map((m) => `[${m.when.replace('!=', '<>')}]${m.code}`), own].join(';')
      if (code.length > 255) code = 'General'
      this.codes.set(name, code)
    }
    return code
  }
}
function props(n: XmlNode): Props {
  const out: Props = {}
  for (const k of kids(n)) if (PROPERTY.test(k.name)) Object.assign(out, k.a)
  // One border for all sides replaces what an ancestor said about each.
  if (out['fo:border'] !== undefined) for (const s of ['left', 'right', 'top', 'bottom']) out[`fo:border-${s}`] ??= out['fo:border']
  return out
}

/** Codes that are the same as those of the numbers Excel has for its own formats. */
const BUILTIN: Record<string, number> = { '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11, '@': 49 }
const COLORS: Record<string, string> = { '#000000': 'Black', '#0000ff': 'Blue', '#00ffff': 'Cyan', '#00ff00': 'Green', '#ff00ff': 'Magenta', '#ff0000': 'Red', '#ffffff': 'White', '#ffff00': 'Yellow' }
const quoted = (s: string): string => (!s ? '' : /^[-+/(): ]+$/.test(s) ? s : s === '"' ? '\\"' : /^[^\w"]$/.test(s) ? (/[$€£¥]/.test(s) ? s : `\\${s}`) : `"${s.replace(/"/g, '')}"`)
const content = (n: XmlNode): string => n.kids.filter((k): k is string => typeof k === 'string').join('')
const count = (s: string | undefined, most = 30): number => Math.min(most, Math.max(0, Math.trunc(Number(s) || 0)))
/** One section of a number format. */
function section(n: XmlNode): string {
  const tint = COLORS[(kid(n, 'style:text-properties')?.a['fo:color'] ?? '').toLowerCase()], long = (k: XmlNode) => k.a['number:style'] === 'long'
  let out = '', general = false, elapsed = n.a['number:truncate-on-overflow'] === 'false'
  const whole = (k: XmlNode): string => { const min = count(k.a['number:min-integer-digits']), pad = Math.max(0, min - 1); return k.a['number:grouping'] === 'true' ? (min >= 4 ? `${'0'.repeat(min - 3)},000` : `#,${'#'.repeat(3 - Math.max(min, 0))}${'0'.repeat(min)}`) : min ? '0'.repeat(pad + 1) : '#' }
  for (const k of kids(n)) {
    switch (k.name.slice(7)) {
      case 'text': case '': out += n.name === 'number:percentage-style' ? content(k).split('%').map(quoted).join('%') : quoted(content(k)); break
      case 'number': {
        const places = k.a['number:decimal-places'], factor = Number(k.a['number:display-factor'] ?? 1), least = k.a['number:min-decimal-places']
        if (places === undefined && k.a['number:grouping'] !== 'true' && count(k.a['number:min-integer-digits']) <= 1) { out += 'General'; general = true; break }
        const d = count(places), must = least === undefined ? (k.a['number:decimal-replacement'] === '' ? 0 : d) : Math.min(d, count(least))
        // Texts between the digits, as in 000-0000: each with the number of digits after it.
        let int = whole(k)
        for (const e of kids(k, 'number:embedded-text').slice(0, 20)) {
          const after = count(e.a['number:position'])
          let i = int.length, seen = 0
          while (i > 0 && seen < after) if (/[0#]/.test(int[--i])) seen++
          if (seen === after) int = int.slice(0, i) + quoted(content(e)) + int.slice(i)
        }
        out += int + (d ? '.' + '0'.repeat(must) + '#'.repeat(d - must) : '') + ','.repeat(factor > 1 ? Math.min(3, Math.round(Math.log10(factor) / 3)) : 0)
        break
      }
      case 'scientific-number': { const every = count(k.a['number:exponent-interval'], 9), least = count(k.a['number:min-integer-digits']); out += every > 1 ? '#'.repeat(Math.max(0, every - least)) + '0'.repeat(least) : whole(k) }
        out += (count(k.a['number:decimal-places']) ? '.' + '0'.repeat(count(k.a['number:decimal-places'])) : '') + (k.a['number:forced-exponent-sign'] === 'false' ? 'E-' : 'E+') + '0'.repeat(count(k.a['number:min-exponent-digits']) || 2); break
      case 'fraction': { const by = count(k.a['number:denominator-value'], 1e6); out += (k.a['number:min-integer-digits'] === undefined ? '' : count(k.a['number:min-integer-digits']) ? '0 ' : '# ') + '?'.repeat(count(k.a['number:min-numerator-digits']) || 1) + '/' + (by || '?'.repeat(count(k.a['number:min-denominator-digits']) || 1)); break }
      case 'currency-symbol': { const s = content(k), id = LOCALES[`${k.a['number:language'] ?? ''}-${k.a['number:country'] ?? ''}`]; out += !s ? '' : s === '$' && !id ? '"$"' : `[$${s.replace(/[\]-]/g, '')}${id ? '-' + id : ''}]`; break }
      case 'day': out += long(k) ? 'dd' : 'd'; break
      case 'day-of-week': out += long(k) ? 'dddd' : 'ddd'; break
      case 'month': out += k.a['number:textual'] === 'true' ? (long(k) ? 'mmmm' : 'mmm') : long(k) ? 'mm' : 'm'; break
      case 'year': out += long(k) ? 'yyyy' : 'yy'; break
      case 'hours': out += elapsed ? (long(k) ? '[hh]' : '[h]') : long(k) ? 'hh' : 'h'; elapsed = false; break
      case 'minutes': out += elapsed ? (long(k) ? '[mm]' : '[m]') : long(k) ? 'mm' : 'm'; elapsed = false; break
      case 'seconds': { const d = count(k.a['number:decimal-places'], 3); out += (elapsed ? (long(k) ? '[ss]' : '[s]') : long(k) ? 'ss' : 's') + (d ? '.' + '0'.repeat(d) : ''); elapsed = false; break }
      case 'am-pm': out += 'AM/PM'; break
      case 'text-content': out += '@'; break
      case 'boolean': out += 'General'; general = true; break
      case 'fill-character': { const c = content(k)[0]; if (c) out += '*' + c; break }
    }
  }
  if (!out && !general) return n.name === 'number:text-style' && !kids(n).length ? '@' : ''
  return tint ? `[${tint}]${out}` : out
}
/** Languages of currency symbols, for those with a widespread one. */
const LOCALES: Record<string, string> = { 'en-US': '409', 'en-GB': '809', 'de-DE': '407', 'fr-FR': '40C', 'es-ES': 'C0A', 'it-IT': '410', 'nl-NL': '413', 'pt-PT': '816', 'pt-BR': '416', 'ja-JP': '411', 'zh-CN': '804', 'ko-KR': '412', 'ru-RU': '419', 'pl-PL': '415', 'en-CA': '1009', 'fr-CA': 'C0C', 'en-AU': 'C09', 'en-IN': '4009', 'sv-SE': '41D', 'da-DK': '406', 'nb-NO': '414', 'fi-FI': '40B', 'de-CH': '807', 'de-AT': 'C07', 'cs-CZ': '405', 'tr-TR': '41F' }

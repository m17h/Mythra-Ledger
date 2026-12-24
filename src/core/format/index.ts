/**
 * Number-format rendering (Excel format codes). OWNED BY: engine agent.
 * Used by the grid renderer and by the TEXT() function.
 *
 * Supported: General (Excel's 11-character rule), 0 # ? placeholders, thousands
 * separators and scaling commas, decimals, %, scientific (0.00E+00, ##0.0E+0),
 * fractions (# ?/?, # ??/??, # ?/8), @ text sections, "literals", \x escapes,
 * _x spacing, *x fill, up to 4 sections, [conditions], [colors] / [ColorN],
 * [$€-407] currency / locale tags, and dates/times (y m d h s, AM/PM, A/P,
 * [h]:mm:ss elapsed, .000 sub-seconds, month/minute disambiguation).
 *
 * Format codes are invariant; the separators, the built-in short date and the names of months and days come from the
 * region the texts are shown in (`locale/region.ts`), names also from a language in the code ([$-407]).
 */
import { pictureText, type CellValue } from '../model/types'
import { serialToParts } from '../model/dates'
import { namesOfCode, region, US, type DateNames, type Region } from '../locale/region'

export interface FormattedValue {
  text: string
  /** Color from a format section like [Red]; CSS hex. */
  color?: string
  /** Default alignment when the cell's horizontal alignment is 'general'. */
  align: 'left' | 'right' | 'center'
  /**
   * Fill character from a `*x` code (e.g. accounting formats). When present, the
   * renderer should repeat `fill.char` at `fill.index` in `text` to fill the cell width.
   */
  fill?: { char: string; index: number }
}

/** Excel built-in number format ids (as stored in xlsx numFmtId). */
export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@'
}

const COLORS: Record<string, string> = {
  black: '#000000',
  blue: '#0000FF',
  cyan: '#00FFFF',
  green: '#00FF00',
  magenta: '#FF00FF',
  red: '#FF0000',
  white: '#FFFFFF',
  yellow: '#FFFF00'
}

/** Excel's default 56-color palette for [ColorN]. */
const PALETTE = [
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF', '#800000', '#008000', '#000080', '#808000',
  '#800080', '#008080', '#C0C0C0', '#808080', '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
  '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF', '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99',
  '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99', '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
  '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333'
]

// ---------------------------------------------------------------------------
// General
// ---------------------------------------------------------------------------

function stripZeros(s: string): string {
  if (s.includes('e') || s.includes('E')) {
    const [m, e] = s.split(/[eE]/)
    return stripZeros(m) + 'E' + e
  }
  if (!s.includes('.')) return s
  s = s.replace(/0+$/, '')
  return s.endsWith('.') ? s.slice(0, -1) : s
}

function expForm(v: number, digits: number): string {
  const s = v.toExponential(digits)
  const [m, e] = s.split('e')
  const exp = parseInt(e, 10)
  const mant = stripZeros(m)
  return `${mant}E${exp < 0 ? '-' : '+'}${Math.abs(exp) < 10 ? '0' : ''}${Math.abs(exp)}`
}

/** Excel's "General" number rendering for a standard-width cell (max ~11 characters). */
export function formatGeneral(v: number, r: Region = region()): string {
  const s = general(v)
  return r.decimal === '.' ? s : s.replace('.', r.decimal)
}

function general(v: number): string {
  if (v === 0) return '0'
  if (!isFinite(v)) return '#NUM!'
  const a = Math.abs(v)
  const V = Math.floor(Math.log10(a))
  const width = v < 0 ? 12 : 11
  let o: string
  if (V < -4) {
    o = expForm(v, 5)
  } else if (V >= -4 && V <= -1) {
    o = stripZeros(v.toPrecision(10 + V))
    if (o.length > width) o = expForm(v, 5)
  } else if (Math.abs(V) <= 9) {
    o = stripZeros(v.toFixed(Math.max(0, 12)))
    if (o.length > width) {
      o = stripZeros(v.toPrecision(10))
      if (o.length > width) {
        // fit as many decimals as possible
        const intLen = Math.max(1, V + 1) + (v < 0 ? 1 : 0)
        const dec = Math.max(0, width - intLen - 1)
        o = stripZeros(v.toFixed(dec))
        if (o.length > width) o = expForm(v, 5)
      }
    }
  } else if (V === 10) {
    o = Math.round(v).toString()
    if (o.length > width) o = expForm(v, 5)
  } else {
    o = expForm(v, 5)
  }
  if (o.includes('e')) o = expForm(v, 5)
  return o === '-0' ? '0' : o
}

// ---------------------------------------------------------------------------
// Format compilation
// ---------------------------------------------------------------------------

type Tok =
  /** `sep`: a colon outside quotes, the separator of a time. */
  | { t: 'lit'; s: string; sep?: true }
  | { t: 'space'; s: string }
  | { t: 'fill'; s: string }
  | { t: 'digit'; s: '0' | '#' | '?' }
  | { t: 'point' }
  | { t: 'comma' }
  | { t: 'percent' }
  | { t: 'exp'; sign: '+' | '-'; s: string }
  | { t: 'slash' }
  | { t: 'text' }
  | { t: 'general' }
  | { t: 'date'; s: string }
  | { t: 'ampm'; s: string }
  | { t: 'elapsed'; s: string }
  | { t: 'subsec'; n: number }

interface Cond {
  op: string
  v: number
}

interface Section {
  toks: Tok[]
  color?: string
  cond?: Cond
  kind: 'number' | 'date' | 'text' | 'general' | 'literal'
  /** derived number info */
  hasDigits: boolean
  percent: number
  scale: number
  grouping: boolean
  exp: boolean
  fraction: boolean
  hasAmPm: boolean
  /** Months and days in the language the code names. */
  names?: DateNames
}

interface Compiled {
  sections: Section[]
  hasConditions: boolean
}

const cache = new Map<string, Compiled>()

function tokenizeSection(src: string): { toks: Tok[]; color?: string; cond?: Cond; names?: DateNames } {
  const toks: Tok[] = []
  let color: string | undefined
  let cond: Cond | undefined
  let names: DateNames | undefined
  let i = 0
  const n = src.length
  while (i < n) {
    const ch = src[i]
    const lower = ch.toLowerCase()
    if (ch === '"') {
      let j = i + 1
      let s = ''
      while (j < n && src[j] !== '"') s += src[j++]
      toks.push({ t: 'lit', s })
      i = j + 1
      continue
    }
    if (ch === '\\') {
      if (i + 1 < n) toks.push({ t: 'lit', s: src[i + 1] })
      i += 2
      continue
    }
    if (ch === '_') {
      toks.push({ t: 'space', s: ' ' })
      i += 2
      continue
    }
    if (ch === '*') {
      toks.push({ t: 'fill', s: src[i + 1] ?? ' ' })
      i += 2
      continue
    }
    if (ch === '[') {
      const j = src.indexOf(']', i)
      if (j < 0) {
        toks.push({ t: 'lit', s: src.slice(i) })
        break
      }
      const inner = src.slice(i + 1, j)
      const li = inner.toLowerCase()
      if (COLORS[li]) color = COLORS[li]
      else if (/^color\s*\d+$/i.test(inner)) {
        const k = parseInt(inner.replace(/\D/g, ''), 10)
        color = PALETTE[k - 1] ?? color
      } else if (/^(<=|>=|<>|<|>|=)\s*-?[\d.]+(e[+-]?\d+)?$/i.test(inner)) {
        const m = /^(<=|>=|<>|<|>|=)\s*(.*)$/.exec(inner)!
        cond = { op: m[1], v: parseFloat(m[2]) }
      } else if (/^(h+|m+|s+)$/i.test(inner)) {
        toks.push({ t: 'elapsed', s: li })
      } else if (inner.startsWith('$')) {
        const dash = inner.indexOf('-')
        const sym = dash >= 0 ? inner.slice(1, dash) : inner.slice(1)
        if (sym) toks.push({ t: 'lit', s: sym })
        if (dash >= 0) names = namesOfCode(inner.slice(dash + 1)) ?? names
      }
      // other bracket codes (e.g. [DBNum1]) are ignored
      i = j + 1
      continue
    }
    if (src.slice(i, i + 7).toLowerCase() === 'general') {
      toks.push({ t: 'general' })
      i += 7
      continue
    }
    if (ch === '0' || ch === '#' || ch === '?') {
      toks.push({ t: 'digit', s: ch })
      i++
      continue
    }
    if (ch === '.') {
      // sub-second placeholders directly after seconds
      const prev = lastDateTok(toks)
      if (prev && (prev.s.startsWith('s') || prev.s === 'elapsed-s') && src[i + 1] === '0') {
        let j = i + 1
        while (src[j] === '0') j++
        toks.push({ t: 'subsec', n: j - i - 1 })
        i = j
        continue
      }
      toks.push({ t: 'point' })
      i++
      continue
    }
    if (ch === ',') {
      toks.push({ t: 'comma' })
      i++
      continue
    }
    if (ch === '%') {
      toks.push({ t: 'percent' })
      i++
      continue
    }
    if ((ch === 'E' || ch === 'e') && (src[i + 1] === '+' || src[i + 1] === '-')) {
      toks.push({ t: 'exp', sign: src[i + 1] as '+' | '-', s: ch })
      i += 2
      continue
    }
    if (ch === '/') {
      toks.push({ t: 'slash' })
      i++
      continue
    }
    if (ch === '@') {
      toks.push({ t: 'text' })
      i++
      continue
    }
    const five = src.slice(i, i + 5).toLowerCase()
    if (five === 'am/pm') {
      toks.push({ t: 'ampm', s: src.slice(i, i + 5) })
      i += 5
      continue
    }
    const three = src.slice(i, i + 3).toLowerCase()
    if (three === 'a/p') {
      toks.push({ t: 'ampm', s: src.slice(i, i + 3) })
      i += 3
      continue
    }
    if ('ymdhsebg'.includes(lower)) {
      let j = i
      while (j < n && src[j].toLowerCase() === lower) j++
      const run = src.slice(i, j).toLowerCase()
      if (lower === 'g') {
        i = j
        continue
      }
      toks.push({ t: 'date', s: run })
      i = j
      continue
    }
    toks.push(ch === ':' ? { t: 'lit', s: ch, sep: true } : { t: 'lit', s: ch })
    i++
  }
  return { toks, color, cond, names }
}

function lastDateTok(toks: Tok[]): { s: string } | undefined {
  for (let k = toks.length - 1; k >= 0; k--) {
    const t = toks[k]
    if (t.t === 'date') return t
    if (t.t === 'elapsed') return { s: t.s.startsWith('s') ? 'elapsed-s' : t.s }
    if (t.t === 'digit' || t.t === 'point') return undefined
  }
  return undefined
}

function splitSections(fmt: string): string[] {
  const out: string[] = []
  let cur = ''
  let inQ = false
  let inB = false
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i]
    if (ch === '\\' && !inQ) {
      cur += ch + (fmt[i + 1] ?? '')
      i++
      continue
    }
    if (ch === '"') inQ = !inQ
    else if (!inQ && ch === '[') inB = true
    else if (!inQ && ch === ']') inB = false
    if (ch === ';' && !inQ && !inB) {
      out.push(cur)
      cur = ''
      continue
    }
    cur += ch
  }
  out.push(cur)
  return out
}

function compileSection(src: string): Section {
  const { toks, color, cond, names } = tokenizeSection(src)
  // disambiguate m (month) vs m (minute)
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k]
    if (t.t !== 'date' || t.s[0] !== 'm' || t.s.length > 2) continue
    let minute = false
    for (let b = k - 1; b >= 0; b--) {
      const p = toks[b]
      if (p.t === 'date') {
        minute = p.s[0] === 'h'
        break
      }
      if (p.t === 'elapsed') {
        minute = p.s[0] === 'h'
        break
      }
    }
    if (!minute) {
      for (let f = k + 1; f < toks.length; f++) {
        const p = toks[f]
        if (p.t === 'date') {
          minute = p.s[0] === 's'
          break
        }
        if (p.t === 'elapsed') {
          minute = p.s[0] === 's'
          break
        }
      }
    }
    if (minute) toks[k] = { t: 'date', s: t.s === 'm' ? 'n' : 'nn' }
  }
  const hasDate = toks.some((t) => t.t === 'date' || t.t === 'elapsed' || t.t === 'ampm')
  // a point alone shows the whole part ("x." gives x1235.)
  const hasDigits = toks.some((t) => t.t === 'digit' || (t.t === 'point' && !hasDate))
  const hasText = toks.some((t) => t.t === 'text')
  const hasGeneral = toks.some((t) => t.t === 'general')
  const kind: Section['kind'] = hasDate ? 'date' : hasGeneral ? 'general' : hasDigits ? 'number' : hasText ? 'text' : 'literal'
  let percent = 0
  let scale = 0
  let grouping = false
  let exp = false
  let fraction = false
  if (kind === 'number') {
    // grouping: comma between digit placeholders; scaling: commas after the last integer placeholder
    let lastDigit = -1
    let firstDigit = -1
    let pointAt = toks.findIndex((t) => t.t === 'point')
    for (let k = 0; k < toks.length; k++) {
      const t = toks[k]
      if (t.t === 'digit') {
        if (firstDigit < 0) firstDigit = k
        lastDigit = k
      }
      if (t.t === 'percent') percent++
      if (t.t === 'exp') exp = true
      if (t.t === 'slash') fraction = true
    }
    if (pointAt < 0) pointAt = toks.length
    const intEnd = Math.min(pointAt, exp ? toks.findIndex((t) => t.t === 'exp') : toks.length)
    let lastIntDigit = -1
    for (let k = 0; k < intEnd; k++) if (toks[k].t === 'digit') lastIntDigit = k
    for (let k = 0; k < toks.length; k++) {
      if (toks[k].t !== 'comma') continue
      const before = toks.slice(0, k).some((t) => t.t === 'digit')
      const after = toks.slice(k + 1, intEnd).some((t) => t.t === 'digit')
      if (before && after && k < intEnd) grouping = true
      else if (before) {
        // scaling comma: directly following a digit (possibly other scaling commas)
        let p = k - 1
        while (p >= 0 && toks[p].t === 'comma') p--
        if (p >= 0 && toks[p].t === 'digit' && (p === lastIntDigit || p === lastDigit)) scale++
      }
    }
    void firstDigit
  }
  return {
    toks,
    color,
    cond,
    kind,
    hasDigits,
    percent,
    scale,
    grouping,
    exp,
    fraction,
    hasAmPm: toks.some((t) => t.t === 'ampm'),
    names
  }
}

/** The codes that stand for a setting of the system: long date and time, and the built-in dates (ids 14 and 22). */
function systemCode(fmt: string, r: Region): string {
  if (fmt.includes('[$-')) {
    if (/\[\$-(F800|x-sysdate)\]/i.test(fmt)) return r.longDate
    if (/\[\$-(F400|x-systime)\]/i.test(fmt)) return r.longTime
  }
  if (r === US) return fmt
  if (fmt === 'm/d/yyyy') return r.shortDate
  if (fmt === 'm/d/yyyy h:mm') return `${r.shortDate} ${r.longTime.startsWith('hh') ? 'hh' : 'h'}:mm`
  // Built-in 15 to 17: the day as the short date has it; in German with a dot in place of the first hyphen.
  if (fmt === 'd-mmm-yy' || fmt === 'd-mmm' || fmt === 'mmm-yy') return r.tag.startsWith('de') ? fmt.replace('d-', 'dd. ').replace('-', ' ') : /dd/.test(r.shortDate) ? fmt.replace('d-', 'dd-') : fmt
  return fmt
}

function compile(fmt: string, r: Region = US): Compiled {
  const code = systemCode(fmt, r)
  let c = cache.get(code)
  if (c) return c
  const sections = splitSections(code).slice(0, 4).map(compileSection)
  c = { sections, hasConditions: sections.some((s) => s.cond) }
  if (cache.size > 2000) cache.clear()
  cache.set(code, c)
  return c
}

/** A count for a message, with the signs of the region. */
export const countText = (n: number): string => formatNumber(n, Number.isInteger(n) ? '#,##0' : '#,##0.###').text
/** A moment for a message or a report, by the clock of this computer. */
export function momentText(d: Date, time = true): string {
  const r = region(), serial = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) / 86400000 + 25569
  return formatNumber(serial, 'm/d/yyyy').text + (time ? ` ${formatNumber(serial, r.longTime).text}` : '')
}

/** The time of day for a list, without seconds. */
export const clockText = (d: Date): string => formatNumber((d.getHours() * 60 + d.getMinutes()) / 1440, region().longTime.replace(/:ss/, '')).text

/** The parts of a format code, for writers of other file formats. */
export const formatSections = (fmt: string): readonly Section[] => compile(fmt).sections
export type { Section as FormatSection }

// ---------------------------------------------------------------------------
// Number rendering
// ---------------------------------------------------------------------------

/** Decimal digits of |v| rounded half-up to `frac` decimals (15 significant digits, like Excel). */
function decimalParts(v: number, frac: number): { int: string; frac: string } {
  const a = Math.abs(v)
  if (a === 0) return { int: '', frac: '0'.repeat(frac) }
  const p = a.toPrecision(15)
  let mant = p
  let e = 0
  const ei = p.indexOf('e')
  if (ei >= 0) {
    mant = p.slice(0, ei)
    e = parseInt(p.slice(ei + 1), 10)
  }
  const dot = mant.indexOf('.')
  let digits = mant.replace('.', '')
  let point = (dot < 0 ? mant.length : dot) + e // digits before the decimal point
  // strip leading zeros
  while (digits.length > 1 && digits[0] === '0') {
    digits = digits.slice(1)
    point--
  }
  const keep = point + frac
  if (keep < 0) return { int: '', frac: '0'.repeat(frac) }
  if (keep < digits.length) {
    const roundUp = digits.charCodeAt(keep) >= 53 // '5'
    let d = digits.slice(0, keep).split('').map((x) => x.charCodeAt(0) - 48)
    if (roundUp) {
      let k = d.length - 1
      while (k >= 0) {
        if (d[k] === 9) {
          d[k] = 0
          k--
        } else {
          d[k]++
          break
        }
      }
      if (k < 0) {
        d = [1, ...d]
        point++
      }
    }
    digits = d.join('')
  }
  const total = point + frac
  if (digits.length < total) digits = digits + '0'.repeat(total - digits.length)
  let intPart = point > 0 ? digits.slice(0, point) : ''
  let fracPart = point >= 0 ? digits.slice(point, point + frac) : ('0'.repeat(-point) + digits).slice(0, frac)
  intPart = intPart.replace(/^0+/, '')
  if (fracPart.length < frac) fracPart = fracPart.padEnd(frac, '0')
  return { int: intPart, frac: fracPart }
}

/** Fill integer placeholders (right-aligned) with digits. */
function renderIntegerPlaceholders(toks: Tok[], digits: string, grouping: boolean, sep = ',', indian = false): string[] {
  // A sign after the digit that has `i` others behind it.
  const parted = (i: number) => (indian ? i === 3 || (i > 3 && i % 2 === 1) : i > 0 && i % 3 === 0)
  // returns per-token output strings
  const idx: number[] = []
  toks.forEach((t, k) => t.t === 'digit' && idx.push(k))
  const P = idx.length
  const out = toks.map((t) => (t.t === 'lit' || t.t === 'space' ? (t as { s: string }).s : ''))
  if (!P) return out
  const len = digits.length
  for (let j = 0; j < P; j++) {
    const i = P - 1 - j // position from the right
    const ph = (toks[idx[j]] as { s: string }).s
    let ch: string
    if (i < len) ch = digits[len - 1 - i]
    else ch = ph === '0' ? '0' : ph === '?' ? ' ' : ''
    let s = ch
    if (grouping && parted(i) && ch !== '' && ch !== ' ') s = ch + sep
    if (j === 0 && len > P) {
      // overflow digits go before the leftmost placeholder
      const extra = digits.slice(0, len - P)
      if (grouping) {
        let e = ''
        for (let q = 0; q < extra.length; q++) {
          const pos = len - 1 - q
          e += extra[q]
          if (parted(pos)) e += sep
        }
        s = e + s
      } else s = extra + s
    }
    out[idx[j]] = s
  }
  return out
}

function renderFraction(sec: Section, v: number): string {
  const toks = sec.toks
  const slash = toks.findIndex((t) => t.t === 'slash')
  // denominator: digit placeholders or a literal number after the slash
  let k = slash + 1
  let denDigits = 0
  let fixedDen = ''
  while (k < toks.length) {
    const t = toks[k]
    if (t.t === 'digit') {
      if (fixedDen) break
      denDigits++
    } else if (t.t === 'lit' && /\d/.test(t.s) && !denDigits) fixedDen += t.s
    else break
    k++
  }
  const denEnd = k
  // numerator placeholders: run of digits right before the slash
  let ns = slash - 1
  while (ns >= 0 && toks[ns].t === 'digit') ns--
  const numStart = ns + 1
  // integer part: digit placeholders before the numerator separated by a literal/space
  let intEnd = numStart
  while (intEnd > 0 && toks[intEnd - 1].t !== 'digit') intEnd--
  const hasInt = intEnd > 0 && toks.slice(0, intEnd).some((t) => t.t === 'digit')
  let whole = hasInt ? Math.floor(v) : 0
  const frac = hasInt ? v - whole : v
  let num = 0
  let den = 1
  if (fixedDen) {
    den = parseInt(fixedDen, 10) || 1
    num = Math.round(frac * den)
  } else {
    const maxDen = Math.pow(10, Math.max(1, denDigits)) - 1
    let best = Infinity
    for (let d = 1; d <= maxDen; d++) {
      const nn = Math.round(frac * d)
      const err = Math.abs(frac - nn / d)
      if (err < best - 1e-15) {
        best = err
        num = nn
        den = d
        if (err === 0) break
      }
    }
  }
  if (hasInt && num === den) {
    whole += 1
    num = 0
  }
  if (!hasInt) {
    num = num + whole * den
  }
  const intToks = toks.slice(0, intEnd)
  const out: string[] = []
  if (hasInt) {
    const showWhole = whole !== 0 || num === 0
    const digits = showWhole ? String(whole) : ''
    out.push(...renderIntegerPlaceholders(intToks, whole === 0 && !showWhole ? '' : digits, false))
  } else out.push(...intToks.map((t) => (t.t === 'lit' || t.t === 'space' ? t.s : '')))
  for (let q = intEnd; q < numStart; q++) {
    const t = toks[q]
    if (t.t === 'lit' || t.t === 'space') out.push(t.s)
  }
  const numToks = toks.slice(numStart, slash)
  const blankFrac = hasInt && num === 0
  if (blankFrac) {
    const width = numToks.length + 1 + (fixedDen ? fixedDen.length : denDigits)
    out.push(' '.repeat(width))
  } else {
    const ns2 = String(num)
    out.push(ns2.length >= numToks.length ? ns2 : padLeftPlaceholders(numToks, ns2))
    out.push('/')
    const ds = String(den)
    if (fixedDen) out.push(ds)
    else {
      const denToks = toks.slice(slash + 1, denEnd)
      out.push(ds.length >= denToks.length ? ds : padRightPlaceholders(denToks, ds))
    }
  }
  for (let q = denEnd; q < toks.length; q++) {
    const t = toks[q]
    if (t.t === 'lit' || t.t === 'space') out.push(t.s)
  }
  return out.join('')
}

function padLeftPlaceholders(phs: Tok[], s: string): string {
  let out = s
  for (let i = phs.length - s.length - 1; i >= 0; i--) {
    const p = (phs[i] as { s: string }).s
    out = (p === '0' ? '0' : p === '?' ? ' ' : '') + out
  }
  return out
}

function padRightPlaceholders(phs: Tok[], s: string): string {
  let out = s
  for (let i = s.length; i < phs.length; i++) {
    const p = (phs[i] as { s: string }).s
    out += p === '0' ? '0' : p === '?' ? ' ' : ''
  }
  return out
}

function renderNumber(sec: Section, value: number, fill: { char: string; index: number; zero?: boolean }, r: Region): string {
  let v = Math.abs(value)
  v *= Math.pow(100, sec.percent)
  if (sec.scale) v /= Math.pow(1000, sec.scale)
  const toks = sec.toks
  if (sec.fraction) return renderFraction(sec, v)
  const pointAt = toks.findIndex((t) => t.t === 'point')
  const expAt = toks.findIndex((t) => t.t === 'exp')
  const intEnd = pointAt >= 0 ? pointAt : expAt >= 0 ? expAt : toks.length
  const fracEnd = expAt >= 0 ? expAt : toks.length
  const fracToks = pointAt >= 0 ? toks.slice(pointAt + 1, fracEnd) : []
  const fracCount = fracToks.filter((t) => t.t === 'digit').length
  let exponent = 0
  if (sec.exp) {
    const intPh = toks.slice(0, intEnd).filter((t) => t.t === 'digit').length
    if (v !== 0) {
      exponent = Math.floor(Math.log10(v))
      if (intPh > 1) {
        // engineering-style: exponent multiple of the integer placeholder count
        exponent = Math.floor(exponent / intPh) * intPh
      } else if (intPh === 1) {
        // keep one integer digit
      } else exponent += 1
      let m = v / Math.pow(10, exponent)
      // rounding may push mantissa to 10
      const dp = decimalParts(m, fracCount)
      const intLimit = intPh > 1 ? intPh : 1
      if (dp.int.length > intLimit) {
        exponent += intPh > 1 ? intPh : 1
        m = v / Math.pow(10, exponent)
      }
      v = m
    }
  }
  const parts = decimalParts(v, fracCount)
  fill.zero = !/[1-9]/.test(parts.int + parts.frac)
  const intToks = toks.slice(0, intEnd)
  const intOut = renderIntegerPlaceholders(intToks, parts.int, sec.grouping, r.thousands, r.indian)
  // fraction digits with trailing-zero handling
  const fracOut: string[] = fracToks.map((t) => (t.t === 'lit' || t.t === 'space' ? t.s : ''))
  const fIdx: number[] = []
  fracToks.forEach((t, k) => t.t === 'digit' && fIdx.push(k))
  let trailing = true
  for (let q = fIdx.length - 1; q >= 0; q--) {
    const ph = (fracToks[fIdx[q]] as { s: string }).s
    const d = parts.frac[q] ?? '0'
    if (trailing && d === '0' && ph !== '0') {
      fracOut[fIdx[q]] = ph === '?' ? ' ' : ''
      continue
    }
    trailing = false
    fracOut[fIdx[q]] = d
  }
  let out = ''
  const emit = (s: string) => (out += s)
  for (let k = 0; k < intEnd; k++) {
    const t = toks[k]
    if (t.t === 'fill' && fill) {
      fill.char = t.s
      fill.index = out.length
      continue
    }
    if (t.t === 'percent') emit('%')
    else if (t.t === 'general') emit(formatGeneral(v, r))
    else emit(intOut[k])
  }
  if (pointAt >= 0) {
    if (!intToks.some((t) => t.t === 'digit')) emit(parts.int)
    emit(r.decimal)
    for (let k = 0; k < fracToks.length; k++) {
      const t = fracToks[k]
      if (t.t === 'percent') emit('%')
      else if (t.t === 'fill' && fill) {
        fill.char = t.s
        fill.index = out.length
      } else emit(fracOut[k])
    }
  }
  if (expAt >= 0) {
    const et = toks[expAt] as { sign: '+' | '-'; s: string }
    const rest = toks.slice(expAt + 1)
    const expDigitsCount = rest.filter((t) => t.t === 'digit').length
    const sign = exponent < 0 ? '-' : et.sign === '+' ? '+' : ''
    emit(et.s.toUpperCase() === 'E' ? et.s : 'E')
    emit(sign)
    let es = String(Math.abs(exponent))
    if (es.length < expDigitsCount) {
      const phs = rest.filter((t) => t.t === 'digit')
      es = padLeftPlaceholders(phs, es)
    }
    let emitted = false
    for (const t of rest) {
      if (t.t === 'digit') {
        if (!emitted) emit(es)
        emitted = true
      } else if (t.t === 'lit' || t.t === 'space') emit(t.s)
      else if (t.t === 'percent') emit('%')
    }
  }
  return out
}

// ---------------------------------------------------------------------------
// Date rendering
// ---------------------------------------------------------------------------

function renderDate(sec: Section, serial: number, fill: { char: string; index: number } | null, r: Region): string {
  if (serial < 0 || serial > 2958465.99999999) return '#'.repeat(11)
  const sub = sec.toks.find((t) => t.t === 'subsec') as { n: number } | undefined
  const digits = sub ? sub.n : 0
  const unit = 86400 * Math.pow(10, digits)
  const rounded = Math.round(serial * unit) / unit
  const p = serialToParts(rounded)
  // Excel renders serial 0 (e.g. a date-formatted reference to a blank cell) as the fictitious
  // 0-Jan-1900 rather than 31-Dec-1899.
  if (Math.floor(rounded) === 0) {
    p.year = 1900
    p.month = 1
    p.day = 0
  }
  const totalSeconds = Math.round(rounded * 86400 * Math.pow(10, digits)) / Math.pow(10, digits)
  let out = ''
  const pad2 = (n: number) => (n < 10 ? '0' + n : String(n))
  const h12 = sec.hasAmPm
  const names = sec.names ?? r
  for (const t of sec.toks) {
    switch (t.t) {
      case 'lit':
        out += t.sep ? r.timeSep : t.s
        break
      case 'space':
        out += t.s
        break
      case 'fill':
        if (fill) {
          fill.char = t.s
          fill.index = out.length
        }
        break
      case 'date': {
        const s = t.s
        switch (s[0]) {
          case 'y':
          case 'e':
            out += s.length <= 2 && s[0] === 'y' ? pad2(p.year % 100) : String(p.year)
            break
          case 'b':
            out += s.length <= 2 ? pad2((p.year + 543) % 100) : String(p.year + 543)
            break
          case 'm':
            if (s.length === 1) out += String(p.month)
            else if (s.length === 2) out += pad2(p.month)
            else if (s.length === 3) out += names.monthsShort[p.month - 1]
            else if (s.length === 5) out += names.months[p.month - 1][0]
            else out += names.months[p.month - 1]
            break
          case 'n':
            out += s.length === 1 ? String(p.minute) : pad2(p.minute)
            break
          case 'd':
            if (s.length === 1) out += String(p.day)
            else if (s.length === 2) out += pad2(p.day)
            else if (s.length === 3) out += names.daysShort[(Math.floor(rounded) + 6) % 7]
            else out += names.days[(Math.floor(rounded) + 6) % 7]
            break
          case 'h': {
            let h = p.hour
            if (h12) h = h % 12 === 0 ? 12 : h % 12
            out += s.length === 1 ? String(h) : pad2(h)
            break
          }
          case 's':
            out += s.length === 1 ? String(p.second) : pad2(p.second)
            break
        }
        break
      }
      case 'elapsed': {
        const s = t.s
        const secs = Math.floor(totalSeconds + 1e-9)
        const val = s[0] === 'h' ? Math.floor(secs / 3600) : s[0] === 'm' ? Math.floor(secs / 60) : secs
        out += String(val).padStart(s.length, '0')
        break
      }
      case 'subsec': {
        const f = t.n >= 3 ? String(p.ms).padStart(3, '0').padEnd(t.n, '0') : String(Math.min(Math.pow(10, t.n) - 1, Math.round(p.ms / Math.pow(10, 3 - t.n)))).padStart(t.n, '0')
        out += r.decimal + f
        break
      }
      case 'ampm': {
        const pm = p.hour >= 12
        const s = t.s
        if (s.length === 5) {
          const own = pm ? names.pm : names.am
          out += s[0] === 'a' || s[0] === 'p' ? own.toLowerCase() : own
        }
        else out += s[0] === 'a' ? (pm ? 'p' : 'a') : pm ? 'P' : 'A'
        break
      }
      case 'digit':
        out += t.s === '0' ? '0' : ''
        break
      case 'point':
        out += '.'
        break
      case 'slash':
        out += r.dateSep
        break
      case 'comma':
        out += ','
        break
      case 'percent':
        out += '%'
        break
      case 'exp':
        out += t.s + t.sign
        break
      case 'text':
        break
      default:
        break
    }
  }
  return out
}

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

function condMatch(c: Cond, v: number): boolean {
  switch (c.op) {
    case '<':
      return v < c.v
    case '<=':
      return v <= c.v
    case '>':
      return v > c.v
    case '>=':
      return v >= c.v
    case '=':
      return v === c.v
    case '<>':
      return v !== c.v
  }
  return false
}

function pickNumberSection(c: Compiled, v: number): { sec: Section; abs: boolean } | null {
  const ss = c.sections
  if (c.hasConditions) {
    const s0 = ss[0]
    const s1 = ss[1]
    if (s0?.cond && condMatch(s0.cond, v)) return { sec: s0, abs: false }
    if (s1?.cond && condMatch(s1.cond, v)) return { sec: s1, abs: s1.cond.op.startsWith('<') && s1.cond.v <= 0 }
    if (s0?.cond && s1?.cond) return ss[2] ? { sec: ss[2], abs: false } : null
    if (s0?.cond && !s1?.cond) return s1 ? { sec: s1, abs: false } : null
    return { sec: s0, abs: false }
  }
  const numeric = ss.length >= 4 ? ss.slice(0, 3) : ss.filter((s, i) => !(i === ss.length - 1 && s.kind === 'text' && i > 0))
  if (v > 0 || (v === 0 && numeric.length < 3)) return { sec: numeric[0] ?? ss[0], abs: false }
  if (v < 0) return numeric.length >= 2 ? { sec: numeric[1], abs: true } : { sec: numeric[0] ?? ss[0], abs: false }
  return { sec: numeric[2], abs: false }
}

/**
 * Format a number with a format code. Returns text plus optional color / fill.
 * `value` must be a finite number.
 */
export function formatNumber(value: number, fmt: string, r: Region = region()): { text: string; color?: string; fill?: { char: string; index: number } } {
  const c = compile(fmt, r)
  const pick = pickNumberSection(c, value)
  if (!pick) return { text: '#'.repeat(11) }
  const { sec, abs } = pick
  const fill: { char: string; index: number; zero?: boolean } = { char: '', index: -1 }
  let text: string
  switch (sec.kind) {
    case 'general': {
      const parts: string[] = []
      for (const t of sec.toks) {
        if (t.t === 'general') parts.push(formatGeneral(abs ? Math.abs(value) : value, r))
        else if (t.t === 'lit' || t.t === 'space') parts.push(t.s)
        else if (t.t === 'fill') {
          fill.char = t.s
          fill.index = parts.join('').length
        }
      }
      text = parts.join('')
      break
    }
    case 'date':
      text = renderDate(sec, value, fill, r)
      break
    case 'text':
      // a pure text section applied to a number shows the number in General
      text = sec.toks.map((t) => (t.t === 'text' ? formatGeneral(value, r) : t.t === 'lit' || t.t === 'space' ? t.s : '')).join('')
      break
    case 'literal':
      text = sec.toks.map((t) => (t.t === 'lit' || t.t === 'space' ? t.s : t.t === 'percent' ? '%' : '')).join('')
      if (!abs && value < 0 && c.sections.length === 1 && text) text = '-' + text
      break
    default: {
      text = renderNumber(sec, value, fill, r)
      const negative = value < 0 && !abs
      if (negative && !fill.zero) {
        // Excel puts the minus sign in front of everything (e.g. -$5.00); what rounds to 0 has none
        text = '-' + text
        if (fill.index >= 0) fill.index++
      }
    }
  }
  return { text, color: sec.color, fill: fill.index >= 0 ? { char: fill.char, index: fill.index } : undefined }
}

/** Apply a format's text section to a string value. */
function formatText(text: string, fmt: string): { text: string; color?: string; fill?: { char: string; index: number } } {
  const c = compile(fmt)
  const ss = c.sections
  let sec: Section | undefined
  if (ss.length >= 4) sec = ss[3]
  else sec = ss.find((s) => s.kind === 'text')
  if (!sec) return { text }
  const fill = { char: '', index: -1 }
  let out = ''
  for (const t of sec.toks) {
    if (t.t === 'text') out += text
    else if (t.t === 'lit' || t.t === 'space') out += t.s
    else if (t.t === 'fill') {
      fill.char = t.s
      fill.index = out.length
    }
  }
  return { text: out, color: sec.color, fill: fill.index >= 0 ? { char: fill.char, index: fill.index } : undefined }
}

/** True when the format renders numbers as dates/times. */
export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt || fmt === 'General') return false
  const c = compile(fmt)
  return c.sections[0]?.kind === 'date'
}

/** True when the format shows only a time of day (no date parts). */
export function isTimeFormat(fmt: string | undefined): boolean {
  if (!isDateFormat(fmt)) return false
  const sec = compile(fmt!).sections[0]
  return !sec.toks.some((t) => t.t === 'date' && 'ydmeb'.includes(t.s[0]))
}

/** Text rendering used by TEXT(value, format_text). Strings that look numeric are formatted as numbers. */
export function formatValue(value: CellValue, fmt: string, r: Region = region()): string {
  if (value === null) value = 0
  if (typeof value === 'boolean') return formatText(value ? 'TRUE' : 'FALSE', fmt).text
  if (typeof value === 'object') return value.picture ? pictureText(value.picture) : value.code
  if (typeof value === 'string') return formatText(value, fmt).text
  if (!fmt || /^general$/i.test(fmt)) return formatGeneral(value, r)
  return formatNumber(value, fmt, r).text
}

/** Render a cell value for display with its number format. */
export function formatCellValue(value: CellValue, numberFormat?: string, region_: Region = region()): FormattedValue {
  if (value === null) return { text: '', align: 'left' }
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', align: 'center' }
  if (typeof value === 'object') return { text: value.picture ? pictureText(value.picture) : value.code, align: 'center' }
  const fmt = numberFormat && numberFormat !== 'General' ? numberFormat : ''
  if (typeof value === 'string') {
    if (!fmt) return { text: value, align: 'left' }
    const r = formatText(value, fmt)
    return { text: r.text, color: r.color, fill: r.fill, align: 'left' }
  }
  if (!isFinite(value)) return { text: '#NUM!', align: 'center' }
  if (!fmt) return { text: formatGeneral(value, region_), align: 'right' }
  const r = formatNumber(value, fmt, region_)
  return { text: r.text, color: r.color, fill: r.fill, align: 'right' }
}

/** Resolve a built-in numFmtId to its format code (undefined if unknown). */
export function builtinFormat(id: number): string | undefined {
  return BUILTIN_FORMATS[id]
}

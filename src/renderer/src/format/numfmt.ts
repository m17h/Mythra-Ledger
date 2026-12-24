/**
 * Number-format helpers for the ribbon (presets, increase/decrease decimals).
 * Pure TS (no DOM) — unit tested.
 */

import { formatNumber } from '@core/format'
import { accountingCode, currencyCode, region, US, type Region } from '@core/locale/region'

export interface FormatPreset {
  id: string
  label: string
  format: string
}

const US_PRESETS: FormatPreset[] = [
  { id: 'general', label: 'General', format: 'General' },
  { id: 'number', label: 'Number', format: '0.00' },
  { id: 'currency', label: 'Currency', format: '"$"#,##0.00' },
  { id: 'accounting', label: 'Accounting', format: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)' },
  { id: 'shortDate', label: 'Short Date', format: 'm/d/yyyy' },
  { id: 'longDate', label: 'Long Date', format: 'dddd, mmmm d, yyyy' },
  { id: 'time', label: 'Time', format: 'h:mm:ss AM/PM' },
  { id: 'percent', label: 'Percentage', format: '0.00%' },
  { id: 'fraction', label: 'Fraction', format: '# ?/?' },
  { id: 'scientific', label: 'Scientific', format: '0.00E+00' },
  { id: 'text', label: 'Text', format: '@' }
]

/** The formats offered, with the currency and the long date and time of the region. */
export function formatPresets(r: Region = region()): FormatPreset[] {
  if (r === US) return US_PRESETS
  const own: Record<string, string> = { currency: currencyCode(undefined, r), accounting: accountingCode(undefined, r), longDate: '[$-F800]dddd, mmmm dd, yyyy', time: '[$-F400]h:mm:ss AM/PM' }
  return US_PRESETS.map((p) => (own[p.id] ? { ...p, format: own[p.id] } : p))
}

/** Formats of a list with their examples ("Currency ($1,234.56)") as the region writes them. */
export function regionalFormats(list: [string, string][]): [string, string][] {
  const r = region()
  if (r === US) return list
  return list.map(([code, label]) => {
    const own = code.includes('$') ? currencyCode(/\.0/.test(code) ? undefined : 0, r) : code
    const at = label.indexOf(' (')
    if (at < 0) return [own, label]
    const example = /[dy]/i.test(code) ? 45365 : /%/.test(code) ? 0.1234 : 1234.56
    return [own, `${label.slice(0, at)} (${formatNumber(example, own).text})`]
  })
}

export const COMMA_STYLE = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'

/** Identify which preset a format belongs to (for the ribbon dropdown label). */
export function presetFor(fmt: string | undefined): FormatPreset | undefined {
  const f = fmt ?? 'General', FORMAT_PRESETS = formatPresets()
  const exact = FORMAT_PRESETS.find((p) => p.format === f)
  if (exact) return exact
  if (/^\[\$-F[48]00\]/i.test(f)) return FORMAT_PRESETS.find((p) => p.id === (f[4] === '8' ? 'longDate' : 'time'))
  if (/%/.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'percent')
  if (/E[+-]/i.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'scientific')
  if (/_\(.*\*|_-.*\*/.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'accounting')
  if (/[$€£¥₹₺₽₩]/.test(f) || (region() !== US && f.includes(`"${region().currency.symbol}"`))) return FORMAT_PRESETS.find((p) => p.id === 'currency')
  if (/[dy]/i.test(f.replace(/"[^"]*"/g, '')) || /mmm/i.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'shortDate')
  if (/h+:mm/i.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'time')
  if (/\?\/\?/.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'fraction')
  if (/[0#]/.test(f)) return FORMAT_PRESETS.find((p) => p.id === 'number')
  return undefined
}

function decimalsOf(n: number): number {
  if (!isFinite(n) || Number.isInteger(n)) return 0
  const s = String(n)
  if (s.includes('e')) return Math.min(10, Math.max(0, -Math.floor(Math.log10(Math.abs(n))) + 2))
  return Math.min(10, (s.split('.')[1] ?? '').length)
}

function adjustSection(sec: string, delta: number): string {
  if (sec === '' || sec === '@' || /^"[^"]*"$/.test(sec)) return sec
  // find the last run of digit placeholders not inside quotes
  let out = ''
  let i = 0
  const tokens: { text: string; quoted: boolean }[] = []
  while (i < sec.length) {
    if (sec[i] === '"') {
      const j = sec.indexOf('"', i + 1)
      const end = j < 0 ? sec.length : j + 1
      tokens.push({ text: sec.slice(i, end), quoted: true })
      i = end
    } else if (sec[i] === '\\' || sec[i] === '_' || sec[i] === '*') {
      tokens.push({ text: sec.slice(i, i + 2), quoted: true })
      i += 2
    } else if (sec[i] === '[') {
      const j = sec.indexOf(']', i)
      const end = j < 0 ? sec.length : j + 1
      tokens.push({ text: sec.slice(i, end), quoted: true })
      i = end
    } else {
      let j = i
      while (j < sec.length && !'"\\_*['.includes(sec[j])) j++
      tokens.push({ text: sec.slice(i, j), quoted: false })
      i = j
    }
  }
  // locate the token containing the main number (with the decimal point, or last digits before E/%)
  let idx = -1
  for (let k = tokens.length - 1; k >= 0; k--) if (!tokens[k].quoted && /[0#?]/.test(tokens[k].text)) { idx = k; break }
  if (idx < 0) return sec
  for (let k = 0; k < tokens.length; k++) if (!tokens[k].quoted && tokens[k].text.includes('.') && /[0#?]/.test(tokens[k].text)) { idx = k; break }
  let t = tokens[idx].text
  const ePos = t.search(/E[+-]/i)
  const mant = ePos >= 0 ? t.slice(0, ePos) : t
  const rest = ePos >= 0 ? t.slice(ePos) : ''
  let m: string
  const dot = mant.indexOf('.')
  if (dot >= 0) {
    const intPart = mant.slice(0, dot)
    const frac = mant.slice(dot + 1)
    const fm = /^([0#?]*)(.*)$/.exec(frac)!
    let digits = fm[1].length + delta
    if (digits <= 0) m = intPart + fm[2]
    else m = intPart + '.' + '0'.repeat(digits) + fm[2]
    void digits
  } else if (delta > 0) {
    // insert after the last placeholder
    const lm = /^(.*[0#?])([^0#?]*)$/.exec(mant)
    m = lm ? lm[1] + '.' + '0'.repeat(delta) + lm[2] : mant
  } else m = mant
  t = m + rest
  tokens[idx] = { text: t, quoted: false }
  out = tokens.map((x) => x.text).join('')
  return out
}

/** Increase (delta>0) or decrease decimals of a number format. `sample` is used when format is General. */
export function adjustDecimals(fmt: string | undefined, delta: number, sample: unknown): string {
  const f = fmt && fmt !== 'General' ? fmt : null
  if (!f) {
    const d = typeof sample === 'number' ? decimalsOf(sample) : 0
    const n = Math.max(0, d + delta)
    return n > 0 ? '0.' + '0'.repeat(n) : '0'
  }
  return f.split(';').map((s) => adjustSection(s, delta)).join(';')
}

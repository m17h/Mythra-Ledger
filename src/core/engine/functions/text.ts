/** Text functions. */
import { formatNumber, formatValue } from '../../format'
import { invariantCode, localFormula } from '../../locale/formulaText'
import { currencyCode, userRegion } from '../../locale/region'
import type { Ctx } from '../evaluator'
import { parseNumber, toText, wildcardRegex } from '../values'
import { compileRegex, expandReplacement } from './regex'
import { define, alias } from './registry'
import { ERR, isErr, Matrix, RefValue, bool, boolOr, firstOrEach, flatten, int, intOr, num, numOr, option, str, type Scalar, type Value } from './helpers'

const C = 'Text'
const MAX_LEN = 32767

function limit(s: string): string {
  if (s.length > MAX_LEN) throw ERR.VALUE
  return s
}

// Windows-1252 code points 128..159
const CP1252: Record<number, number> = {
  128: 0x20ac, 130: 0x201a, 131: 0x0192, 132: 0x201e, 133: 0x2026, 134: 0x2020, 135: 0x2021, 136: 0x02c6, 137: 0x2030, 138: 0x0160,
  139: 0x2039, 140: 0x0152, 142: 0x017d, 145: 0x2018, 146: 0x2019, 147: 0x201c, 148: 0x201d, 149: 0x2022, 150: 0x2013, 151: 0x2014,
  152: 0x02dc, 153: 0x2122, 154: 0x0161, 155: 0x203a, 156: 0x0153, 158: 0x017e, 159: 0x0178
}
const CP1252_REV: Record<number, number> = Object.fromEntries(Object.entries(CP1252).map(([k, v]) => [v, Number(k)]))

/** Text of a scalar for concatenation (errors throw). */
function textOf(v: Scalar): string {
  const t = toText(v)
  if (isErr(t)) throw t
  return t
}

/** Flatten values for CONCAT/TEXTJOIN (range blanks become ""). */
function textsOf(args: Value[], ctx: Ctx): string[] {
  const out: string[] = []
  for (const a of args) {
    if (a === undefined) continue
    for (const v of flatten(a, ctx)) out.push(textOf(v))
  }
  return out
}

function delimiters(v: Value | undefined, ctx: Ctx): string[] {
  if (v === undefined) return []
  const out = flatten(v, ctx).map((x) => textOf(x))
  if (out.includes('')) throw ERR.VALUE
  return out
}

function findNth(text: string, delims: string[], n: number, ci: boolean, fromEnd: boolean, matchEnd: boolean): { start: number; len: number } | null {
  const hay = ci ? text.toLowerCase() : text
  const ds = ci ? delims.map((d) => d.toLowerCase()) : delims
  const hits: { start: number; len: number }[] = []
  let i = 0
  while (i <= hay.length) {
    let best: { start: number; len: number } | null = null
    for (const d of ds) {
      const p = hay.indexOf(d, i)
      if (p >= 0 && (!best || p < best.start)) best = { start: p, len: d.length }
    }
    if (!best) break
    hits.push(best)
    i = best.start + Math.max(1, best.len)
  }
  if (matchEnd) {
    if (fromEnd) hits.unshift({ start: 0, len: 0 })
    else hits.push({ start: text.length, len: 0 })
  }
  if (fromEnd) {
    const k = hits.length - n
    return k >= 0 ? hits[k] : null
  }
  return n - 1 < hits.length ? hits[n - 1] : null
}

function textBeforeAfter(args: Value[], after: boolean, ctx: Ctx): Scalar {
  const [t, d, inst, mm, me, nf] = args as [Scalar, Value, ...Scalar[]]
  const text = str(t)
  const delims = flatten(d, ctx).map(textOf)
  let n = intOr(inst, 1)
  if (n === 0 || Math.abs(n) > text.length + 1) throw ERR.VALUE
  const ci = option(mm) === 1
  const matchEnd = option(me) === 1
  if (delims.includes('')) {
    // empty delimiter matches at the start (or end when searching from the end)
    if (after) return n > 0 ? text : ''
    return n > 0 ? '' : text
  }
  const fromEnd = n < 0
  n = Math.abs(n)
  const hit = findNth(text, delims, n, ci, fromEnd, matchEnd)
  if (!hit) return nf === undefined ? ERR.NA : isErr(nf) ? nf : textOf(nf)
  return after ? text.slice(hit.start + hit.len) : text.slice(0, hit.start)
}

function proper(s: string): string {
  let out = ''
  let prevLetter = false
  for (const ch of s) {
    const isLetter = ch.toLowerCase() !== ch.toUpperCase()
    out += isLetter ? (prevLetter ? ch.toLowerCase() : ch.toUpperCase()) : ch
    prevLetter = isLetter
  }
  return out
}

const regexOf = (p: Scalar, cs: Scalar | undefined) => compileRegex(str(p), option(cs) === 1)

function valueToText(v: Scalar, strict: boolean): string {
  if (typeof v === 'string') return strict ? `"${v.replace(/"/g, '""')}"` : v
  if (isErr(v)) return v.code
  return textOf(v)
}

define(C, [
  {
    name: 'CONCAT',
    sig: 'CONCAT(text1, [text2], ...)',
    desc: 'Concatenates a list or range of text strings.',
    kinds: 'a',
    fn: (args, ctx) => limit(textsOf(args, ctx).join(''))
  },
  {
    name: 'CONCATENATE',
    sig: 'CONCATENATE(text1, [text2], ...)',
    desc: 'Joins several text strings into one text string.',
    fn: (args: Scalar[]) => limit(args.map((a) => textOf(a)).join(''))
  },
  {
    name: 'TEXTJOIN',
    sig: 'TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)',
    desc: 'Concatenates a list or range of text strings using a delimiter.',
    kinds: 'aoa',
    fn: ([d, ig, ...rest], ctx) => {
      const delims = flatten(d, ctx).map((x) => textOf(x))
      const ignore = boolOr(ig, true)
      let parts = textsOf(rest, ctx)
      if (ignore) parts = parts.filter((p) => p !== '')
      let out = ''
      parts.forEach((p, i) => {
        if (i > 0) out += delims.length ? delims[(i - 1) % delims.length] : ''
        out += p
      })
      return limit(out)
    }
  },
  {
    name: 'LEFT',
    sig: 'LEFT(text, [num_chars])',
    desc: 'Returns the specified number of characters from the start of a text string.',
    fn: ([t, n]) => {
      const k = numOr(n, 1)
      if (k < 0) throw ERR.VALUE
      return [...str(t)].slice(0, Math.trunc(k)).join('')
    }
  },
  {
    name: 'RIGHT',
    sig: 'RIGHT(text, [num_chars])',
    desc: 'Returns the specified number of characters from the end of a text string.',
    fn: ([t, n]) => {
      const k = Math.trunc(numOr(n, 1))
      if (k < 0) throw ERR.VALUE
      const chars = [...str(t)]
      return k === 0 ? '' : chars.slice(Math.max(0, chars.length - k)).join('')
    }
  },
  {
    name: 'MID',
    sig: 'MID(text, start_num, num_chars)',
    desc: 'Returns the characters from the middle of a text string, given a starting position and length.',
    fn: ([t, s, n]) => {
      const start = Math.trunc(num(s))
      const k = Math.trunc(num(n))
      if (start < 1 || k < 0) throw ERR.VALUE
      return [...str(t)].slice(start - 1, start - 1 + k).join('')
    }
  },
  { name: 'LEN', sig: 'LEN(text)', desc: 'Returns the number of characters in a text string.', fn: ([t]) => [...str(t)].length },
  {
    name: 'FIND',
    sig: 'FIND(find_text, within_text, [start_num])',
    desc: 'Returns the starting position of one text string within another text string. FIND is case-sensitive.',
    fn: ([f, w, s]) => {
      const needle = str(f)
      const hay = str(w)
      const start = Math.trunc(numOr(s, 1))
      if (start < 1 || start > hay.length + (needle === '' ? 1 : 0)) throw ERR.VALUE
      const p = hay.indexOf(needle, start - 1)
      if (p < 0) throw ERR.VALUE
      return p + 1
    }
  },
  {
    name: 'SEARCH',
    sig: 'SEARCH(find_text, within_text, [start_num])',
    desc: 'Returns the number of the character at which a specific character or text string is first found, reading left to right (not case-sensitive).',
    fn: ([f, w, s]) => {
      const needle = str(f)
      const hay = str(w)
      const start = Math.trunc(numOr(s, 1))
      if (start < 1 || start > hay.length + (needle === '' ? 1 : 0)) throw ERR.VALUE
      if (needle === '') return start
      const re = wildcardRegex(needle)
      if (!re) {
        const p = hay.toLowerCase().indexOf(needle.toLowerCase(), start - 1)
        if (p < 0) throw ERR.VALUE
        return p + 1
      }
      const body = re.source.slice(1, -1)
      const r = new RegExp(body, 'i')
      const m = r.exec(hay.slice(start - 1))
      if (!m) throw ERR.VALUE
      return m.index + start
    }
  },
  {
    name: 'SUBSTITUTE',
    sig: 'SUBSTITUTE(text, old_text, new_text, [instance_num])',
    desc: 'Replaces existing text with new text in a text string.',
    fn: ([t, o, nw, inst]) => {
      const text = str(t)
      const old = str(o)
      const rep = str(nw)
      if (old === '') return text
      if (typeof inst === 'boolean') throw ERR.VALUE
      if (inst === undefined) return limit(text.split(old).join(rep))
      const k = Math.trunc(num(inst))
      if (k < 1) throw ERR.VALUE
      let idx = -1
      for (let i = 0; i < k; i++) {
        idx = text.indexOf(old, idx + 1)
        if (idx < 0) return text
      }
      return limit(text.slice(0, idx) + rep + text.slice(idx + old.length))
    }
  },
  {
    name: 'REPLACE',
    sig: 'REPLACE(old_text, start_num, num_chars, new_text)',
    desc: 'Replaces part of a text string with a different text string.',
    fn: ([t, s, n, nw]) => {
      const text = str(t)
      const start = Math.trunc(num(s))
      const k = Math.trunc(num(n))
      if (start < 1 || k < 0) throw ERR.VALUE
      return limit(text.slice(0, start - 1) + str(nw) + text.slice(start - 1 + k))
    }
  },
  { name: 'UPPER', sig: 'UPPER(text)', desc: 'Converts a text string to all uppercase letters.', fn: ([t]) => str(t).replace(/[^\0-\x7f]/gu, (c) => (c.toUpperCase().length > c.length ? c : c.toUpperCase())).replace(/[a-z]+/g, (s) => s.toUpperCase()) },
  { name: 'LOWER', sig: 'LOWER(text)', desc: 'Converts all letters in a text string to lowercase.', fn: ([t]) => str(t).toLowerCase() },
  {
    name: 'PROPER',
    sig: 'PROPER(text)',
    desc: 'Converts a text string to proper case; the first letter in each word to uppercase, and all other letters to lowercase.',
    fn: ([t]) => proper(str(t))
  },
  {
    name: 'TRIM',
    sig: 'TRIM(text)',
    desc: 'Removes all spaces from a text string except for single spaces between words.',
    fn: ([t]) => str(t).replace(/ +/g, ' ').replace(/^ | $/g, '')
  },
  {
    name: 'CLEAN',
    sig: 'CLEAN(text)',
    desc: 'Removes all nonprintable characters from text.',
    // eslint-disable-next-line no-control-regex
    fn: ([t]) => str(t).replace(/[\x00-\x1f]/g, '')
  },
  {
    name: 'TEXT',
    sig: 'TEXT(value, format_text)',
    desc: 'Converts a value to text in a specific number format.',
    fn: ([v, f]) => {
      if (typeof f === 'boolean') throw ERR.VALUE
      const fmt = str(f)
      let val: Scalar = v
      if (typeof v === 'string') {
        const n = parseNumber(v)
        if (n !== null) val = n
      }
      if (typeof val === 'number' && fmt === '') return ''
      const r = userRegion()
      return formatValue(val, typeof val === 'number' ? invariantCode(fmt, r) : fmt, r)
    }
  },
  {
    name: 'VALUE',
    sig: 'VALUE(text)',
    desc: 'Converts a text string that represents a number to a number.',
    fn: ([t]) => {
      if (typeof t === 'number') return t
      if (typeof t === 'boolean') throw ERR.VALUE
      if (t === null) return 0
      const n = parseNumber(str(t))
      if (n === null) throw ERR.VALUE
      return n
    }
  },
  {
    name: 'NUMBERVALUE',
    sig: 'NUMBERVALUE(text, [decimal_separator], [group_separator])',
    desc: 'Converts text to number in a locale-independent manner.',
    fn: ([t, ds, gs]) => {
      let s = str(t).replace(/\s+/g, '')
      if (s === '') return 0
      const dec = ds === undefined ? userRegion().decimal : str(ds)[0]
      const grp = gs === undefined ? (dec === userRegion().decimal ? userRegion().thousands : dec === ',' ? '.' : ',') : str(gs)[0]
      if (dec === undefined || grp === undefined || dec === grp) throw ERR.VALUE
      let pct = 0
      while (s.endsWith('%')) {
        pct++
        s = s.slice(0, -1)
      }
      const di = s.indexOf(dec)
      if (di >= 0 && s.indexOf(grp, di) >= 0) throw ERR.VALUE
      s = s.split(grp).join('')
      if (dec !== '.') s = s.replace(dec, '.')
      if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(s)) throw ERR.VALUE
      return parseFloat(s) / Math.pow(100, pct)
    }
  },
  {
    name: 'REPT',
    sig: 'REPT(text, number_times)',
    desc: 'Repeats text a given number of times.',
    fn: ([t, n]) => {
      const k = Math.trunc(num(n))
      if (k < 0) throw ERR.VALUE
      const s = str(t)
      if (s.length * k > MAX_LEN) throw ERR.VALUE
      return s.repeat(k)
    }
  },
  {
    name: 'EXACT',
    sig: 'EXACT(text1, text2)',
    desc: 'Checks whether two text strings are exactly the same, and returns TRUE or FALSE. EXACT is case-sensitive.',
    fn: ([a, b]) => str(a) === str(b)
  },
  {
    name: 'CHAR',
    sig: 'CHAR(number)',
    desc: 'Returns the character specified by the code number from the character set for your computer.',
    fn: ([n]) => {
      const k = Math.trunc(num(n))
      if (k < 1 || k > 255) throw ERR.VALUE
      return String.fromCharCode(CP1252[k] ?? k)
    }
  },
  {
    name: 'CODE',
    sig: 'CODE(text)',
    desc: 'Returns a numeric code for the first character in a text string, in the character set used by your computer.',
    fn: ([t]) => {
      const s = str(t)
      if (!s) throw ERR.VALUE
      const c = s.charCodeAt(0)
      return CP1252_REV[c] ?? (c > 255 ? 63 : c)
    }
  },
  {
    name: 'UNICHAR',
    sig: 'UNICHAR(number)',
    desc: 'Returns the Unicode character referenced by the given numeric value.',
    fn: ([n]) => {
      const k = Math.trunc(num(n))
      if (k < 1 || k > 0x10ffff) throw ERR.VALUE
      if (k >= 0xd800 && k <= 0xdfff) throw ERR.NA
      return String.fromCodePoint(k)
    }
  },
  {
    name: 'UNICODE',
    sig: 'UNICODE(text)',
    desc: 'Returns the number (code point) corresponding to the first character of the text.',
    fn: ([t]) => {
      const s = str(t)
      if (!s) throw ERR.VALUE
      return s.codePointAt(0)!
    }
  },
  {
    name: 'TEXTSPLIT',
    sig: 'TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])',
    desc: 'Splits text strings by using column and row delimiters.',
    kinds: 'vbbooa',
    max: 6,
    fn: ([t, cd, rd, ig, mm, pad], ctx) => {
      const text = str(t)
      if (text === '') throw ERR.VALUE
      const cols = delimiters(cd, ctx)
      const rows = delimiters(rd, ctx)
      if (!cols.length && !rows.length) throw ERR.VALUE
      const ignore = boolOr(ig, false)
      const ci = option(mm) === 1
      const split = (s: string, ds: string[]): string[] => {
        if (!ds.length) return [s]
        const out: string[] = []
        const hay = ci ? s.toLowerCase() : s
        const dd = ci ? ds.map((d) => d.toLowerCase()) : ds
        let i = 0
        let last = 0
        while (i <= hay.length) {
          let best = -1
          let blen = 0
          for (const d of dd) {
            const p = hay.indexOf(d, i)
            if (p >= 0 && (best < 0 || p < best || (p === best && d.length > blen))) {
              best = p
              blen = d.length
            }
          }
          if (best < 0) break
          out.push(s.slice(last, best))
          last = i = best + blen
        }
        out.push(s.slice(last))
        return ignore ? out.filter((x) => x !== '') : out
      }
      const grid = split(text, rows).map((r) => split(r, cols))
      const width = Math.max(1, ...grid.map((r) => r.length))
      const padV = pad === undefined ? ERR.NA : pad === null ? 0 : pad instanceof Matrix || (pad instanceof RefValue && ctx.matrix(pad).data.length > 1) ? ERR.VALUE : ctx.firstScalar(pad)
      if (padV === ERR.VALUE) return padV
      if (!grid.length) return ERR.CALC
      return Matrix.build(grid.length, width, (r, c) => (c < grid[r].length ? grid[r][c] : padV))
    }
  },
  {
    name: 'TEXTBEFORE',
    sig: 'TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])',
    desc: 'Returns text that occurs before a given character or string.',
    kinds: 'vao',
    fn: (args: Value[], ctx) => textBeforeAfter(args, false, ctx)
  },
  {
    name: 'TEXTAFTER',
    sig: 'TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])',
    desc: 'Returns text that occurs after a given character or string.',
    kinds: 'vao',
    fn: (args: Value[], ctx) => textBeforeAfter(args, true, ctx)
  },
  {
    name: 'FIXED',
    sig: 'FIXED(number, [decimals], [no_commas])',
    kinds: 'vov',
    desc: 'Rounds a number to the specified number of decimals and returns the result as text with or without commas.',
    fn: ([n, d, nc]) => {
      const x = num(n)
      const dec = Math.trunc(numOr(d, 2))
      if (dec > 127) throw ERR.VALUE
      const noCommas = boolOr(nc, false)
      if (dec < 0) {
        const f = Math.pow(10, -dec)
        const r = Math.round(Math.abs(x) / f) * f * Math.sign(x)
        return formatNumber(r, noCommas ? '0' : '#,##0', userRegion()).text
      }
      const fmt = (noCommas ? '0' : '#,##0') + (dec > 0 ? '.' + '0'.repeat(dec) : '')
      return formatNumber(x, fmt, userRegion()).text
    }
  },
  {
    name: 'DOLLAR',
    sig: 'DOLLAR(number, [decimals])',
    desc: 'Converts a number to text, using currency format.',
    fn: ([n, d]) => {
      const x = num(n)
      let dec = Math.trunc(numOr(d, 2))
      if (dec > 127) throw ERR.VALUE
      let v = x
      if (dec < 0) {
        const f = Math.pow(10, -dec)
        v = Math.round(Math.abs(x) / f) * f * Math.sign(x)
        dec = 0
      }
      const r = userRegion()
      const body = r.tag === 'en-US' && r.currency.symbol === '$' ? '$#,##0' + (dec > 0 ? '.' + '0'.repeat(dec) : '') : currencyCode(dec, r)
      return formatNumber(v, r.currency.before ? `${body}_);(${body})` : `${body};-${body}`, r).text.replace(/ $/, '')
    }
  },  {
    name: 'USDOLLAR',
    sig: 'USDOLLAR(number, [decimals])',
    desc: 'Converts a number to text, using U.S. currency format.',
    fn: ([n, d]) => {
      const x = num(n)
      let dec = Math.trunc(numOr(d, 2))
      if (dec > 127) throw ERR.VALUE
      let v = x
      if (dec < 0) {
        const f = Math.pow(10, -dec)
        v = Math.round(Math.abs(x) / f) * f * Math.sign(x)
        dec = 0
      }
      const body = '$#,##0' + (dec > 0 ? '.' + '0'.repeat(dec) : '')
      return formatNumber(v, `${body}_);(${body})`, userRegion()).text.replace(/ $/, '')
    }
  },
  {
    name: 'T',
    sig: 'T(value)',
    desc: 'Checks whether a value is text, and returns the text if it is, or returns double quotes (empty text) if it is not.',
    kinds: 'a',
    fn: ([v], ctx) => firstOrEach(v, ctx, (x) => (isErr(x) ? x : typeof x === 'string' ? x : ''))
  },
  {
    name: 'VALUETOTEXT',
    sig: 'VALUETOTEXT(value, [format])',
    desc: 'Returns text from any specified value.',
    kinds: 'ev',
    fn: ([v, f]) => valueToText(v, option(f) === 1)
  },
  {
    name: 'ARRAYTOTEXT',
    sig: 'ARRAYTOTEXT(array, [format])',
    desc: 'Returns an array of text values from any specified range.',
    kinds: 'av',
    fn: ([a, f], ctx) => {
      const strict = option(f) === 1
      if (isErr(a)) return a
      const m = ctx.matrix(a)
      if (m.data.length === 1 && m.data[0] === null) throw ERR.VALUE
      if (!strict) return m.data.map((v) => valueToText(v === null ? '' : v, false)).join(`${userRegion().list} `)
      const rows = m.toRows().map((r) => r.map((v) => (v === null ? '' : valueToText(v, true))).join(','))
      return `{${rows.join(';')}}`
    }
  },
  {
    name: 'ASC',
    sig: 'ASC(text)',
    desc: 'Changes full-width (double-byte) characters to half-width (single-byte) characters.',
    fn: ([t]) =>
      str(t)
  },
  {
    name: 'DBCS',
    sig: 'DBCS(text)',
    desc: 'Changes half-width (single-byte) characters within a character string to full-width (double-byte) characters.',
    fn: ([t]) =>
      str(t)
  },
  {
    name: 'REGEXTEST',
    sig: 'REGEXTEST(text, pattern, [case_sensitivity])',
    desc: 'Determines whether any part of text matches the pattern.',
    fn: ([t, p, cs]) => str(t).search(regexOf(p, cs).re) >= 0
  },
  {
    name: 'REGEXEXTRACT',
    sig: 'REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])',
    desc: 'Extracts strings within the provided text that matches the pattern.',
    fn: ([t, p, rm, cs]) => {
      const mode = option(rm, 2)
      const rx = regexOf(p, cs)
      if (mode === 2 && rx.groups.length < 2) throw ERR.VALUE
      const all = [...str(t).matchAll(rx.re)]
      if (!all.length) throw ERR.NA
      if (mode === 0) return all[0][0]
      return Matrix.row(mode === 1 ? all.map((m) => m[0]) : rx.groups.slice(1).map((g) => all[0][g] ?? ERR.NA))
    }
  },
  {
    name: 'REGEXREPLACE',
    sig: 'REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])',
    desc: 'Replaces strings within the provided text that matches the pattern with replacement.',
    fn: ([t, p, r, occ, cs]) => {
      const text = str(t)
      const by = str(r)
      const n = intOr(occ, 0)
      const rx = regexOf(p, cs)
      const all = [...text.matchAll(rx.re)]
      const picked = n === 0 ? all : [all[n > 0 ? n - 1 : all.length + n]].filter((m) => m)
      let out = ''
      let at = 0
      for (const m of picked) {
        out += text.slice(at, m.index) + expandReplacement(rx, m, by)
        at = m.index! + m[0].length
      }
      return limit(out + text.slice(at))
    }
  },
  {
    name: 'PHONETIC',
    sig: 'PHONETIC(reference)',
    desc: 'Extracts the phonetic (furigana) characters from a text string.',
    kinds: 'a',
    fn: ([r], ctx) => textsOf([r], ctx).join('')
  }
])

define('Web', [
  {
    name: 'ENCODEURL',
    sig: 'ENCODEURL(text)',
    desc: 'Returns a URL-encoded string.',
    fn: ([s]) => encodeURIComponent(str(s)).replace(/[!'()*]/g, (c) => '%' + c.charCodeAt(0).toString(16).toUpperCase())
  }
])

alias('LEFTB', 'LEFT', 'Returns the specified number of characters from the start of a text string (byte-based in DBCS locales).')
alias('RIGHTB', 'RIGHT', 'Returns the specified number of characters from the end of a text string (byte-based in DBCS locales).')
alias('MIDB', 'MID', 'Returns characters from the middle of a text string (byte-based in DBCS locales).')
alias('LENB', 'LEN', 'Returns the number of characters in a text string (byte-based in DBCS locales).')
alias('FINDB', 'FIND', 'Finds one text value within another (case-sensitive; byte-based in DBCS locales).')
alias('SEARCHB', 'SEARCH', 'Finds one text value within another (not case-sensitive; byte-based in DBCS locales).')
alias('REPLACEB', 'REPLACE', 'Replaces characters within text (byte-based in DBCS locales).')

void RefValue
void int

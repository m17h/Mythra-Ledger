/**
 * The regular expressions of REGEXTEST, REGEXEXTRACT, REGEXREPLACE and XLOOKUP (match mode 3).
 *
 * Excel uses PCRE2. A pattern is rewritten here for JavaScript: \w, \d and \b know all letters,
 * inline options, comments, possessive and atomic parts, \A \z \Q..\E \h \R, POSIX classes and
 * PCRE's names and references work; recursion, conditions, \K and verbs are refused (#VALUE!).
 */
import { ERR } from '../values'

export interface Regex {
  /** Always with the flag g (set lastIndex, or use matchAll). */
  re: RegExp
  /** JavaScript's number of each group of the pattern (0: the whole match). */
  groups: number[]
  names: Map<string, number>
}

interface Options {
  i: boolean
  s: boolean
  m: boolean
  x: boolean
}
/** Pieces of the output: text, the opening of a group (its number, or a helper's: negative), or a reference to one. */
type Piece = string | { open: number } | { ref: number }

const WORD = '\\p{L}\\p{N}\\p{Mn}\\p{Pc}'
const HSPACE = '\\t \\xa0\\u1680\\u180e\\u2000-\\u200a\\u202f\\u205f\\u3000'
const VSPACE = '\\n\\x0b\\f\\r\\x85\\u2028\\u2029'
const ANY = '[^]'
const POSIX: Record<string, string> = {
  alpha: '\\p{L}', digit: '\\p{Nd}', alnum: '\\p{L}\\p{N}', upper: '\\p{Lu}', lower: '\\p{Ll}', space: '\\s', word: WORD,
  punct: '\\p{P}$+<=>^`|~', xdigit: '0-9A-Fa-f', blank: HSPACE, cntrl: '\\x00-\\x1f\\x7f', graph: '\\p{L}\\p{N}\\p{P}\\p{S}\\p{M}', print: '\\p{L}\\p{N}\\p{P}\\p{S}\\p{M}\\p{Zs}'
}
const literal = (c: string): string => (/[\\^$.*+?()[\]{}|/-]/.test(c) ? (c === '-' ? '\\x2d' : '\\' + c) : c)

const cache = new Map<string, Regex>()

export function compileRegex(pattern: string, ignoreCase: boolean): Regex {
  const key = (ignoreCase ? 'i' : 'c') + pattern
  let r = cache.get(key)
  if (r) return r
  try {
    r = new Translator(pattern, ignoreCase).result()
  } catch {
    throw ERR.VALUE
  }
  if (cache.size > 500) cache.clear()
  cache.set(key, r)
  return r
}

class Translator {
  private at = 0
  private count = 0
  private helpers = 0
  private readonly names = new Map<string, number>()
  /** Whether JavaScript's own flag serves (no part of the pattern has another setting). */
  private readonly flagI: boolean
  constructor(private readonly src: string, private readonly ignoreCase: boolean) {
    this.flagI = ignoreCase && !/\(\?[a-z^]*-[a-z]*i/.test(src)
  }

  result(): Regex {
    const pieces = this.alternatives({ i: this.ignoreCase, s: false, m: false, x: false })
    if (this.at < this.src.length) throw new SyntaxError('unmatched )')
    const number = new Map<number, number>()
    for (const p of pieces) if (typeof p !== 'string' && 'open' in p) number.set(p.open, number.size + 1)
    const js = (n: number) => {
      const k = number.get(n)
      if (!k) throw new SyntaxError('no such group')
      return k
    }
    const text = pieces.map((p) => (typeof p === 'string' ? p : 'open' in p ? '(' : `(?:\\${js(p.ref)})`)).join('')
    return { re: new RegExp(text, this.flagI ? 'giu' : 'gu'), groups: Array.from({ length: this.count + 1 }, (_, n) => (n ? js(n) : 0)), names: this.names }
  }

  private take(s: string): boolean {
    if (!this.src.startsWith(s, this.at)) return false
    this.at += s.length
    return true
  }

  private match(re: RegExp): RegExpExecArray | null {
    re.lastIndex = this.at
    const m = re.exec(this.src)
    if (m) this.at = re.lastIndex
    return m
  }

  /** Up to the closing parenthesis or the end; options set inside last until there. */
  private alternatives(outer: Options): Piece[] {
    const o = { ...outer }
    const out: Piece[] = []
    while (this.at < this.src.length) {
      const c = this.src[this.at]
      if (c === ')') break
      if (c === '|') {
        this.at++
        out.push('|')
        continue
      }
      if (o.x && this.match(/\s+|#[^\n]*/y)) continue
      out.push(...this.quantified(this.atom(o), o))
    }
    return out
  }

  private quantified(atom: Piece[], o: Options): Piece[] {
    if (!atom.length) return atom
    while (o.x && this.match(/\s+|#[^\n]*/y));
    const q = this.match(/[*+?]|\{(?:\d+(?:,\d*)?|,\d+)\}/y)
    if (!q) return atom
    const times = q[0].replace('{,', '{0,')
    if (this.take('+')) return this.atomic([...atom, times])
    return [...atom, times + (this.take('?') ? '?' : '')]
  }

  /** What was matched here is not tried in another way: looked at ahead, then taken as it is. */
  private atomic(inner: Piece[]): Piece[] {
    const id = -++this.helpers
    return ['(?:(?=', { open: id }, ...inner, '))', { ref: id }, ')']
  }

  private atom(o: Options): Piece[] {
    const c = String.fromCodePoint(this.src.codePointAt(this.at)!)
    this.at += c.length
    switch (c) {
      case '(': return this.group(o)
      case '[': return [this.set(o)]
      case '.': return [o.s ? ANY : '[^\\r\\n]']
      case '^': return [o.m ? '(?<![^\\r\\n])' : '(?<![^])']
      case '$': return [o.m ? '(?![^\\r\\n])' : '(?=(?:\\r\\n|[\\r\\n])?(?![^]))']
      case '\\': return this.escape(o)
      case '*': case '+': case '?': throw new SyntaxError('nothing to repeat')
      default: return [this.char(c, o)]
    }
  }

  private char(c: string, o: Options): string {
    if (o.i && !this.flagI) {
      const both = [...new Set([c, c.toLowerCase(), c.toUpperCase()])].filter((x) => [...x].length === 1)
      if (both.length > 1) return `[${both.map(literal).join('')}]`
    }
    return literal(c)
  }

  private close(inner: Piece[]): Piece[] {
    if (!this.take(')')) throw new SyntaxError('missing )')
    return inner
  }

  private group(o: Options): Piece[] {
    if (this.take('?#')) {
      const end = this.src.indexOf(')', this.at)
      if (end < 0) throw new SyntaxError('missing )')
      this.at = end + 1
      return []
    }
    if (this.src[this.at] === '*') throw new SyntaxError('verbs')
    const named = this.match(/\?(?:P?<([A-Za-z_]\w*)>|'([A-Za-z_]\w*)')/y)
    if (named || this.src[this.at] !== '?') {
      const n = ++this.count
      if (named) this.names.set(named[1] ?? named[2], n)
      return [{ open: n }, ...this.close(this.alternatives(o)), ')']
    }
    const back = this.match(/\?P=(\w+)\)/y)
    if (back) return [this.named(back[1])]
    if (this.take('?>')) return this.atomic(this.close(this.alternatives(o)))
    const look = this.match(/\?(?:<?[=!]|:)/y)
    if (look) return ['(' + look[0], ...this.close(this.alternatives(o)), ')']
    const opts = this.match(/\?(\^?)([imsxnUJ]*)(?:-([imsxnUJ]*))?([:)])/y)
    if (!opts || /[nUJ]/.test(opts[2])) throw new SyntaxError('unsupported group')
    const set = opts[4] === ')' ? o : { ...o }
    if (opts[1]) Object.assign(set, { i: false, s: false, m: false, x: false })
    for (const k of opts[2]) set[k as keyof Options] = true
    for (const k of opts[3] ?? '') if (k in set) set[k as keyof Options] = false
    return opts[4] === ')' ? [] : ['(?:', ...this.close(this.alternatives(set)), ')']
  }

  private named(name: string): Piece {
    const n = this.names.get(name)
    if (!n) throw new SyntaxError('no such group')
    return { ref: n }
  }

  private escape(o: Options): Piece[] {
    if (this.take('Q')) {
      let end = this.src.indexOf('\\E', this.at)
      if (end < 0) end = this.src.length
      const text = [...this.src.slice(this.at, end)]
      this.at = Math.min(this.src.length, end + 2)
      const last = text.pop()
      return last === undefined ? [] : [text.map((c) => this.char(c, o)).join('') + this.char(last, o)]
    }
    const ref = this.match(/g(?:\{(-?\w+)\}|(-?\d+))|k(?:<(\w+)>|\{(\w+)\}|'(\w+)')|([1-9]\d?)(?!\d)/y)
    if (ref) {
      const id = ref.slice(1).find((x) => x !== undefined)!
      if (!/^-?\d+$/.test(id)) return [this.named(id)]
      const n = Number(id)
      if (n <= this.count || n < 10) return [{ ref: n < 0 ? this.count + 1 + n : n }]
      this.at -= ref[0].length
    }
    const c = this.src[this.at]
    switch (c) {
      case 'b': case 'B':
        this.at++
        return [c === 'b' ? `(?:(?<=[${WORD}])(?![${WORD}])|(?<![${WORD}])(?=[${WORD}]))` : `(?:(?<=[${WORD}])(?=[${WORD}])|(?<![${WORD}])(?![${WORD}]))`]
      case 'A': case 'G': this.at++; return ['(?<![^])']
      case 'z': this.at++; return ['(?![^])']
      case 'Z': this.at++; return ['(?=(?:\\r\\n|[\\r\\n])?(?![^]))']
      case 'R': this.at++; return [`(?:\\r\\n|[${VSPACE}])`]
      case 'N': this.at++; return ['[^\\r\\n]']
      case 'X': this.at++; return ['(?:\\P{M}\\p{M}*|\\p{M}+)']
      case 'E': this.at++; return []
    }
    const cls = this.classEscape()
    if (cls) return [`[${cls.not ? '^' : ''}${cls.set}]`]
    return [this.char(this.charEscape(), o)]
  }

  /** \d, \w, \p{..}: the members of a set. */
  private classEscape(): { set: string; not: boolean } | null {
    const p = this.match(/([pP])(?:\{(\^?)\s*([\w&]+)\s*\}|([A-Z]))/y)
    if (p) {
      const name = p[3] ?? p[4]
      const not = (p[1] === 'P') !== (p[2] === '^')
      if (/^any$/i.test(name)) return { set: '\\0-\\u{10ffff}', not }
      if (name === 'L&') return { set: '\\p{Ll}\\p{Lu}\\p{Lt}', not }
      if (/^X(an|wd|sp|ps)$/.test(name)) return { set: { Xan: '\\p{L}\\p{N}', Xwd: WORD, Xsp: '\\s', Xps: '\\s' }[name]!, not }
      return { set: name.length <= 2 ? `\\p{${name}}` : `\\p{Script=${name[0].toUpperCase()}${name.slice(1)}}`, not }
    }
    const c = this.src[this.at] ?? ''
    const set = { d: '\\p{Nd}', w: WORD, s: '\\s\\x85', h: HSPACE, v: VSPACE }[c.toLowerCase()]
    if (!set) return null
    this.at++
    return { set, not: c !== c.toLowerCase() }
  }

  private charEscape(): string {
    const hex = this.match(/x\{([0-9a-fA-F]+)\}|x([0-9a-fA-F]{0,2})/y)
    if (hex) return String.fromCodePoint(parseInt(hex[1] ?? hex[2], 16) || 0)
    const oct = this.match(/o\{([0-7]+)\}|([0-7]{1,3})/y)
    if (oct) return String.fromCodePoint(parseInt(oct[1] ?? oct[2], 8))
    const ctl = this.match(/c([\x20-\x7e])/y)
    if (ctl) return String.fromCharCode(ctl[1].toUpperCase().charCodeAt(0) ^ 64)
    if (this.at >= this.src.length) throw new SyntaxError('\\ at the end')
    const c = String.fromCodePoint(this.src.codePointAt(this.at)!)
    this.at += c.length
    const known: Record<string, string> = { n: '\n', r: '\r', t: '\t', f: '\f', a: '\x07', e: '\x1b' }
    if (known[c]) return known[c]
    if (/[A-Za-z0-9]/.test(c)) throw new SyntaxError('unknown escape')
    return c
  }

  /** [...]: with a complement in it (\W, [:^alpha:]) it becomes alternatives. */
  private set(o: Options): string {
    const not = this.take('^')
    let items = ''
    const complements: string[] = []
    let first = true
    const member = (): string | null => {
      const posix = this.match(/\[:(\^?)(\w+):\]/y)
      if (posix) {
        const set = POSIX[posix[2]]
        if (!set) throw new SyntaxError('unknown class')
        if (posix[1]) complements.push(set)
        else items += set
        return null
      }
      if (this.take('\\')) {
        if (this.take('b')) return '\b'
        if (this.take('Q') || this.take('E')) return ''
        const cls = this.classEscape()
        if (cls) {
          if (cls.not) complements.push(cls.set)
          else items += cls.set
          return null
        }
        return this.charEscape()
      }
      if (this.src[this.at] === '[') throw new SyntaxError('a set in a set')
      const c = String.fromCodePoint(this.src.codePointAt(this.at)!)
      this.at += c.length
      return c
    }
    for (;;) {
      if (this.at >= this.src.length) throw new SyntaxError('missing ]')
      if (!first && this.take(']')) break
      first = false
      const from = member()
      if (!from) continue
      let to = from
      if (this.src[this.at] === '-' && this.src[this.at + 1] !== ']' && this.at + 1 < this.src.length) {
        this.at++
        const end = member()
        if (!end) throw new SyntaxError('no range')
        to = end
      }
      const range = (a: string, b: string) => (items += a === b ? literal(a) : `${literal(a)}-${literal(b)}`)
      range(from, to)
      if (o.i && !this.flagI) {
        for (const f of [(x: string) => x.toLowerCase(), (x: string) => x.toUpperCase()]) {
          const a = f(from)
          const b = f(to)
          if ((a !== from || b !== to) && [...a].length === 1 && [...b].length === 1 && a <= b) range(a, b)
        }
      }
    }
    if (!complements.length) return `[${not ? '^' : ''}${items}]`
    const any = `(?:${[...(items ? [`[${items}]`] : []), ...complements.map((s) => `[^${s}]`)].join('|')})`
    return not ? `(?:(?!${any})${ANY})` : any
  }
}

/** The text a match is replaced with: $1, ${name}, \1, $0 and PCRE's \U \L \u \l \E and \n. */
export function expandReplacement(rx: Regex, m: RegExpExecArray | RegExpMatchArray, by: string): string {
  let out = ''
  let mode = ''
  let next = ''
  const put = (s: string) => {
    if (!s) return
    if (mode) s = mode === 'U' ? s.toUpperCase() : s.toLowerCase()
    if (next) s = (next === 'u' ? s[0].toUpperCase() : s[0].toLowerCase()) + s.slice(1)
    next = ''
    out += s
  }
  const group = (id: string) => {
    const n = /^\d+$/.test(id) ? Number(id) : rx.names.get(id)
    if (n === undefined || n >= rx.groups.length) throw ERR.VALUE
    put(m[rx.groups[n]] ?? '')
  }
  const token = /\$\$|\$(?:\{(\w+)\}|(\d{1,2}|[A-Za-z_]\w*))|\\(\d{1,2})|\\([ULEul])|\\([\s\S])|([^$\\]+)|[\s\S]/g
  for (const t of by.matchAll(token)) {
    const id = t[1] ?? t[2] ?? t[3]
    if (t[3] && /^0/.test(t[3])) throw ERR.VALUE
    if (id !== undefined) group(id)
    else if (t[4]) {
      if (t[4] === 'u' || t[4] === 'l') next = t[4]
      else mode = t[4] === 'E' ? '' : t[4]
    } else if (t[5]) {
      const c = ({ n: '\n', r: '\r', t: '\t', f: '\f', a: '\x07', e: '\x1b' } as Record<string, string>)[t[5]]
      if (!c && /[A-Za-z]/.test(t[5])) throw ERR.VALUE
      put(c ?? t[5])
    } else if (t[0] === '$$') put('$')
    else if (t[0] === '$' || t[0] === '\\') throw ERR.VALUE
    else put(t[0])
  }
  return out
}

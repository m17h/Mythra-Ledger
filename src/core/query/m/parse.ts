/** A reader for M, the language of Excel's query editor: enough of it to recognise what its buttons write. Nothing is evaluated. */

export type M =
  | { t: 'text'; v: string } | { t: 'number'; v: number } | { t: 'logical'; v: boolean } | { t: 'null' }
  | { t: 'name'; v: string }
  | { t: 'list'; items: M[] }
  | { t: 'record'; fields: [string, M][] }
  | { t: 'call'; fn: M; args: M[] }
  /** x[Field] or, without `of`, [Field] of the row in hand; `optional`: [Field]? */
  | { t: 'field'; of?: M; name: string; optional?: boolean }
  /** x[[A],[B]] */
  | { t: 'project'; of?: M; names: string[] }
  | { t: 'item'; of: M; at: M; optional?: boolean }
  | { t: 'fn'; params: string[]; body: M }
  | { t: 'each'; body: M }
  | { t: 'let'; steps: [string, M][]; result: M }
  | { t: 'if'; test: M; then: M; else: M }
  | { t: 'op'; op: string; a: M; b: M }
  | { t: 'unary'; op: string; a: M }
  | { t: 'type'; name: string; nullable: boolean }
  | { t: 'try'; a: M; otherwise?: M }
  | { t: 'error'; a: M }

export class MError extends Error {}

type Kind = 'text' | 'number' | 'name' | 'word' | 'op' | 'end'
interface Tok { k: Kind; v: string; at: number }
const KEYWORDS = new Set(['and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let', 'meta', 'not', 'null', 'or', 'otherwise', 'section', 'shared', 'then', 'true', 'try', 'type'])

/** "#(lf)", "#(tab)", "#(#)", "#(0041)" inside texts. */
const unescape = (s: string): string => s.replace(/""/g, '"').replace(/#\(([^)]*)\)/g, (all, list: string) => list.split(',').map((x) => {
  const e = x.trim()
  return e === 'cr' ? '\r' : e === 'lf' ? '\n' : e === 'tab' ? '\t' : e === '#' ? '#' : /^[\dA-Fa-f]{4,8}$/.test(e) && parseInt(e, 16) <= 0x10ffff ? String.fromCodePoint(parseInt(e, 16)) : all
}).join(''))

export function lex(src: string): Tok[] {
  const re = /\s+|\/\/[^\n]*|\/\*[\s\S]*?\*\/|(#?"(?:[^"]|"")*")|(0[xX][\da-fA-F]+|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)|(#?[\p{L}_][\p{L}\p{N}_\p{M}]*(?:\.[\p{L}_][\p{L}\p{N}_\p{M}]*)*)|(=>|<=|>=|<>|\.\.\.|\.\.|\?\?|[-+*/&=<>()[\]{},;?@!])/uy
  const out: Tok[] = []
  let at = 0
  while (at < src.length) {
    re.lastIndex = at
    const m = re.exec(src)
    if (!m) throw new MError(`Unexpected “${src[at]}”.`)
    if (m[1]) out.push(m[1][0] === '#' ? { k: 'name', v: unescape(m[1].slice(2, -1)), at } : { k: 'text', v: unescape(m[1].slice(1, -1)), at })
    else if (m[2]) out.push({ k: 'number', v: m[2], at })
    else if (m[3]) out.push({ k: KEYWORDS.has(m[3]) ? 'word' : 'name', v: m[3], at })
    else if (m[4]) out.push({ k: 'op', v: m[4], at })
    at = re.lastIndex
  }
  out.push({ k: 'end', v: '', at })
  return out
}

const LEVELS: string[][] = [['??'], ['or'], ['and'], ['is', 'as'], ['=', '<>'], ['<', '<=', '>', '>='], ['+', '-', '&'], ['*', '/']]

class Parser {
  i = 0
  depth = 0
  constructor(readonly toks: Tok[], readonly src: string) {}
  get tok(): Tok { return this.toks[this.i] }
  get done(): boolean { return this.toks[this.i].k === 'end' }
  is(v: string): boolean { const t = this.tok; return (t.k === 'op' || t.k === 'word') && t.v === v }
  eat(v: string): boolean { if (!this.is(v)) return false; this.i++; return true }
  need(v: string): void { if (!this.eat(v)) throw new MError(`“${v}” expected at “${this.src.slice(this.tok.at, this.tok.at + 20)}”.`) }

  expr(): M {
    if (++this.depth > 200) throw new MError('This is nested too deeply.')
    try {
      if (this.eat('let')) {
        const steps: [string, M][] = []
        do { const name = this.word(); this.need('='); steps.push([name, this.expr()]) } while (this.eat(','))
        this.need('in')
        return { t: 'let', steps, result: this.expr() }
      }
      if (this.eat('if')) { const test = this.expr(); this.need('then'); const then = this.expr(); this.need('else'); return { t: 'if', test, then, else: this.expr() } }
      if (this.eat('each')) return { t: 'each', body: this.expr() }
      if (this.eat('try')) { const a = this.expr(); return this.eat('otherwise') ? { t: 'try', a, otherwise: this.expr() } : { t: 'try', a } }
      if (this.eat('error')) return { t: 'error', a: this.expr() }
      if (this.is('(')) { const f = this.fn(); if (f) return f }
      return this.binary(0)
    } finally { this.depth-- }
  }
  /** (x, y as text) as any => … */
  fn(): M | null {
    const start = this.i
    let level = 0, j = this.i
    for (; j < this.toks.length; j++) { const v = this.toks[j]; if (v.k !== 'op') continue; if (v.v === '(') level++; else if (v.v === ')' && --level === 0) break }
    j++
    if (this.toks[j]?.v === 'as' && this.toks[j].k === 'word') { j++; if (this.toks[j]?.v === 'nullable') j++; j++ }
    if (!(this.toks[j]?.k === 'op' && this.toks[j].v === '=>')) return null
    this.i = start + 1
    const params: string[] = []
    while (!this.is(')')) { if (this.tok.v === 'optional' && this.toks[this.i + 1].k === 'name') this.i++; params.push(this.word()); while (!this.is(',') && !this.is(')')) { if (this.done) throw new MError('Unfinished function.'); this.i++ } this.eat(',') }
    this.i = j + 1
    return { t: 'fn', params, body: this.expr() }
  }
  word(): string { const t = this.tok; if (t.k !== 'name' && t.k !== 'word') throw new MError(`A name was expected at “${this.src.slice(t.at, t.at + 20)}”.`); this.i++; return t.v }
  binary(level: number): M {
    if (level === LEVELS.length) return this.unary()
    let a = this.binary(level + 1)
    for (;;) {
      const op = LEVELS[level].find((o) => this.is(o))
      if (!op) return a
      this.i++
      a = { t: 'op', op, a, b: op === 'as' || op === 'is' ? this.type() : this.binary(level + 1) }
    }
  }
  unary(): M {
    for (const op of ['-', '+', 'not']) if (this.eat(op)) {
      const a = this.unary()
      return op === '-' && a.t === 'number' ? { t: 'number', v: -a.v } : op === '+' ? a : { t: 'unary', op, a }
    }
    if (this.eat('type')) return this.type()
    let x = this.postfix(this.primary())
    while (this.eat('meta')) { this.postfix(this.primary()); x = { ...x } }
    return x
  }
  type(): M {
    const nullable = this.tok.k === 'name' && this.tok.v === 'nullable'
    if (nullable) this.i++
    if (this.is('{') || this.is('[')) { this.primary(); return { t: 'type', name: 'any', nullable } }
    if (this.eat('null')) return { t: 'type', name: 'null', nullable }
    const name = this.word()
    if (name === 'table' && this.is('[')) this.primary()
    return { t: 'type', name, nullable }
  }
  primary(): M {
    const t = this.tok
    if (t.k === 'text') { this.i++; return { t: 'text', v: t.v } }
    if (t.k === 'number') { this.i++; return { t: 'number', v: Number(t.v) } }
    if (this.eat('true')) return { t: 'logical', v: true }
    if (this.eat('false')) return { t: 'logical', v: false }
    if (this.eat('null')) return { t: 'null' }
    if (this.eat('@')) return { t: 'name', v: this.word() }
    if (t.k === 'name') { this.i++; return { t: 'name', v: t.v } }
    if (this.eat('(')) { const x = this.expr(); this.need(')'); return x }
    if (this.eat('{')) {
      const items: M[] = []
      while (!this.is('}')) { const a = this.expr(); items.push(this.eat('..') ? { t: 'op', op: '..', a, b: this.expr() } : a); if (!this.eat(',')) break }
      this.need('}')
      return { t: 'list', items }
    }
    if (this.is('[')) return this.bracket()
    throw new MError(t.k === 'end' ? 'The text ends too early.' : `Unexpected “${t.v}”.`)
  }
  /** The field name in square brackets may hold spaces: [Unit Price]. */
  fieldName(): string {
    const start = this.tok
    if (start.k === 'name' && (this.toks[this.i + 1].v === ']' || this.toks[this.i + 1].v === '=')) { this.i++; return start.v }
    let level = 0
    while (!this.done && !(level === 0 && (this.is(']') || this.is('=') || this.is(',')))) { if (this.is('[')) level++; if (this.is(']')) level--; this.i++ }
    const name = this.src.slice(start.at, this.tok.at).trim()
    if (!name) throw new MError('A field name was expected.')
    return name
  }
  bracket(of?: M): M {
    this.need('[')
    if (this.is('[')) {
      const names: string[] = []
      do { this.need('['); names.push(this.fieldName()); this.need(']') } while (this.eat(','))
      this.need(']')
      this.eat('?')
      return { t: 'project', of, names }
    }
    if (this.eat(']')) return { t: 'record', fields: [] }
    const name = this.fieldName()
    if (this.eat(']')) return { t: 'field', of, name, ...(this.eat('?') ? { optional: true } : {}) }
    const fields: [string, M][] = []
    this.need('=')
    fields.push([name, this.expr()])
    while (this.eat(',')) { const n = this.fieldName(); this.need('='); fields.push([n, this.expr()]) }
    this.need(']')
    return { t: 'record', fields }
  }
  postfix(x: M): M {
    for (;;) {
      if (this.eat('(')) {
        const args: M[] = []
        while (!this.is(')')) { args.push(this.expr()); if (!this.eat(',')) break }
        this.need(')')
        x = { t: 'call', fn: x, args }
      } else if (this.is('[')) x = this.bracket(x)
      else if (this.eat('{')) { const at = this.expr(); this.need('}'); x = { t: 'item', of: x, at, ...(this.eat('?') ? { optional: true } : {}) } } else return x
    }
  }
}

export function parseM(src: string): M {
  const p = new Parser(lex(src), src), x = p.expr()
  if (!p.done) throw new MError(`Unexpected “${src.slice(p.tok.at, p.tok.at + 20)}”.`)
  return x
}

/** The same text with a query called something else. Fields and texts of that name stay. */
export function renameIn(src: string, from: string, to: string, written: (name: string) => string = (n) => n): string {
  let toks: Tok[]
  try { toks = lex(src) } catch { return src }
  let out = '', last = 0
  toks.forEach((t, i) => {
    if (t.k !== 'name' || t.v !== from) return
    const before = toks[i - 1]?.v, after = toks[i + 1]
    // [Name], [Name=…] and a step called that
    if ((toks[i - 1]?.k === 'op' && (before === '[' || before === ',') && (after.v === ']' || after.v === '=')) || after.v === '=') return
    const end = src[t.at] === '#' ? t.at + (/^#"(?:[^"]|"")*"/.exec(src.slice(t.at))?.[0].length ?? 0) : t.at + t.v.length
    out += src.slice(last, t.at) + written(to)
    last = end
  })
  return out + src.slice(last)
}

/** The queries of a section document ("section Section1; shared Sales = let …;"), with their own text. */
export function parseSection(src: string): { name: string; m: string; description?: string }[] {
  const toks = lex(src), p = new Parser(toks, src), out: { name: string; m: string; description?: string }[] = []
  let description: string | undefined
  if (p.eat('section')) { p.word(); p.need(';') }
  while (!p.done) {
    if (p.is('[')) { const r = p.bracket(); const d = r.t === 'record' ? r.fields.find(([k]) => k === 'Description')?.[1] : undefined; description = d?.t === 'text' ? d.v : undefined; continue }
    p.eat('shared')
    const name = p.word()
    p.need('=')
    const start = p.tok.at
    // To the semicolon that is no part of a text: what stands between is kept as it is.
    let level = 0
    while (!p.done && !(level === 0 && p.is(';'))) { if ('([{'.includes(p.tok.v) && p.tok.k === 'op') level++; else if (')]}'.includes(p.tok.v) && p.tok.k === 'op') level--; p.i++ }
    out.push({ name, m: src.slice(start, p.tok.at).trim(), ...(description ? { description } : {}) })
    description = undefined
    p.eat(';')
  }
  return out
}

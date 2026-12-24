/**
 * Excel formula parser: tokens -> AST.
 *
 * Operator precedence (tightest first), matching Excel:
 *   :  (range)   ' ' (intersection)   , (union, only inside parentheses)
 *   unary - + @   %   ^   * /   + -   &   = <> < > <= >=
 * Note Excel's quirk: unary minus binds tighter than ^, so -2^2 = 4.
 */
import type { ErrorCode } from '../model/types'
import { tokenize, type RefInfo, type Token } from './tokenizer'
import { ERR, errorFromCode, type Scalar } from './values'

export interface StructSpec {
  /** Table name; undefined for `[@Col]` inside a table. */
  table?: string
  /** Special item specifiers, normalized: '#All' | '#Data' | '#Headers' | '#Totals' | '#This Row'. */
  specials: string[]
  col1?: string
  col2?: string
}

interface Pos {
  /** start offset */
  s: number
  /** end offset (exclusive) */
  e: number
  /** Where the expression itself starts and ends, when s and e include parentheses around it. */
  at?: number
  to?: number
}

export type Node = Pos &
  (
    | { type: 'num'; value: number }
    | { type: 'str'; value: string }
    | { type: 'bool'; value: boolean }
    | { type: 'err'; code: ErrorCode }
    | { type: 'ref'; ref: RefInfo }
    | { type: 'name'; name: string; upper: string; sheet?: string }
    | { type: 'struct'; spec: StructSpec }
    | { type: 'func'; name: string; raw: string; args: Node[] }
    | { type: 'call'; callee: Node; args: Node[] }
    | { type: 'unary'; op: '-' | '+' | '@'; arg: Node }
    | { type: 'postfix'; op: '%'; arg: Node }
    | { type: 'spill'; arg: Node }
    | { type: 'bin'; op: string; left: Node; right: Node }
    | { type: 'union'; items: Node[] }
    | { type: 'array'; rows: Scalar[][] }
    | { type: 'missing' }
  )

export type NodeOf<T extends Node['type']> = Extract<Node, { type: T }>

export class FormulaSyntaxError extends Error {
  constructor(
    message: string,
    /** 0-based offset into the formula text (without "="). */
    public readonly position: number
  ) {
    super(message)
  }
}

/** Strip Excel's future-function prefixes (_xlfn., _xlws., _xll.) and uppercase. */
export function normalizeFunctionName(name: string): string {
  let u = name.toUpperCase()
  for (;;) {
    if (u.startsWith('_XLFN.')) u = u.slice(6)
    else if (u.startsWith('_XLWS.')) u = u.slice(6)
    else if (u.startsWith('_XLL.')) u = u.slice(5)
    else if (u.startsWith('_XLPM.')) u = u.slice(6)
    else break
  }
  return u
}

const BINARY: Record<string, [number, number]> = {
  // op: [left binding power, right binding power]
  '=': [1, 2],
  '<>': [1, 2],
  '<': [1, 2],
  '>': [1, 2],
  '<=': [1, 2],
  '>=': [1, 2],
  '&': [3, 4],
  '+': [5, 6],
  '-': [5, 6],
  '*': [7, 8],
  '/': [7, 8],
  '^': [9, 10],
  ':': [17, 18]
}
const BP_PERCENT = 11
const BP_PREFIX = 13
const BP_INTERSECT = 15

interface Sig {
  t: Token
  /** whitespace immediately precedes this token */
  ws: boolean
}

class Parser {
  private toks: Sig[]
  private i = 0
  constructor(
    private readonly src: string,
    tokens: Token[]
  ) {
    this.toks = []
    let ws = false
    for (const t of tokens) {
      if (t.type === 'whitespace') {
        ws = true
        continue
      }
      if (t.error) throw new FormulaSyntaxError(t.error, t.start)
      this.toks.push({ t, ws })
      ws = false
    }
  }

  private peek(): Token | undefined {
    return this.toks[this.i]?.t
  }

  private next(): Token {
    const t = this.toks[this.i++]?.t
    if (!t) throw new FormulaSyntaxError('Unexpected end of formula', this.src.length)
    return t
  }

  private fail(msg: string, t?: Token): never {
    throw new FormulaSyntaxError(msg, t ? t.start : this.src.length)
  }

  parseFormula(): Node {
    if (!this.toks.length) this.fail('Empty formula')
    const node = this.parseExpr(0)
    const extra = this.peek()
    if (extra) this.fail(`Unexpected '${extra.text}'`, extra)
    return node
  }

  private startsOperand(t: Token | undefined): boolean {
    if (!t) return false
    return t.type === 'ref' || t.type === 'name' || t.type === 'function' || t.type === 'structured' || t.type === 'open'
  }

  private parseExpr(minBp: number): Node {
    let left = this.parsePrefix()
    for (;;) {
      const sig = this.toks[this.i]
      if (!sig) break
      const t = sig.t
      if (t.type === 'operator') {
        const op = t.value as string
        if (op === '%') {
          if (BP_PERCENT < minBp) break
          this.i++
          left = { type: 'postfix', op: '%', arg: left, s: left.s, e: t.end }
          continue
        }
        if (op === '#') {
          this.i++
          left = { type: 'spill', arg: left, s: left.s, e: t.end }
          continue
        }
        const bp = BINARY[op]
        if (!bp) break
        if (bp[0] < minBp) break
        this.i++
        const right = this.parseExpr(bp[1])
        left = { type: 'bin', op, left, right, s: left.s, e: right.e }
        continue
      }
      // implicit intersection operator (space between two references)
      if (sig.ws && this.startsOperand(t)) {
        if (BP_INTERSECT < minBp) break
        const right = this.parseExpr(BP_INTERSECT + 1)
        left = { type: 'bin', op: ' ', left, right, s: left.s, e: right.e }
        continue
      }
      // lambda invocation: LAMBDA(x, x+1)(2) or (expr)(args)
      if (t.type === 'open' && !sig.ws && (left.type === 'func' || left.type === 'call' || left.type === 'name')) {
        this.i++
        const args = this.parseArgs(t)
        const close = this.toks[this.i - 1].t
        left = { type: 'call', callee: left, args, s: left.s, e: close.end }
        continue
      }
      break
    }
    return left
  }

  private parsePrefix(): Node {
    const t = this.next()
    switch (t.type) {
      case 'number':
        return { type: 'num', value: t.value as number, s: t.start, e: t.end }
      case 'string':
        return { type: 'str', value: t.value as string, s: t.start, e: t.end }
      case 'bool':
        return { type: 'bool', value: t.value as boolean, s: t.start, e: t.end }
      case 'error':
        return { type: 'err', code: t.value as ErrorCode, s: t.start, e: t.end }
      case 'ref':
        return { type: 'ref', ref: t.ref!, s: t.start, e: t.end }
      case 'name': {
        // LAMBDA/LET parameters are stored as _xlpm.name in xlsx files
        const name = (t.value as string).replace(/^_xlpm\./i, '')
        return { type: 'name', name, upper: name.toUpperCase(), sheet: t.sheet, s: t.start, e: t.end }
      }
      case 'structured':
        return { type: 'struct', spec: parseStructured(t), s: t.start, e: t.end }
      case 'function': {
        const open = this.next() // tokenizer guarantees '(' follows
        const args = this.parseArgs(open)
        const close = this.toks[this.i - 1].t
        const raw = t.value as string
        return { type: 'func', name: normalizeFunctionName(raw), raw, args, s: t.start, e: close.end }
      }
      case 'open': {
        const first = this.parseExpr(0)
        let nt = this.peek()
        if (nt?.type === 'comma') {
          const items = [first]
          while (nt?.type === 'comma') {
            this.i++
            items.push(this.parseExpr(0))
            nt = this.peek()
          }
          const close = this.next()
          if (close.type !== 'close') this.fail("Expected ')'", close)
          return { type: 'union', items, s: t.start, e: close.end }
        }
        const close = this.next()
        if (close.type !== 'close') this.fail("Expected ')'", close)
        // keep the inner node but widen its span to include the parentheses
        return { ...first, s: t.start, e: close.end, at: first.at ?? first.s, to: first.to ?? first.e }
      }
      case 'arrayOpen':
        return this.parseArray(t)
      case 'operator': {
        const op = t.value as string
        if (op === '-' || op === '+' || op === '@') {
          const arg = this.parseExpr(BP_PREFIX)
          return { type: 'unary', op, arg, s: t.start, e: arg.e }
        }
        this.fail(`Unexpected operator '${op}'`, t)
      }
      // falls through (fail never returns)
      default:
        this.fail(t.type === 'close' ? "Unexpected ')'" : `Unexpected '${t.text}'`, t)
    }
  }

  /** Parse call arguments after '(' through the matching ')'. Empty args become `missing` nodes. */
  private parseArgs(open: Token): Node[] {
    const args: Node[] = []
    let t = this.peek()
    if (t?.type === 'close') {
      this.i++
      return args
    }
    for (;;) {
      t = this.peek()
      if (!t) this.fail("Missing ')'", undefined)
      if (t.type === 'comma' || t.type === 'close') {
        args.push({ type: 'missing', s: t.start, e: t.start })
      } else {
        args.push(this.parseExpr(0))
      }
      t = this.next()
      if (t.type === 'close') break
      if (t.type !== 'comma') this.fail(`Expected ',' or ')' but found '${t.text}'`, t)
    }
    void open
    return args
  }

  private parseArray(open: Token): Node {
    const rows: Scalar[][] = [[]]
    for (;;) {
      let t = this.next()
      let sign = 1
      while (t.type === 'operator' && (t.value === '-' || t.value === '+')) {
        if (t.value === '-') sign = -sign
        t = this.next()
      }
      let v: Scalar
      switch (t.type) {
        case 'number':
          v = sign * (t.value as number)
          break
        case 'string':
          v = t.value as string
          break
        case 'bool':
          v = t.value as boolean
          break
        case 'error':
          v = errorFromCode(t.value as string) ?? ERR.VALUE
          break
        default:
          this.fail('Array constants may only contain numbers, text, logicals or errors', t)
      }
      if (sign === -1 && t.type !== 'number') this.fail('Invalid array constant', t)
      rows[rows.length - 1].push(v)
      const sep = this.next()
      if (sep.type === 'comma') continue
      if (sep.type === 'semicolon') {
        rows.push([])
        continue
      }
      if (sep.type === 'arrayClose') {
        const w = rows[0].length
        if (rows.some((r) => r.length !== w)) this.fail('Array constant rows must all have the same number of values', open)
        return { type: 'array', rows, s: open.start, e: sep.end }
      }
      this.fail(`Unexpected '${sep.text}' in array constant`, sep)
    }
  }
}

const SPECIALS: Record<string, string> = {
  '#ALL': '#All',
  '#DATA': '#Data',
  '#HEADERS': '#Headers',
  '#TOTALS': '#Totals',
  '#THIS ROW': '#This Row'
}

function unescapeCol(s: string): string {
  return s.replace(/'(.)/g, '$1')
}

/** Split structured-ref inner text into top-level bracketed items, keeping separators. */
function splitItems(inner: string): { items: string[]; seps: string[] } {
  const items: string[] = []
  const seps: string[] = []
  let depth = 0
  let cur = ''
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i]
    if (ch === "'") {
      cur += ch + (inner[i + 1] ?? '')
      i++
      continue
    }
    if (ch === '[') {
      depth++
      if (depth === 1) continue
    } else if (ch === ']') {
      depth--
      if (depth === 0) {
        items.push(cur)
        cur = ''
        continue
      }
    } else if (depth === 0) {
      if (ch === ',' || ch === ':') seps.push(ch)
      continue
    }
    cur += ch
  }
  return { items, seps }
}

/** Parse a structured reference token like Table1[[#Headers],[Col]] or [@Col]. */
export function parseStructured(t: Token): StructSpec {
  const table = typeof t.value === 'string' ? t.value : undefined
  const text = t.text
  const open = text.indexOf('[')
  const inner = text.slice(open + 1, -1).trim()
  const spec: StructSpec = { table, specials: [] }
  const addItem = (raw: string) => {
    const it = raw.trim()
    const sp = SPECIALS[it.toUpperCase()]
    if (sp) spec.specials.push(sp)
    else if (spec.col1 === undefined) spec.col1 = unescapeCol(it)
    else spec.col2 = unescapeCol(it)
  }
  if (inner.startsWith('@')) {
    spec.specials.push('#This Row')
    const rest = inner.slice(1).trim()
    if (rest.startsWith('[')) {
      const { items } = splitItems(rest)
      items.forEach(addItem)
    } else if (rest) spec.col1 = unescapeCol(rest)
    return spec
  }
  if (inner.startsWith('[')) {
    const { items } = splitItems(inner)
    items.forEach(addItem)
    return spec
  }
  if (inner) addItem(inner)
  return spec
}

const cache = new Map<string, Node | FormulaSyntaxError>()

/** Parse a formula (without "="). Throws FormulaSyntaxError. Results are cached by text. */
export function parseFormula(formula: string): Node {
  const hit = cache.get(formula)
  if (hit !== undefined) {
    if (hit instanceof FormulaSyntaxError) throw hit
    return hit
  }
  let result: Node | FormulaSyntaxError
  try {
    result = new Parser(formula, tokenize(formula)).parseFormula()
  } catch (e) {
    if (!(e instanceof FormulaSyntaxError)) throw e
    result = e
  }
  if (cache.size > 100_000) cache.clear()
  cache.set(formula, result)
  if (result instanceof FormulaSyntaxError) throw result
  return result
}

/** Parse without throwing: returns the AST or the syntax error. */
export function tryParse(formula: string): { ast: Node; error?: undefined } | { ast?: undefined; error: FormulaSyntaxError } {
  try {
    return { ast: parseFormula(formula) }
  } catch (e) {
    if (e instanceof FormulaSyntaxError) return { error: e }
    throw e
  }
}

/** Visit every node of an AST (pre-order). */
export function walk(node: Node, fn: (n: Node) => void): void {
  fn(node)
  switch (node.type) {
    case 'func':
      for (const a of node.args) walk(a, fn)
      break
    case 'call':
      walk(node.callee, fn)
      for (const a of node.args) walk(a, fn)
      break
    case 'unary':
    case 'postfix':
    case 'spill':
      walk(node.arg, fn)
      break
    case 'bin':
      walk(node.left, fn)
      walk(node.right, fn)
      break
    case 'union':
      for (const a of node.items) walk(a, fn)
      break
  }
}

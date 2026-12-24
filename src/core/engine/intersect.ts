/**
 * Implicit intersection: the difference between formulas from before dynamic arrays and today's.
 *
 * In an ordinary formula of an Excel file (`<f>` without the dynamic-array mark), a range where one value is expected
 * stands for its cell in the formula's row or column. Excel shows that with "@": `SUM(A1:A4*2)` in the file is
 * `SUM(@A1:A4*2)` on screen. A formula that must see the whole array is stored as a dynamic array instead.
 * This app's model holds formulas the way Excel shows them, so `@` is always written out:
 *  - `fromLegacy` turns the text of an ordinary file formula into the shown one;
 *  - `toLegacy` turns a shown formula into file text, and says whether it has to be a dynamic array.
 * Both use one walk over the formula (`Walk`) that decides, as Excel does, where a value could be more than one.
 *
 * What a place accepts (`Place`), depending on what is around it:
 *   v  one value: ranges and arrays get "@"                        (the formula itself, arguments of ABS there)
 *   q  one value, but a range is handed over as it is              (functions of the old Analysis ToolPak)
 *   r  a range or an array                                         (arguments of SUM)
 *   m  one value, arrays allowed: calculations inside r            (the calculation in SUM(A1:A4*2))
 *   a  everything is an array                                      (inside SUMPRODUCT)
 *   d  an argument of SUM inside SUMPRODUCT: a calculation there is an array, but SUM hides from the functions in it
 *      that they are inside SUMPRODUCT: SUMPRODUCT(MAX(A1:A4*2)), but SUMPRODUCT(MAX(LEN(@A1:A4)))
 *   g  a, for the range INDEX and FREQUENCY look at: INDEX(INDIRECT("A"&@A1:A4), 1)
 *   b  a calculation there                                         (the calculation in SUMPRODUCT(SUM(A1:A4*2)))
 * What an expression can give (`Kind`): s one value, r a range, a an array, x an array from one of the newer functions
 * that may also return references, e a list from a function that otherwise gives one value.
 *
 * Letters of an argument in functionArgs.ts: the place it is, for a function that itself stands at v (or q), r, m, a:
 *   V v m m a   R r r r d   X q r r a   A a a a a   S v v v v   M m m m m   F r r r r   O v v m a   Q q q q q
 *   T m m m a   L v v v r
 * The rules were found by asking Excel (scripts/excel/make-argument-table.mjs, and the random formulas in
 * intersect.test.ts); some of them are peculiar, but numbers depend on them.
 */
import type { DefinedName } from '../model/types'
import { FUNCTION_ARGS } from './functionArgs'
import { parseFormula, tryParse, type Node, type NodeOf } from './parser'
import { formatStructured } from './structured'

type Place = 'v' | 'q' | 'r' | 'm' | 'a' | 'b' | 'd' | 'g'
type Kind = 's' | 'r' | 'a' | 'x' | 'e'

/** What an expression is, beyond its kind. */
interface Info {
  k: Kind
  /** A reference, or a function returning one: INDEX of it with a fixed position is one cell. */
  ref?: boolean
  /** A whole number INDEX takes as a fixed position (1 ... 65535, or the result of MATCH). */
  fixed?: boolean
  /** One row or one column of more than one cell. */
  line?: boolean
  /** One value here, but made from something Excel cannot judge (a name for a calculation): IF and IFERROR of it get "@". */
  maybe?: boolean
  /** More than one value, but surely no reference. */
  list?: boolean
}

const S: Info = { k: 's' }
const MAYBE: Info = { k: 's', maybe: true }
const CELL: Info = { k: 's', ref: true }

const PLACES: Record<string, readonly [Place, Place, Place, Place]> = {
  V: ['v', 'm', 'm', 'a'],
  R: ['r', 'r', 'r', 'd'],
  X: ['q', 'r', 'r', 'a'],
  A: ['a', 'a', 'a', 'a'],
  S: ['v', 'v', 'v', 'v'],
  M: ['m', 'm', 'm', 'm'],
  F: ['r', 'r', 'r', 'r'],
  O: ['v', 'v', 'm', 'a'],
  Q: ['q', 'q', 'q', 'q'],
  T: ['m', 'm', 'm', 'a'],
  L: ['v', 'v', 'v', 'r']
}
const COLUMN_OF: Record<Place, number> = { v: 0, q: 0, r: 1, m: 2, a: 3, b: 2, d: 2, g: 3 }

interface Signature {
  args: string
  result: Kind
}

let table: Map<string, Signature> | null = null
function signature(name: string): Signature | undefined {
  if (!table) {
    table = new Map()
    for (const [key, names] of Object.entries(FUNCTION_ARGS)) {
      const [args, result] = key.split(' ')
      const sig: Signature = { args: args === '-' ? '' : args, result: result === '-' ? 's' : (result as Kind) }
      for (const n of names.split(' ')) table.set(n, sig)
    }
    // Not asked, because they use online services.
    for (const n of 'WEBSERVICE TRANSLATE DETECTLANGUAGE IMAGE FIELDVALUE _FV'.split(' ')) table.set(n, { args: 'V', result: 's' })
    table.set('STOCKHISTORY', { args: 'V', result: 'a' })
  }
  return table.get(name)
}

function letterAt(args: string, i: number): string {
  const p = args.indexOf('(')
  if (p < 0) return args[i < args.length ? i : args.length - 1] ?? 'R'
  if (i < p) return args[i]
  const group = args.slice(p + 1, -1)
  return group[(i - p) % group.length]
}

/** Does something of kind `k` get an "@" at this place? */
const needsAt = (place: Place, k: Kind): boolean => k !== 's' && (place === 'v' || ((place === 'q' || place === 'r' || place === 'm') && k === 'e') || (place === 'q' && k === 'a') || (place === 'm' && k === 'r'))

/** Where a calculation (+, &, =, % ...) stands, its operands are. */
const operandPlace = (place: Place): Place => (place === 'r' ? 'm' : place === 'q' ? 'v' : place === 'd' ? 'b' : place === 'g' ? 'a' : place)

/** What a formula's names stand for. */
export interface LegacyEnv {
  name(upper: string, sheet?: string): Info | undefined
  /** Results by the shape of the formula; belongs to one state of the names. */
  cache?: Map<string, string | Legacy>
  /** The last formulas that needed no change, read and written. */
  read?: Recent[]
  written?: Recent[]
}
interface Recent {
  formula: string
  dynamic: boolean
}

/** What the definition of a name makes of it: single cells and constants stay one value, all else can be more. */
export function nameInfo(definition: string): Info {
  const n = tryParse(definition.replace(/^=/, '')).ast
  if (!n) return { k: 'r' }
  switch (n.type) {
    case 'num':
      return { k: 's', fixed: isFixed(n.value) }
    case 'str':
    case 'bool':
    case 'err':
      return S
    case 'unary':
      return n.op !== '@' && n.arg.type === 'num' ? S : { k: 'r' }
    case 'ref':
      return n.ref.kind === 'cell' ? CELL : refInfo(n)
    case 'func':
      return n.name === 'TRUE' || n.name === 'FALSE' ? S : { k: 'r' }
    case 'array':
      return { k: 'r', list: true }
    default:
      return { k: 'r' }
  }
}

const isFixed = (v: number): boolean => Number.isInteger(v) && v > 0 && v < 65536

function refInfo(n: NodeOf<'ref'>): Info {
  const r = n.ref
  if (r.kind === 'error') return CELL
  const tall = r.kind !== 'rows' && (r.kind === 'cols' || r.r2 > r.r1), wide = r.kind !== 'cols' && (r.kind === 'rows' || r.c2 > r.c1)
  const cols1 = r.c2 === r.c1, rows1 = r.r2 === r.r1
  const line = (tall && cols1) || (wide && rows1)
  if (r.kind === 'cell') return r.sheet2 !== undefined ? { k: 'r', ref: true } : CELL
  return { k: 'r', ref: true, line }
}

interface Edit {
  at: number
  /** Characters taken out (0 for an insertion). */
  del: number
  put: string
}

type Vars = Map<string, Info> | null

class Walk {
  /** `insert`: a file formula, "@" goes where it is needed. Otherwise a shown one: "@" that is implied goes. */
  edits: Edit[] = []
  /** Something here would have got an "@" and has none: only a dynamic array says that. */
  dynamic = false
  constructor(
    readonly insert: boolean,
    readonly env: LegacyEnv
  ) {}

  /** Visit an expression at a place; returns what it gives there, its own "@" included. */
  visit(n: Node, place: Place, vars: Vars): Info {
    if (n.type === 'unary' && n.op === '@') return this.at(n, place, vars)
    const info = this.inner(n, place, vars)
    return needsAt(place, info.k) ? this.mark(n, info) : info
  }

  /** The same, and whatever it gives becomes one value. */
  private single(n: Node, place: Place, vars: Vars): Info {
    const edits = this.edits.length, dynamic = this.dynamic
    const info = this.visit(n, place, vars)
    if (info.k === 's') {
      // (a shown "@" that visit() took for one of its own is this one)
      if (this.insert || n.type !== 'unary' || n.op !== '@') return info
      this.edits.length = edits
      this.dynamic = dynamic
      if (this.inner(n.arg, place, vars).k === 's') {
        this.edits.length = edits
        this.dynamic = dynamic
        return this.visit(n, place, vars)
      }
      this.edits.push({ at: n.at ?? n.s, del: 1, put: '' })
      return info
    }
    return this.mark(n, info)
  }

  /** Something that gives more than one value where one belongs. */
  private mark(n: Node, info: Info): Info {
    if (this.insert) {
      // Table[Column] is shown as Table[@Column].
      if (n.type === 'struct' && n.spec.col1 !== undefined && n.spec.col2 === undefined && !n.spec.specials.length) {
        const from = n.at ?? n.s
        this.edits.push({ at: from, del: (n.to ?? n.e) - from, put: formatStructured({ ...n.spec, specials: ['#This Row'] }) })
      } else if (n.type === 'bin' && n.op !== ':' && n.op !== ' ') {
        this.edits.push({ at: n.s, del: 0, put: n.at === undefined ? '@(' : '@' })
        if (n.at === undefined) this.edits.push({ at: n.e, del: 0, put: ')' })
      } else this.edits.push({ at: n.at ?? n.s, del: 0, put: '@' })
    } else this.dynamic = true
    return info.ref ? CELL : S
  }

  private at(n: NodeOf<'unary'>, place: Place, vars: Vars): Info {
    if (!this.insert) {
      const edits = this.edits.length, dynamic = this.dynamic
      const info = this.inner(n.arg, place, vars)
      if (needsAt(place, info.k)) {
        this.edits.push({ at: n.at ?? n.s, del: 1, put: '' })
        return info.ref ? CELL : S
      }
      this.edits.length = edits
      this.dynamic = dynamic
    }
    // An "@" of its own (SINGLE in files): takes a range or an array.
    return this.visit(n.arg, 'r', vars).ref ? CELL : S
  }

  private args(n: { args: Node[] }, place: Place, vars: Vars): void {
    for (const a of n.args) this.visit(a, place, vars)
  }

  /** What an expression gives at a place, before its own "@". */
  private inner(n: Node, place: Place, vars: Vars): Info {
    switch (n.type) {
      case 'num':
        return { k: 's', fixed: isFixed(n.value) }
      case 'str':
      case 'bool':
      case 'missing':
        return S
      case 'err':
        return CELL
      case 'array':
        return { k: 'a' }
      case 'ref':
        return refInfo(n)
      case 'name':
        return (n.sheet === undefined ? vars?.get(n.upper) : undefined) ?? this.env.name(n.upper, n.sheet) ?? (signature(n.upper) ? S : { k: 'r', ref: true })
      case 'struct': {
        const { specials, col1, col2 } = n.spec
        const row = specials.length === 1 && specials[0] !== '#All' && specials[0] !== '#Data'
        if (row && col1 !== undefined && (col2 === undefined || col2 === col1)) return CELL
        return { k: 'r', ref: true, line: !specials.length && col1 !== undefined && col2 === undefined }
      }
      case 'unary':
      case 'postfix': {
        const a = this.visit(n.arg, operandPlace(place), vars)
        return a.k === 's' ? (a.maybe ? MAYBE : S) : { k: 'a' }
      }
      case 'bin': {
        if (n.op === ':') {
          this.visit(n.left, 'r', vars)
          this.visit(n.right, 'r', vars)
          return { k: 'r', ref: true }
        }
        if (n.op === ' ') {
          const a = this.visit(n.left, 'r', vars), b = this.visit(n.right, 'r', vars)
          return a.k === 's' || b.k === 's' ? CELL : { k: 'r', ref: true }
        }
        const p = operandPlace(place)
        const a = this.visit(n.left, p, vars), b = this.visit(n.right, p, vars)
        return a.k === 's' && b.k === 's' ? (a.maybe || b.maybe ? MAYBE : S) : { k: 'a' }
      }
      case 'union':
        for (const i of n.items) this.visit(i, 'r', vars)
        return CELL
      case 'spill':
        this.visit(n.arg, 'r', vars)
        return { k: 'x', ref: true }
      case 'call':
        this.visit(n.callee, 'r', vars)
        this.args(n, 'r', vars)
        return { k: 'r' }
      case 'func':
        return this.func(n, place, vars)
    }
  }

  private func(n: NodeOf<'func'>, place: Place, vars: Vars): Info {
    const { name, args } = n
    if (name === 'LET') {
      const inside = new Map(vars ?? [])
      for (let i = 0; i + 1 < args.length; i += 2) {
        const v = this.visit(args[i + 1], 'r', inside), id = args[i]
        if (id.type === 'name') inside.set(id.upper, v.k === 's' ? v : { k: 'r', ref: v.ref })
      }
      return args.length ? this.visit(args[args.length - 1], 'r', inside) : S
    }
    if (name === 'LAMBDA') {
      const inside = new Map(vars ?? [])
      for (const p of args.slice(0, -1)) if (p.type === 'name') inside.set(p.upper, { k: 'r', ref: true })
      if (args.length) this.visit(args[args.length - 1], 'r', inside)
      return S
    }
    if (name === 'SINGLE' || name === 'ANCHORARRAY') {
      const a = args.map((x) => this.visit(x, 'r', vars))
      return name === 'SINGLE' ? (a[0]?.ref ? CELL : S) : { k: 'x', ref: true }
    }
    const sig = signature(name)
    if (!sig) {
      this.args(n, 'r', vars)
      return { k: 'r' }
    }
    const column = COLUMN_OF[place]
    const placeOf = (i: number): Place => {
      const letter = letterAt(sig.args, i)
      if (letter === 'A' && (name === 'INDEX' || name === 'FREQUENCY' || name === 'LOOKUP')) return 'g'
      return PLACES[letter][letter !== 'O' ? column : place === 'd' ? 3 : place === 'g' ? 0 : column]
    }
    const choice = (name === 'IF' || name === 'CHOOSE') && args.length > 0
    let infos: Info[]
    if (choice && (place === 'v' || place === 'm')) {
      // Choosing with an array where one value is expected: the array is one value if there is a range to choose from.
      const from = args.slice(1).map((a, i) => this.visit(a, placeOf(i + 1), vars))
      const range = from.some((x) => x.k === 'r' && !x.list)
      infos = [range ? this.single(args[0], 'm', vars) : this.visit(args[0], 'm', vars), ...from]
    } else infos = args.map((a, i) => this.visit(a, placeOf(i), vars))
    const many = infos.some((x) => x.k !== 's' || x.maybe)
    switch (name) {
      case 'IF':
      case 'CHOOSE':
        return many || args.some((a, i) => i > 0 && a.type === 'union')
          ? { k: 'r', ref: true, list: !infos.some((x, i) => i > 0 && x.k === 'r' && !x.list) }
          : { k: 's', ref: infos.slice(1).some((x) => x.ref) }
      case 'IFERROR':
      case 'IFNA':
      case 'HYPERLINK':
        return many ? { k: 'e' } : S
      case 'ROW':
      case 'COLUMN':
      case 'FORMULATEXT':
      case 'ISFORMULA':
        return infos[0] && infos[0].k !== 's' ? { k: 'e' } : S
      case 'INDEX': {
        if (!infos[0] || infos[0].k === 's') return CELL
        const fixed = (i: number) => args[i] === undefined || !!infos[i].fixed
        return infos[0].ref && args[1] && fixed(1) && fixed(2) ? CELL : { k: 'r', ref: infos[0].ref }
      }
      case 'OFFSET': {
        if (infos.slice(1).some((x) => x.k !== 's')) return { k: 'r', ref: true }
        const oneBy = (i: number) => (args[i] === undefined ? infos[0].k === 's' : args[i].type === 'num' && (args[i] as NodeOf<'num'>).value === 1)
        return oneBy(3) && oneBy(4) ? CELL : { k: 'r', ref: true }
      }
      case 'XLOOKUP': {
        const [, find, give, none] = infos
        return give && (!none || none.k === 's') && (give.k === 's' || (find.line && give.line)) ? CELL : { k: 'x', ref: true }
      }
      case 'MATCH':
        return { ...this.lifted(sig, infos, column), fixed: true }
      default:
        if (sig.result !== 's') return { k: sig.result, ref: sig.result === 'r' || name === 'TAKE' || name === 'DROP' }
        return this.lifted(sig, infos, column)
    }
  }

  /** A function of single values given arrays gives an array (given a range outside of SUMPRODUCT, it takes that for one value). */
  private lifted(sig: Signature, infos: Info[], column: number): Info {
    let maybe = false
    for (let i = 0; i < infos.length; i++) {
      const { k, ref } = infos[i], letter = letterAt(sig.args, i)
      const one = letter === 'V' || letter === 'O'
      if (!one && letter !== 'X') continue
      if (k === 'a' || (k === 'x' && one) || (k === 'r' && one && column === 3)) return { k: 'a' }
      if (infos[i].maybe || (k === 'r' && !ref)) maybe = true
    }
    return maybe ? MAYBE : S
  }
}

function apply(text: string, edits: Edit[]): string {
  if (!edits.length) return text
  let out = '', at = 0
  for (const e of [...edits].sort((a, b) => a.at - b.at)) {
    out += text.slice(at, e.at) + e.put
    at = e.at + e.del
  }
  return out + text.slice(at)
}

function parsed(formula: string): Node | null {
  try {
    return parseFormula(formula)
  } catch {
    return null
  }
}

/** A shown formula in the terms of files. */
export interface Legacy {
  /** Formula text in which an "@" that ordinary formulas imply is left out. One that is still there is SINGLE in files. */
  text: string
  /** It has to be stored as a dynamic array: as an ordinary formula it would mean something else. */
  dynamic: boolean
}

// ---------------------------------------------------------------------------
// One analysis per shape: A1*B1, A2*B2, ... share a result.
// ---------------------------------------------------------------------------

/** Texts, quoted sheet names, and A1 references or ranges (not parts of longer words, not functions like LOG10). */
const PARTS = /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.$\\?\u0080-\uFFFF])(\$?[A-Za-z]{1,3})(\$?\d{1,7})(?::(\$?[A-Za-z]{1,3})(\$?\d{1,7}))?(?![\w.(\\?\u0080-\uFFFF])/g
const bare = (s: string): string => (s.charCodeAt(0) === 36 ? s.slice(1) : s)

function shapeOf(formula: string, refs: string[]): string {
  return formula.replace(PARTS, (m: string, c1?: string, r1?: string, c2?: string, r2?: string) => {
    if (c1 === undefined) return m
    refs.push(m)
    if (c2 === undefined) return 'A1'
    const wide = bare(c1).toUpperCase() !== bare(c2).toUpperCase(), tall = bare(r1!) !== bare(r2!)
    return wide ? (tall ? 'A1:B2' : 'A1:B1') : tall ? 'A1:A2' : 'A1:A1'
  })
}
function fill(shape: string, refs: string[]): string {
  let i = 0
  return shape.replace(PARTS, (m: string, c1?: string) => (c1 === undefined ? m : refs[i++]))
}

const MAX_SHAPES = 20_000
/** Nothing in it can be more than one value: only cells, numbers, texts and calculations with them. */
const PLAIN = /^(?:"[^"]*"|(?<![\w.])\$?[A-Za-z]{1,3}\$?\d{1,7}(?![\w.(:!])|\d+(?:\.\d+)?|[-+*/^&=<>%(), ])*$/

function byShape<T extends string | Legacy>(formula: string, env: LegacyEnv, prefix: string, make: (f: string) => T, map: (t: T, refs: string[]) => T): T {
  const cache = (env.cache ??= new Map())
  const refs: string[] = []
  const shape = shapeOf(formula, refs)
  const key = prefix + shape
  let hit = cache.get(key) as T | undefined
  if (hit === undefined) {
    hit = make(shape)
    if (cache.size >= MAX_SHAPES) cache.clear()
    cache.set(key, hit)
  }
  return map(hit, refs)
}

const isDigit = (c: number) => c >= 48 && c <= 57
const isLetter = (c: number) => (c | 32) >= 97 && (c | 32) <= 122
/** Characters that go on with a word (or make it a function or a sheet). */
const goesOn = (c: number) => isDigit(c) || isLetter(c) || c === 95 || c === 46 || c === 40 || c === 33 || c === 92 || c === 63 || c > 127

/**
 * Whether two formulas differ in nothing but the row numbers of their cells, as formulas filled down do. (A range
 * of one row and one of several differ.) Much quicker than working out the shape of both.
 */
export function sameButRows(a: string, b: string): boolean {
  const n = a.length, m = b.length
  let i = 0, j = 0
  let quote = 0 // the quote we are in
  let word = 0 // letters of what may be a cell: 1 to 3; 4: another word
  let dollar = false // "$" after those letters
  let a0 = -1, a1 = -1, b0 = -1, b1 = -1 // the row before a ":"
  while (i < n && j < m) {
    const c = a.charCodeAt(i)
    if (quote) {
      if (c !== b.charCodeAt(j)) return false
      if (c === quote) quote = 0
    } else if (isDigit(c)) {
      const s = i, t = j
      while (isDigit(a.charCodeAt(i))) i++
      while (isDigit(b.charCodeAt(j))) j++
      const cell = word > 0 && word < 4 && !goesOn(a.charCodeAt(i)) && !goesOn(b.charCodeAt(j))
      if (!cell && a.slice(s, i) !== b.slice(t, j)) return false
      if (cell) {
        if (a0 >= 0 && (a.slice(a0, a1) === a.slice(s, i)) !== (b.slice(b0, b1) === b.slice(t, j))) return false
        if (a.charCodeAt(i) === 58) { a0 = s; a1 = i; b0 = t; b1 = j } else a0 = -1
      }
      word = cell ? 0 : 4
      dollar = false
      continue
    } else {
      if (c !== b.charCodeAt(j)) return false
      if (isLetter(c)) word = dollar || word > 2 ? 4 : word + 1
      else if (c === 36) dollar = word > 0
      else if (c === 95 || c === 46 || c === 92 || c === 63 || c > 127) word = 4
      else {
        word = 0
        dollar = false
        if (c === 34 || c === 39) quote = c
        if (c !== 58) a0 = -1
      }
    }
    i++
    j++
  }
  return i === n && j === m
}

const RECENT = 24
const known = (list: Recent[] | undefined, formula: string): Recent | undefined => list?.find((x) => sameButRows(x.formula, formula))
function remember(list: Recent[], formula: string, dynamic: boolean): void {
  if (list.length === RECENT) list.shift()
  list.push({ formula, dynamic })
}

/** The text of an ordinary file formula (no leading "=", prefixes removed) as Excel shows it: with "@" where it matters. */
export function fromLegacy(formula: string, env: LegacyEnv): string {
  if (PLAIN.test(formula) || known(env.read, formula)) return formula
  const text = byShape<string>(
    formula,
    env,
    '<',
    (shape) => {
      const ast = parsed(shape)
      if (!ast) return shape
      const w = new Walk(true, env)
      w.visit(ast, 'v', null)
      return apply(shape, w.edits)
    },
    (out, refs) => (refs.length ? fill(out, refs) : out)
  )
  if (text === formula) remember((env.read ??= []), formula, false)
  return text
}

/** A formula as shown and stored in the model, in the terms of files. */
export function toLegacy(formula: string, env: LegacyEnv): Legacy {
  if (PLAIN.test(formula)) return { text: formula, dynamic: false }
  const before = known(env.written, formula)
  if (before) return { text: formula, dynamic: before.dynamic }
  const hit = byShape<Legacy>(
    formula,
    env,
    '>',
    (shape) => {
      const ast = parsed(shape)
      if (!ast) return { text: shape, dynamic: false }
      const w = new Walk(false, env)
      w.visit(ast, 'v', null)
      return w.dynamic ? { text: shape, dynamic: true } : { text: apply(shape, w.edits), dynamic: false }
    },
    (r) => r
  )
  if (hit.dynamic || !formula.includes('@')) {
    remember((env.written ??= []), formula, hit.dynamic)
    return { text: formula, dynamic: hit.dynamic }
  }
  const refs: string[] = []
  shapeOf(formula, refs)
  return { text: fill(hit.text, refs), dynamic: false }
}

/** Names as the formulas of one sheet see them. `sheetOf`: the scope of a sheet name written before a name. */
export function namesEnv(names: readonly Pick<DefinedName, 'name' | 'formula' | 'scopeSheetId'>[], scope?: string, sheetOf?: (name: string) => string | undefined): LegacyEnv {
  const infos = new Map<string, Info>()
  const find = (upper: string, sheetId?: string): Info | undefined => {
    const key = `${sheetId ?? ''}\n${upper}`
    let hit = infos.get(key)
    if (hit) return hit
    const def = (sheetId && names.find((n) => n.scopeSheetId === sheetId && n.name.toUpperCase() === upper)) || names.find((n) => !n.scopeSheetId && n.name.toUpperCase() === upper)
    if (!def) return undefined
    infos.set(key, (hit = nameInfo(def.formula)))
    return hit
  }
  return { name: (upper, sheet) => find(upper, sheet === undefined ? scope : sheetOf?.(sheet)), cache: new Map() }
}

/**
 * Runtime value model for the formula evaluator.
 *
 *   Scalar   = number | string | boolean | null (blank) | ErrorValue
 *   Matrix   = 2D array of scalars (array constants, dynamic-array results)
 *   RefValue = one or more rectangular areas on sheets (references)
 *   LambdaValue = a LAMBDA closure (or a built-in function used as a value)
 *
 * Coercion and comparison follow Excel's rules; text is read and written in the user's region.
 */
import { errorText, isError, type CellValue, type ErrorCode, type ErrorValue } from '../model/types'
import { parseInput } from '../commands/input'
import { US, userRegion, type Region } from '../locale/region'
import type { Node } from './parser'

export type Scalar = CellValue

// ---------------------------------------------------------------------------
// Errors
// ---------------------------------------------------------------------------

function mk(code: ErrorCode): ErrorValue {
  return Object.freeze({ type: 'error', code }) as ErrorValue
}

/** Shared, frozen error values. Functions may `throw` these to abort with an error. */
export const ERR = {
  NULL: mk('#NULL!'),
  DIV0: mk('#DIV/0!'),
  VALUE: mk('#VALUE!'),
  REF: mk('#REF!'),
  NAME: mk('#NAME?'),
  NUM: mk('#NUM!'),
  NA: mk('#N/A'),
  SPILL: mk('#SPILL!'),
  CALC: mk('#CALC!'),
  GETTING_DATA: mk('#GETTING_DATA'),
  CONNECT: mk('#CONNECT!'),
  BLOCKED: mk('#BLOCKED!'),
  BUSY: mk('#BUSY!')
} as const

const ERR_BY_CODE: Record<string, ErrorValue> = {}
for (const e of Object.values(ERR)) ERR_BY_CODE[e.code] = e

export function errorFromCode(code: string): ErrorValue | undefined {
  return ERR_BY_CODE[code.toUpperCase()]
}

export const ERROR_CODES = Object.keys(ERR_BY_CODE)

/** An error. A picture or data type in a cell is none (as for ISERROR), though calculating with it gives #VALUE!. */
export function isErr(v: unknown): v is ErrorValue {
  return typeof v === 'object' && v !== null && (v as ErrorValue).type === 'error' && (v as ErrorValue).picture === undefined && (v as ErrorValue).data === undefined
}

/** What an error or a picture gives in a calculation. */
const fault = (v: Scalar): ErrorValue => (isErr(v) ? v : ERR.VALUE)
/** The error a value brings into a sum: its own, or #VALUE! for a picture; null for any other value. */
export const errorOf = (v: unknown): ErrorValue | null => (isError(v) ? fault(v) : null)

// ---------------------------------------------------------------------------
// Composite values
// ---------------------------------------------------------------------------

export class Matrix {
  constructor(
    public readonly rows: number,
    public readonly cols: number,
    public readonly data: Scalar[]
  ) {}

  get(r: number, c: number): Scalar {
    return this.data[r * this.cols + c]
  }

  static fromRows(rows: Scalar[][]): Matrix {
    const r = rows.length
    let c = 0
    for (const x of rows) if (x.length > c) c = x.length // a loop: spreading 100k+ rows overflows the stack
    const data: Scalar[] = new Array(r * c)
    // ragged rows are padded with #N/A; blanks (null) stay blank
    for (let i = 0; i < r; i++) {
      const row = rows[i]
      for (let j = 0; j < c; j++) {
        const v = row[j]
        data[i * c + j] = v === undefined ? ERR.NA : v
      }
    }
    return new Matrix(r, c, data)
  }

  static filled(rows: number, cols: number, v: Scalar): Matrix {
    return new Matrix(rows, cols, new Array(rows * cols).fill(v))
  }

  static build(rows: number, cols: number, f: (r: number, c: number) => Scalar): Matrix {
    const data: Scalar[] = new Array(rows * cols)
    for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) data[i * cols + j] = f(i, j)
    return new Matrix(rows, cols, data)
  }

  /** Column vector. */
  static col(values: Scalar[]): Matrix {
    return new Matrix(values.length, 1, values)
  }

  static row(values: Scalar[]): Matrix {
    return new Matrix(1, values.length, values)
  }

  toRows(): Scalar[][] {
    const out: Scalar[][] = []
    for (let i = 0; i < this.rows; i++) out.push(this.data.slice(i * this.cols, (i + 1) * this.cols))
    return out
  }

  map(f: (v: Scalar, r: number, c: number) => Scalar): Matrix {
    return Matrix.build(this.rows, this.cols, (r, c) => f(this.get(r, c), r, c))
  }

  rowAt(r: number): Scalar[] {
    return this.data.slice(r * this.cols, (r + 1) * this.cols)
  }

  colAt(c: number): Scalar[] {
    const out: Scalar[] = []
    for (let r = 0; r < this.rows; r++) out.push(this.data[r * this.cols + c])
    return out
  }

  transpose(): Matrix {
    return Matrix.build(this.cols, this.rows, (r, c) => this.get(c, r))
  }
}

/** A rectangular area on a sheet (inclusive, normalized, 0-based). */
export interface Area {
  sheetId: string
  r1: number
  c1: number
  r2: number
  c2: number
}

export class RefValue {
  constructor(public readonly areas: Area[]) {}

  get single(): Area | undefined {
    return this.areas.length === 1 ? this.areas[0] : undefined
  }

  get isCell(): boolean {
    const a = this.single
    return !!a && a.r1 === a.r2 && a.c1 === a.c2
  }

  static cell(sheetId: string, row: number, col: number): RefValue {
    return new RefValue([{ sheetId, r1: row, c1: col, r2: row, c2: col }])
  }

  static area(sheetId: string, r1: number, c1: number, r2: number, c2: number): RefValue {
    return new RefValue([{ sheetId, r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) }])
  }
}

/**
 * An array of references: OFFSET, INDIRECT, TAKE or DROP with an array of arguments. As values they are #VALUE! (so
 * this is what the matrix holds), but functions that take a reference work on each: SUBTOTAL(9,OFFSET(A1,{0;1;2},0)).
 */
export class RefMatrix extends Matrix {
  constructor(
    rows: number,
    cols: number,
    data: Scalar[],
    public readonly refs: (RefValue | undefined)[]
  ) {
    super(rows, cols, data)
  }

  /** The reference (or error) of a position, repeating a single row or column. */
  at(r: number, c: number): RefValue | Scalar {
    const rr = this.rows === 1 ? 0 : r
    const cc = this.cols === 1 ? 0 : c
    if (rr >= this.rows || cc >= this.cols) return ERR.NA
    const i = rr * this.cols + cc
    return this.refs[i] ?? this.data[i]
  }
}

export interface ScopeLike {
  get(name: string): Value | undefined
}

export class LambdaValue {
  constructor(
    public readonly params: string[],
    public readonly body: Node | null,
    public readonly scope: ScopeLike | null,
    /** Set for eta-reduced built-in functions (e.g. BYROW(A1:C3, SUM)). */
    public readonly builtin?: string
  ) {}
}

/** Marker for an omitted argument (e.g. LAMBDA parameter not supplied, IF(A1,,1)). */
export const MISSING: { readonly missing: true } = Object.freeze({ missing: true as const })
export type Missing = typeof MISSING

export type Value = Scalar | Matrix | RefValue | LambdaValue | Missing

export function isMissing(v: unknown): v is Missing {
  return v === MISSING
}

// ---------------------------------------------------------------------------
// Number <-> text
// ---------------------------------------------------------------------------

/**
 * Convert a number to text the way Excel does in concatenation / text functions:
 * up to 15 significant digits, scientific notation for very large/small values. In the invariant form.
 */
export function numberToText(n: number): string {
  if (n === 0) return '0'
  if (!isFinite(n)) return '#NUM!'
  const sign = n < 0 ? '-' : ''
  const v = Number(Math.abs(n).toPrecision(15))
  const ex = v.toExponential(14) // "d.dddddddddddddde+X"
  const ei = ex.indexOf('e')
  const exp = parseInt(ex.slice(ei + 1), 10)
  if (exp >= 15 || exp < -9) {
    const digits = stripZeros(ex.slice(0, ei))
    const ea = Math.abs(exp)
    return `${sign}${digits}E${exp < 0 ? '-' : '+'}${ea < 10 ? '0' + ea : ea}`
  }
  return sign + stripZeros(v.toFixed(Math.max(0, 14 - exp)))
}

function stripZeros(s: string): string {
  if (!s.includes('.')) return s
  s = s.replace(/0+$/, '')
  if (s.endsWith('.')) s = s.slice(0, -1)
  return s
}

/** The same with the decimal sign of the user's region, as formulas show it. */
export function numberText(n: number, r: Region = userRegion()): string {
  const s = numberToText(n)
  return r.decimal === '.' ? s : s.replace('.', r.decimal)
}

/** Parse text as a number like VALUE() does (numbers, %, currency, dates, times). */
export function parseNumber(text: string, r: Region = userRegion()): number | null {
  const t = text.trim()
  if (t === '') return null
  // fast path for plain numbers
  const plain = /^[+-]?(\d+\.?\d*|\.\d+)(?:[eE]([+-]?\d+))?$/.exec(t)
  if (plain && (r.decimal === '.' || !t.includes('.'))) {
    const n = parseFloat(t)
    // Out of the range of a number: text (Excel has no smaller numbers than 2.2E-308 either).
    if (plain[2] !== undefined && (Math.abs(+plain[2]) > 308 || (n !== 0 && Math.abs(n) < 2.2e-308))) return null
    return Math.abs(n) < 1e308 ? n : null
  }
  const p = parseInput(t, undefined, r)
  if (p.formula !== undefined) return null
  return typeof p.value === 'number' ? p.value : null
}

// ---------------------------------------------------------------------------
// Coercion (return ErrorValue on failure)
// ---------------------------------------------------------------------------

/** x ^ y; as in Excel a negative base has odd roots: (-8)^(1/3) is -2. */
export function power(x: number, y: number): number {
  const r = Math.pow(x, y)
  if (!isNaN(r) || !(x < 0)) return r
  const inv = 1 / y
  return Math.abs(inv - Math.round(inv)) < 1e-10 && Math.round(inv) % 2 !== 0 ? -Math.pow(-x, y) : r
}

export function toNumber(v: Scalar): number | ErrorValue {
  switch (typeof v) {
    case 'number':
      return v
    case 'boolean':
      return v ? 1 : 0
    case 'string': {
      const n = parseNumber(v)
      return n === null ? ERR.VALUE : n
    }
    default:
      return v === null ? 0 : fault(v)
  }
}

export function toText(v: Scalar): string | ErrorValue {
  switch (typeof v) {
    case 'string':
      return v
    case 'number':
      return numberText(v)
    case 'boolean':
      return v ? 'TRUE' : 'FALSE'
    default:
      return v === null ? '' : fault(v)
  }
}

export function toBool(v: Scalar): boolean | ErrorValue {
  switch (typeof v) {
    case 'boolean':
      return v
    case 'number':
      return v !== 0
    case 'string': {
      const u = v.toUpperCase()
      if (u === 'TRUE') return true
      if (u === 'FALSE') return false
      return ERR.VALUE
    }
    default:
      return v === null ? false : fault(v)
  }
}

// ---------------------------------------------------------------------------
// Comparison
// ---------------------------------------------------------------------------

const collator = new Intl.Collator('en', { sensitivity: 'accent', numeric: false })

/** The order of the ASCII characters in Excel, lower case. */
const ORDER = ' !"#$%&()*,./:;?@[\\]^_`{|}~+<=>0123456789abcdefghijklmnopqrstuvwxyz'
const WEIGHT = new Uint8Array(128)
for (let i = 0; i < ORDER.length; i++) WEIGHT[ORDER.charCodeAt(i)] = 32 + i
for (let i = 0; i < 32; i++) WEIGHT[i] = i

/**
 * Case-insensitive text comparison in Excel's order. Hyphens and apostrophes count only between texts that are equal
 * without them ("coop", "co-op", "corp").
 */
export function compareText(a: string, b: string): number {
  if (a === b) return 0
  const la = a.toLowerCase()
  const lb = b.toLowerCase()
  if (la === lb) return 0
  const marks = MARKS.test(la) || MARKS.test(lb)
  const c = marks ? compareLetters(la.replace(ALL_MARKS, ''), lb.replace(ALL_MARKS, '')) : compareLetters(la, lb)
  if (c) return c
  return (marks ? compareMarks(la, lb) : 0) || (la < lb ? -1 : 1)
}

const MARKS = /['-]/
const ALL_MARKS = /['-]/g

function compareLetters(a: string, b: string): number {
  const n = Math.min(a.length, b.length)
  for (let i = 0; i < n; i++) {
    const x = a.charCodeAt(i)
    const y = b.charCodeAt(i)
    if (x > 127 || y > 127) return Math.sign(collator.compare(a, b))
    if (x !== y) return WEIGHT[x] < WEIGHT[y] ? -1 : 1
  }
  return Math.sign(a.length - b.length)
}

/** The text without marks comes first, then the one whose first mark is further back; "'" comes before "-". */
function compareMarks(a: string, b: string): number {
  const of = (s: string) => [...s.matchAll(ALL_MARKS)].map((m, i) => [m.index - i, m[0] === "'" ? 0 : 1])
  const x = of(a)
  const y = of(b)
  for (let i = 0; i < Math.min(x.length, y.length); i++) {
    if (x[i][0] !== y[i][0]) return x[i][0] > y[i][0] ? -1 : 1
    if (x[i][1] !== y[i][1]) return x[i][1] - y[i][1]
  }
  return Math.sign(x.length - y.length)
}

/** Numbers are equal when they agree to ~15 significant digits (Excel semantics). */
export function numEq(a: number, b: number): boolean {
  if (a === b) return true
  const m = Math.max(Math.abs(a), Math.abs(b))
  return Math.abs(a - b) <= m * 1e-15
}

function typeRank(v: Scalar): number {
  switch (typeof v) {
    case 'number':
      return 1
    case 'string':
      return 2
    case 'boolean':
      return 3
    default:
      return 0
  }
}

/**
 * Compare two non-error scalars with Excel's comparison-operator semantics:
 * numbers < text < logicals; blank equals 0 / "" / FALSE depending on the other side.
 */
export function compareScalars(a: Scalar, b: Scalar): number {
  if (a === null) a = b === null ? 0 : typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
  const ra = typeRank(a)
  const rb = typeRank(b)
  if (ra !== rb) return ra < rb ? -1 : 1
  if (typeof a === 'number') {
    const bn = b as number
    return numEq(a, bn) ? 0 : a < bn ? -1 : 1
  }
  if (typeof a === 'string') return compareText(a, b as string)
  if (typeof a === 'boolean') return a === b ? 0 : a ? 1 : -1
  return 0
}

/** Equality used by lookups (MATCH/XLOOKUP exact): same type required, text case-insensitive. */
export function lookupEquals(a: Scalar, b: Scalar): boolean {
  if (typeof a === 'number' && typeof b === 'number') return numEq(a, b)
  if (typeof a === 'string' && typeof b === 'string') return a.length === b.length ? a.toLowerCase() === b.toLowerCase() : false
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b
  if (isError(a) && isError(b)) return errorText(a) === errorText(b)
  return false
}

// ---------------------------------------------------------------------------
// Wildcards
// ---------------------------------------------------------------------------

const wildcardCache = new Map<string, RegExp | null>()

/** Compile an Excel wildcard pattern (* ? ~) to a case-insensitive anchored regex; null when no wildcards. */
export function wildcardRegex(pattern: string): RegExp | null {
  let cached = wildcardCache.get(pattern)
  if (cached !== undefined) return cached
  if (!/[*?~]/.test(pattern)) {
    cached = null
  } else {
    let re = ''
    for (let i = 0; i < pattern.length; i++) {
      const ch = pattern[i]
      if (ch === '~' && i + 1 < pattern.length && '*?~'.includes(pattern[i + 1])) {
        re += '\\' + pattern[++i]
      } else if (ch === '*') re += '[\\s\\S]*'
      else if (ch === '?') re += '[\\s\\S]'
      else re += ch.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')
    }
    cached = new RegExp('^' + re + '$', 'i')
  }
  if (wildcardCache.size > 5000) wildcardCache.clear()
  wildcardCache.set(pattern, cached)
  return cached
}

/** Excel-style rounding helper for display-independent rounding (half away from zero). */
export function roundHalfAway(x: number, digits: number): number {
  if (!isFinite(x)) return x
  if (digits > 15 || x === 0) return x
  const sign = x < 0 ? -1 : 1
  const ax = Math.abs(x)
  // round via decimal string at 15 significant digits to avoid binary artefacts (1.005 -> 1.01)
  const p = parseFloat(ax.toPrecision(15))
  if (digits >= 0) {
    const f = Math.pow(10, digits)
    const r = Math.round(parseFloat((p * f).toPrecision(15))) / f
    return sign * r
  }
  const f = Math.pow(10, -digits)
  return sign * Math.round(p / f) * f
}

/**
 * Hash key for exact-match lookups, consistent with lookupEquals: numbers at 15
 * significant digits, text case-insensitively. Blanks have no key (null).
 */
export function lookupKey(v: Scalar): string | null {
  switch (typeof v) {
    case 'number':
      return 'n' + (Number.isInteger(v) && Math.abs(v) < 1e15 ? v : Number(v.toPrecision(15)))
    case 'string':
      return 's' + v.toLowerCase()
    case 'boolean':
      return v ? 'b1' : 'b0'
    default:
      return v === null ? null : 'e' + errorText(v as ErrorValue)
  }
}

/**
 * Helpers shared by function implementations. Coercion helpers THROW error
 * values (caught by the dispatcher), which keeps function bodies short.
 */
import { errorText, type ErrorValue } from '../../model/types'
import type { Ctx } from '../evaluator'
import type { CritKey } from '../rangecache'
import { quoteSheetName } from '../../model/address'
import { onRegionChange } from '../../locale/region'
import {
  ERR,
  isErr,
  LambdaValue,
  Matrix,
  MISSING,
  RefValue,
  compareText,
  errorOf,
  lookupEquals,
  numEq,
  parseNumber,
  toBool,
  toNumber,
  toText,
  wildcardRegex,
  type Area,
  type Scalar,
  type Value
} from '../values'

export { ERR, isErr, Matrix, RefValue, LambdaValue, MISSING }
export type { Scalar, Value, Area }

// ---------------------------------------------------------------------------
// Scalar coercion (throwing)
// ---------------------------------------------------------------------------

export function num(v: Scalar | undefined): number {
  if (typeof v === 'number') return v
  if (v === undefined) return 0
  const n = toNumber(v)
  if (isErr(n)) throw n
  return n
}

/** Number with default when the argument was omitted entirely (undefined). Blank (null) -> 0. */
export function numOr(v: Scalar | undefined, def: number): number {
  return v === undefined ? def : num(v)
}

export function int(v: Scalar | undefined): number {
  return Math.trunc(num(v))
}

export function intOr(v: Scalar | undefined, def: number): number {
  return v === undefined ? def : Math.trunc(num(v))
}

export function str(v: Scalar | undefined): string {
  if (typeof v === 'string') return v
  if (v === undefined) return ''
  const s = toText(v)
  if (isErr(s)) throw s
  return s
}

export function bool(v: Scalar | undefined): boolean {
  if (typeof v === 'boolean') return v
  if (v === undefined) return false
  const b = toBool(v)
  if (isErr(b)) throw b
  return b
}

export function boolOr(v: Scalar | undefined, def: boolean): boolean {
  return v === undefined ? def : bool(v)
}

/** One of the numbers 0, 1, ..., max of an option; anything else is #VALUE!. */
export function option(v: Scalar | undefined, max = 1): number {
  const k = v === undefined || v === null ? 0 : Math.trunc(num(v))
  if (k < 0 || k > max) throw ERR.VALUE
  return k
}

/**
 * Numbers of a function that was an add-in once (GCD, MULTINOMIAL, ...): texts are read as numbers, also those of
 * cells; logicals are #VALUE!; blank cells and arguments left empty do not count.
 */
export function addInNumbers(args: Value[], ctx: Ctx): number[] {
  const out: number[] = []
  for (const a of args)
    if (a !== undefined)
      for (const v of flatten(a, ctx)) {
        if (typeof v === 'boolean') throw ERR.VALUE
        if (v !== null) out.push(num(v))
      }
  return out
}

/** Throw #NUM! for non-finite results. */
export function check(n: number): number {
  if (!isFinite(n) || isNaN(n)) throw ERR.NUM
  return n
}

export function throwIfErr(v: Scalar): void {
  if (isErr(v)) throw v
}

// ---------------------------------------------------------------------------
// Aggregation
// ---------------------------------------------------------------------------

export interface CollectOpts {
  /** A-variants (AVERAGEA, ...): text in refs counts as 0, logicals as 1/0. */
  aMode?: boolean
  /** Skip errors instead of propagating (AGGREGATE options). */
  ignoreErrors?: boolean
  /** Skip rows for which this returns true (hidden / filtered rows for SUBTOTAL & AGGREGATE). */
  skipRow?: (sheetId: string, row: number) => boolean
  /** Skip cells whose formula is SUBTOTAL/AGGREGATE (SUBTOTAL/AGGREGATE). */
  skipSubtotals?: boolean
}

/**
 * Collect numbers following Excel's SUM/AVERAGE rules:
 *  - direct scalar args: numbers, logicals (1/0), numeric text are used; other text -> #VALUE!
 *  - reference/array contents: only numbers (others ignored, unless aMode)
 *  - errors propagate (thrown) unless ignoreErrors
 */
export function collectNumbers(args: Value[], ctx: Ctx, opts: CollectOpts = {}): number[] {
  const out: number[] = []
  for (const a of args) {
    if (a === undefined) continue
    if (a instanceof RefValue && (opts.skipRow || opts.skipSubtotals)) {
      for (const area of a.areas) {
        const cl = ctx.clip(area)
        for (let r = cl.r1; r <= cl.r2; r++) {
          if (opts.skipRow && opts.skipRow(area.sheetId, r)) continue
          for (let c = cl.c1; c <= cl.c2; c++) {
            if (opts.skipSubtotals) {
              const f = ctx.host.getFormula(area.sheetId, r, c)
              if (f && /^\s*(_xlfn\.)?(SUBTOTAL|AGGREGATE)\s*\(/i.test(f)) continue
            }
            const v = ctx.host.readCell(area.sheetId, r, c)
            pushRefValue(v, out, opts)
          }
        }
      }
      continue
    }
    ctx.forEach(a, (v, fromRef) => {
      if (fromRef) pushRefValue(v, out, opts)
      else {
        if (v === null) {
          out.push(0)
          return
        }
        if (errorOf(v)) {
          if (opts.ignoreErrors) return
          throw errorOf(v)
        }
        if (typeof v === 'number') out.push(v)
        else if (typeof v === 'boolean') out.push(v ? 1 : 0)
        else {
          const n = parseNumber(v as string)
          if (n === null) throw ERR.VALUE
          out.push(n)
        }
      }
    })
  }
  return out
}

function pushRefValue(v: Scalar, out: number[], opts: CollectOpts): void {
  if (typeof v === 'number') out.push(v)
  else if (errorOf(v)) {
    if (!opts.ignoreErrors) throw errorOf(v)
  } else if (opts.aMode) {
    if (typeof v === 'boolean') out.push(v ? 1 : 0)
    else if (typeof v === 'string') out.push(0)
  }
}

/** Numbers from a single array-ish argument (refs/arrays: numbers only; errors propagate). */
export function arrayNumbers(v: Value, ctx: Ctx): number[] {
  // an argument left empty is 0
  if (v === null) return [0]
  const out: number[] = []
  ctx.forEach(v, (x, fromRef) => {
    if (isErr(x)) throw x
    if (typeof x === 'number') out.push(x)
    else if (!fromRef) {
      if (typeof x === 'boolean') out.push(x ? 1 : 0)
      else if (typeof x === 'string') {
        const n = parseNumber(x)
        if (n === null) throw ERR.VALUE
        out.push(n)
      }
    }
  })
  return out
}

/** Flatten any value into scalars in row-major order, INCLUDING blanks (for arrays/ranges). */
export function flatten(v: Value, ctx: Ctx): Scalar[] {
  if (v instanceof RefValue) {
    const out: Scalar[] = []
    // A single area is returned as is; several are appended with a loop (spreading a whole
    // column's worth of arguments overflows the stack).
    if (v.areas.length === 1) return ctx.areaMatrix(v.areas[0]).data
    for (const a of v.areas) for (const x of ctx.areaMatrix(a).data) out.push(x)
    return out
  }
  if (v instanceof Matrix) return v.data
  if (v instanceof LambdaValue) throw ERR.CALC
  return [v === MISSING ? null : (v as Scalar)]
}

/** Paired numeric data (CORREL, SLOPE, ...): positions where both are numbers. */
export function pairedNumbers(a: Value, b: Value, ctx: Ctx): [number[], number[]] {
  if (isErr(a)) throw a
  if (isErr(b)) throw b
  const ma = ctx.matrix(a)
  const mb = ctx.matrix(b)
  for (const m of [ma, mb]) if (m.data.length === 1 && (m.data[0] ?? null) === null) throw ERR.VALUE
  if (ma.data.length !== mb.data.length) throw ERR.NA
  const xs: number[] = []
  const ys: number[] = []
  for (let i = 0; i < ma.data.length; i++) {
    const x = ma.data[i]
    const y = mb.data[i]
    if (isErr(x)) throw x
    if (isErr(y)) throw y
    if (typeof x === 'number' && typeof y === 'number') {
      xs.push(x)
      ys.push(y)
    }
  }
  return [xs, ys]
}

// ---------------------------------------------------------------------------
// Criteria (COUNTIF, SUMIFS, DSUM, ...)
// ---------------------------------------------------------------------------

/**
 * A compiled criterion. `idx` is set for equality criteria an engine index can answer (the
 * candidates it returns are a superset of the matches and are verified with the predicate).
 */
export type Predicate = ((v: Scalar) => boolean) & { idx?: CritKey }

const critCache = new Map<string, Predicate>()

function indexed(p: (v: Scalar) => boolean, idx: CritKey): Predicate {
  const q = p as Predicate
  q.idx = idx
  return q
}

/** Compile an Excel criteria value ("&gt;5", "a*", 3, "&lt;&gt;", TRUE ...) into a predicate. */
export function compileCriteria(crit: Scalar): Predicate {
  if (typeof crit === 'object' && crit) {
    // (an error, or a picture in a cell)
    const code = errorText(crit)
    return indexed((v) => typeof v === 'object' && v !== null && errorText(v) === code, { kind: 'key', k: 'e' + code })
  }
  if (typeof crit === 'number') {
    return indexed((v) => (typeof v === 'number' ? numEq(v, crit) : typeof v === 'string' ? numericTextEq(v, crit) : false), { kind: 'num', n: crit })
  }
  if (typeof crit === 'boolean') return indexed((v) => v === crit, { kind: 'key', k: crit ? 'b1' : 'b0' })
  if (crit === null) return compileCriteria(0)
  const cached = critCache.get(crit)
  if (cached) return cached
  const p = buildTextCriteria(crit)
  if (critCache.size > 2000) critCache.clear()
  critCache.set(crit, p)
  return p
}

onRegionChange(() => critCache.clear())

function numericTextEq(v: string, n: number): boolean {
  const x = parseNumber(v)
  return x !== null && numEq(x, n)
}

function buildTextCriteria(crit: string): Predicate {
  let op = '='
  let rest = crit
  const m = /^(<=|>=|<>|<|>|=)/.exec(crit)
  if (m) {
    op = m[1]
    rest = crit.slice(m[1].length)
  }
  if (rest === '') {
    // "" matches empty cells and formulas returning "", "=" only cells that are truly empty, and "<>" all others.
    if (op === '=') return m ? (v) => v === null : (v) => v === null || v === ''
    if (op === '<>') return (v) => v !== null
    return () => false
  }
  const n = parseNumber(rest)
  if (n !== null) {
    switch (op) {
      case '=':
        return indexed((v) => (typeof v === 'number' ? numEq(v, n) : typeof v === 'string' ? numericTextEq(v, n) : false), { kind: 'num', n })
      case '<>':
        // Unlike "=5", "<>5" does not look at the numbers in texts.
        return (v) => !(typeof v === 'number' && numEq(v, n))
      case '<':
        return (v) => typeof v === 'number' && v < n && !numEq(v, n)
      case '>':
        return (v) => typeof v === 'number' && v > n && !numEq(v, n)
      case '<=':
        return (v) => typeof v === 'number' && (v < n || numEq(v, n))
      case '>=':
        return (v) => typeof v === 'number' && (v > n || numEq(v, n))
    }
  }
  const up = rest.toUpperCase()
  if (up === 'TRUE' || up === 'FALSE') {
    const b = up === 'TRUE'
    switch (op) {
      case '=':
        return indexed((v) => v === b, { kind: 'key', k: b ? 'b1' : 'b0' })
      case '<>':
        return (v) => v !== b
      default: {
        const cmp = (v: Scalar) => (typeof v === 'boolean' ? (v === b ? 0 : v ? 1 : -1) : NaN)
        return relational(op, cmp)
      }
    }
  }
  if (up.startsWith('#')) {
    const code = up
    if (op === '=') return indexed((v) => isErr(v) && v.code === code, { kind: 'key', k: 'e' + code })
    if (op === '<>') return (v) => !(isErr(v) && v.code === code)
  }
  const re = wildcardRegex(rest)
  switch (op) {
    case '=':
      if (re) return (v) => typeof v === 'string' && re.test(v)
      return indexed((v) => typeof v === 'string' && v.length === rest.length && v.toLowerCase() === rest.toLowerCase(), {
        kind: 'text',
        s: rest.toLowerCase()
      })
    case '<>':
      if (re) return (v) => !(typeof v === 'string' && re.test(v))
      return (v) => !(typeof v === 'string' && v.toLowerCase() === rest.toLowerCase())
    default:
      return relational(op, (v) => (typeof v === 'string' ? compareText(v, rest) : NaN))
  }
}

function relational(op: string, cmp: (v: Scalar) => number): Predicate {
  switch (op) {
    case '<':
      return (v) => cmp(v) < 0
    case '>':
      return (v) => cmp(v) > 0
    case '<=':
      return (v) => cmp(v) <= 0
    case '>=':
      return (v) => cmp(v) >= 0
  }
  return () => false
}

// ---------------------------------------------------------------------------
// Lookup helpers
// ---------------------------------------------------------------------------

/** Exact-match test used by MATCH(…,0)/VLOOKUP(…,FALSE)/XLOOKUP: wildcards allowed for text when `wild`. */
export function exactMatcher(target: Scalar, wild: boolean): (v: Scalar) => boolean {
  if (typeof target === 'string' && wild) {
    const re = wildcardRegex(target)
    if (re) return (v) => typeof v === 'string' && re.test(v)
  }
  if (target === null) return (v) => v === null || v === ''
  return (v) => lookupEquals(v, target)
}

/** Ordering for approximate lookups: compare only same-type values; returns NaN when types differ. */
export function lookupCompare(a: Scalar, b: Scalar): number {
  if (typeof a === 'number' && typeof b === 'number') return numEq(a, b) ? 0 : a < b ? -1 : 1
  if (typeof a === 'string' && typeof b === 'string') return compareText(a, b)
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b ? 0 : a ? 1 : -1
  return NaN
}

/**
 * Excel-style binary search for approximate match in ascending data:
 * the largest index whose value <= target (same type). -1 if none.
 */
export function approxSearchAsc(values: Scalar[] | { length: number; get(i: number): Scalar }, target: Scalar): number {
  const at = Array.isArray(values) ? (i: number) => values[i] : (i: number) => values.get(i)
  let lo = 0
  let hi = values.length - 1
  let best = -1
  while (lo <= hi) {
    let mid = (lo + hi) >> 1
    // skip values of a different type (Excel ignores them while bisecting)
    let probe = mid
    while (probe <= hi && isNaN(lookupCompare(at(probe), target))) probe++
    if (probe > hi) {
      hi = mid - 1
      continue
    }
    mid = probe
    const c = lookupCompare(at(mid), target)
    if (c <= 0) {
      best = mid
      lo = mid + 1
    } else hi = mid - 1
  }
  return best
}

/** MATCH type -1: goes from the start as long as the values are not smaller, up to the first that is equal. */
export function searchDesc(values: { length: number; get(i: number): Scalar }, target: Scalar): number {
  let best = -1
  for (let i = 0; i < values.length; i++) {
    const c = lookupCompare(values.get(i), target)
    if (isNaN(c)) continue
    if (c < 0) break
    best = i
    if (c === 0) break
  }
  return best
}

// ---------------------------------------------------------------------------
// Misc
// ---------------------------------------------------------------------------

/** A value per cell of an area: one value, or an array. */
export function perCell(a: Area, f: (row: number, col: number) => Scalar): Scalar | Matrix {
  if (a.r1 === a.r2 && a.c1 === a.c2) return f(a.r1, a.c1)
  return Matrix.build(a.r2 - a.r1 + 1, a.c2 - a.c1 + 1, (r, c) => f(a.r1 + r, a.c1 + c))
}

/** N and T: of a range the first cell counts, of an array every element. */
export function firstOrEach(v: Value, ctx: Ctx, f: (x: Scalar) => Scalar): Scalar | Matrix {
  return v instanceof Matrix && v.data.length > 1 ? v.map(f) : f(ctx.firstScalar(v))
}

/** "Sheet1" or "[Book1]Sheet1" as it is written before the "!" (the brackets alone need no quotes). */
export function sheetPrefix(name: string): string {
  const plain = /^\[[\w.]+\][\w.]+$/.test(name) && quoteSheetName(name.slice(name.indexOf(']') + 1))[0] !== "'"
  return plain ? name : quoteSheetName(name)
}

/** Dimensions of a value as Excel sees them (references use their full size). */
export function dims(v: Value, ctx: Ctx): { rows: number; cols: number } {
  if (v instanceof RefValue) {
    const a = v.areas[0]
    return { rows: a.r2 - a.r1 + 1, cols: a.c2 - a.c1 + 1 }
  }
  if (v instanceof Matrix) return { rows: v.rows, cols: v.cols }
  void ctx
  return { rows: 1, cols: 1 }
}

export function asError(v: unknown): ErrorValue | null {
  return isErr(v) ? v : null
}

/** Sum with Kahan compensation (keeps long sums stable). */
export function ksum(xs: number[]): number {
  let s = 0
  let c = 0
  for (const x of xs) {
    const y = x - c
    const t = s + y
    c = t - s - y
    s = t
  }
  return s
}

export function mean(xs: number[]): number {
  if (!xs.length) throw ERR.DIV0
  return ksum(xs) / xs.length
}

/** Sum of squared deviations. */
export function devsq(xs: number[]): number {
  const m = ksum(xs) / xs.length
  let s = 0
  for (const x of xs) s += (x - m) * (x - m)
  return s
}

export function variance(xs: number[], sample: boolean): number {
  const n = xs.length
  if (n === 0 || (sample && n < 2)) throw ERR.DIV0
  return devsq(xs) / (sample ? n - 1 : n)
}

/** Lambda argument helper: ensure value is a LambdaValue. */
export function lambdaArg(v: Value): LambdaValue {
  if (v instanceof LambdaValue) return v
  if (isErr(v)) throw v
  throw ERR.VALUE
}

/** Treat an argument value as a scalar (multi-cell refs -> #VALUE!). */
export function scalarOf(v: Value, ctx: Ctx): Scalar {
  const s = ctx.scalar(v)
  return s
}

// ---------------------------------------------------------------------------
// Grids & multi-criteria scans (SUMIFS, COUNTIFS, ...)
// ---------------------------------------------------------------------------

/** Positional view of a range or array. `scanRows/Cols` bound the non-blank part of references. */
export interface Grid {
  /** Backing area when the grid is a reference (enables engine lookup caches). */
  area?: Area
  rows: number
  cols: number
  scanRows: number
  scanCols: number
  get(r: number, c: number): Scalar
}

export function toGrid(v: Value, ctx: Ctx): Grid {
  if (v instanceof RefValue) {
    const a = v.single
    if (!a) throw ERR.VALUE
    const host = ctx.host
    const b = host.bounds(a.sheetId)
    const rows = a.r2 - a.r1 + 1
    const cols = a.c2 - a.c1 + 1
    const sr = Math.max(0, Math.min(rows, b.maxRow - a.r1 + 1))
    const sc = Math.max(0, Math.min(cols, b.maxCol - a.c1 + 1))
    // large scans read a cached snapshot when the engine offers one (the same values)
    let snap: Scalar[] | null | undefined = host.gridValues && sr * sc >= 64 ? undefined : null
    return {
      area: a,
      rows,
      cols,
      scanRows: sr,
      scanCols: sc,
      get: (r, c) => {
        if (snap !== null && r < sr && c < sc) {
          if (snap === undefined) snap = host.gridValues!(a, sr, sc)
          if (snap !== null) return snap[r * sc + c]
        }
        return host.readCell(a.sheetId, a.r1 + r, a.c1 + c)
      }
    }
  }
  const m = ctx.matrix(v)
  return { rows: m.rows, cols: m.cols, scanRows: m.rows, scanCols: m.cols, get: (r, c) => m.get(r, c) }
}

/**
 * Memo key of a criteria aggregate (SUMIF, COUNTIFS, AVERAGEIF, MAXIFS, ...): the function name
 * and its criteria values as a typed, length-prefixed tuple, so no two different argument lists
 * share a key whatever their text contains ("x|sy" + "z" vs "x" + "y|sz").
 */
export function criteriaMemoKey(name: string, crits: readonly Scalar[]): string {
  let k = name + '#' + crits.length
  for (const v of crits) {
    let tag: string
    let body: string
    switch (typeof v) {
      case 'number':
        tag = 'n'
        body = Object.is(v, -0) ? '-0' : String(v)
        break
      case 'string':
        tag = 's'
        body = v
        break
      case 'boolean':
        tag = 'b'
        body = v ? '1' : '0'
        break
      default:
        tag = v === null ? 'z' : 'e'
        body = v === null ? '' : (v as ErrorValue).code
    }
    k += '|' + tag + body.length + ':' + body
  }
  return k
}

/**
 * A criteria aggregate (SUMIF, COUNTIFS, ...) over reference grids, memoised by the engine until
 * any of the ranges changes (each distinct criteria value is computed once per edit).
 */
export function memoGrids(ctx: Ctx, grids: Grid[], key: string, compute: () => number): number {
  const host = ctx.host
  if (!host.memoResult) return compute()
  const areas: Area[] = []
  for (const g of grids) {
    if (!g.area) return compute()
    areas.push(g.area)
  }
  const r = host.memoResult(areas, key, compute)
  if (isErr(r)) throw r
  return r
}

/** A grid of the same size as `like`, anchored at the top-left of `v` (SUMIF's sum_range resizing). */
export function resizedGrid(v: Value, like: Grid, ctx: Ctx): Grid {
  if (v instanceof RefValue) {
    const a = v.areas[0]
    const area = { sheetId: a.sheetId, r1: a.r1, c1: a.c1, r2: a.r1 + like.rows - 1, c2: a.c1 + like.cols - 1 }
    if (area.r2 > a.r2 || area.c2 > a.c2) ctx.host.readsBeyond?.(ctx.sheetId, ctx.row, ctx.col)
    return toGrid(new RefValue([area]), ctx)
  }
  const g = toGrid(v, ctx)
  if (g.rows !== like.rows || g.cols !== like.cols) throw ERR.VALUE
  return g
}

/**
 * Visit every position where all (grid, predicate) pairs match. Positions
 * beyond every grid's used area are blank everywhere: they are not visited,
 * but counted in the returned number when all predicates accept blanks.
 */
export function scanCriteria(pairs: [Grid, Predicate][], visit: (r: number, c: number) => void, ctx?: Ctx): number {
  const g0 = pairs[0][0]
  for (const [g] of pairs) if (g.rows !== g0.rows || g.cols !== g0.cols) throw ERR.VALUE
  let sr = 0
  let sc = 0
  for (const [g] of pairs) {
    sr = Math.max(sr, g.scanRows)
    sc = Math.max(sc, g.scanCols)
  }
  const p0 = pairs[0][1]
  const host = ctx?.host
  if (p0.idx && g0.area && host?.criteriaCandidates && g0.scanRows * g0.scanCols >= 32) {
    // Indexed: only the positions whose first-criteria value can match (same row-major order;
    // cells beyond g0's used area are blank, which an equality criterion never matches).
    const cand = host.criteriaCandidates(g0.area, g0.scanRows, g0.scanCols, p0.idx)
    const width = g0.cols
    const n = pairs.length
    for (let i = 0; i < cand.length; i++) {
      const pos = cand[i]
      const r = Math.floor(pos / width)
      const c = pos - r * width
      if (!p0(g0.get(r, c))) continue
      let ok = true
      for (let j = 1; j < n; j++) {
        const [g, p] = pairs[j]
        if (!p(g.get(r, c))) {
          ok = false
          break
        }
      }
      if (ok) visit(r, c)
    }
  } else {
    for (let r = 0; r < sr; r++) {
      for (let c = 0; c < sc; c++) {
        let ok = true
        for (const [g, p] of pairs) {
          if (!p(g.get(r, c))) {
            ok = false
            break
          }
        }
        if (ok) visit(r, c)
      }
    }
  }
  const blanksOk = pairs.every(([, p]) => p(null))
  return blanksOk ? g0.rows * g0.cols - sr * sc : 0
}

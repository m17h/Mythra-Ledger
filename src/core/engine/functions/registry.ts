/**
 * Function registry. Each category file calls `define(...)` at import time.
 *
 * Parameter kinds (one letter per parameter; the last letter repeats for variadic functions):
 *   v  scalar, lifted over arrays (DA broadcasting); error arguments propagate without calling fn
 *   e  scalar, lifted over arrays; error arguments are passed to fn (ISERROR, IFERROR-like functions)
 *   a  any value as-is: Scalar | Matrix | RefValue | LambdaValue (aggregates, lookups, array functions)
 *   r  reference required (RefValue) — non-references give #VALUE!
 *   o  like v, optional: an argument left empty counts as not supplied (a blank cell stays blank)
 *   b  the same for a
 *   x  scalar of a function that was an add-in once (EDATE, COMPLEX, PRICE, ...): like v, but these take no
 *      logicals and no range of several cells (#VALUE!), and an argument left empty is #N/A
 *   y  the same, optional: left empty it counts as not supplied
 *   z  range or array of such a function: no logical by itself; left empty #N/A, or not supplied where optional
 *   l  lazy: the unevaluated AST node is passed (IF, CHOOSE, LET, ...)
 *
 * Argument conventions inside `fn`:
 *   - an argument that was not supplied at all is `undefined` (args array is shorter)
 *   - an argument supplied but left empty (e.g. `ROUND(1.5,)`) arrives as `null` (blank)
 *   - functions may `throw ERR.X` to return an error
 */
import type { Value } from '../values'
import type { Ctx } from '../evaluator'

// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type FnImpl = (args: any[], ctx: Ctx) => Value

export interface FnDef {
  name: string
  category: string
  signature: string
  description: string
  min: number
  max: number
  kinds: string
  fn: FnImpl
  /** Recalculate on every change (NOW, RAND, OFFSET, INDIRECT, ...). */
  volatile?: boolean
  /** Reference arguments are used only for their address (ROW, COLUMN, ...) — no value dependency. */
  refOnly?: boolean
  /** Reads hidden-row state (SUBTOTAL/AGGREGATE). */
  usesHidden?: boolean
  /** Reads the web (WEBSERVICE, IMAGE); see core/online. */
  online?: boolean
}

export interface FnSpec {
  name: string
  sig: string
  desc: string
  kinds?: string
  fn: FnImpl
  volatile?: boolean
  refOnly?: boolean
  usesHidden?: boolean
  online?: boolean
  min?: number
  max?: number
}

const REGISTRY = new Map<string, FnDef>()

/** Derive min/max argument counts from a signature like "SUM(number1, [number2], ...)". */
export function arityFromSignature(sig: string): { min: number; max: number } {
  const open = sig.indexOf('(')
  const close = sig.lastIndexOf(')')
  const inner = sig.slice(open + 1, close).trim()
  if (!inner) return { min: 0, max: 0 }
  let depth = 0
  let min = 0
  let count = 0
  let variadic = false
  let cur = ''
  let curOptional = false
  const flush = () => {
    const p = cur.trim()
    if (p === '...' || p === '…') variadic = true
    else if (p) {
      count++
      if (!curOptional) min++
    }
    cur = ''
    curOptional = depth > 0
  }
  for (const ch of inner) {
    if (ch === '[') {
      depth++
      if (!cur.trim()) curOptional = true
      continue
    }
    if (ch === ']') {
      depth--
      continue
    }
    if (ch === ',') {
      flush()
      continue
    }
    cur += ch
  }
  flush()
  return { min, max: variadic ? 255 : count }
}

export function define(category: string, specs: FnSpec[]): void {
  for (const s of specs) {
    const ar = arityFromSignature(s.sig)
    const def: FnDef = {
      name: s.name,
      category,
      signature: s.sig,
      description: s.desc,
      min: s.min ?? ar.min,
      max: s.max ?? ar.max,
      kinds: s.kinds ?? 'v',
      fn: s.fn,
      volatile: s.volatile,
      refOnly: s.refOnly,
      usesHidden: s.usesHidden,
      online: s.online
    }
    REGISTRY.set(s.name.toUpperCase(), def)
  }
}

/** Register an alternative name for an existing function (e.g. legacy STDEV -> STDEV.S semantics). */
export function alias(name: string, target: string, desc?: string, sig?: string): void {
  const t = REGISTRY.get(target)
  if (!t) throw new Error(`alias target ${target} missing`)
  REGISTRY.set(name, { ...t, name, signature: sig ?? t.signature.replace(target, name), description: desc ?? t.description })
}

export function getFunction(name: string): FnDef | undefined {
  return REGISTRY.get(name)
}

export function allFunctions(): FnDef[] {
  return [...REGISTRY.values()]
}

/**
 * Kind of argument i. `kinds` is either a plain string whose last letter repeats
 * ("avv"), or a prefix followed by a repeating group in parentheses ("a(av)").
 */
export function kindAt(def: FnDef, i: number): string {
  const k = def.kinds
  const p = k.indexOf('(')
  if (p < 0) return k[i < k.length ? i : k.length - 1]
  if (i < p) return k[i]
  const g = k.slice(p + 1, k.indexOf(')'))
  return g[(i - p) % g.length]
}

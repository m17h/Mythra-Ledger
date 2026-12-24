/**
 * Functions whose answers in v1 are not Excel's. The live core gives Excel's (checked against
 * Excel's own answers in engine/functions-excel.test.ts), so the v1 definitions are corrected here,
 * apart from the live code, and both cores must still agree exactly.
 */
import { getFunction, type FnDef } from '../../reference/v1/core/engine/functions/registry'
import { ERR, Matrix, RefValue, dims, isErr, lookupCompare, type Scalar, type Value } from '../../reference/v1/core/engine/functions/helpers'
import type { Ctx } from '../../reference/v1/core/engine/evaluator'

function correct(name: string, change: (old: FnDef['fn']) => Partial<FnDef>): void {
  const def = getFunction(name)!
  Object.assign(def, change(def.fn))
}

export function correctFunctions(): void {
  // A range of several rows and columns needs both numbers.
  correct('INDEX', (old) => ({
    fn: (args, ctx) => {
      if (args.length === 2 && args[0] instanceof RefValue) {
        const d = dims(args[0], ctx)
        if (d.rows > 1 && d.cols > 1) throw ERR.REF
      }
      return old(args, ctx)
    }
  }))
  // A blank value looks for 0; a table that is one value is no table.
  const table = (v: Value) => {
    if (isErr(v)) throw v
    if (!(v instanceof RefValue || v instanceof Matrix)) throw typeof v === 'string' ? ERR.VALUE : ERR.NA
  }
  correct('MATCH', (old) => ({
    fn: ([v, arr, t], ctx) => {
      table(arr)
      const d = dims(arr, ctx)
      if (!(typeof t === 'number' && t < 0) || (d.rows > 1 && d.cols > 1)) return old([v ?? 0, arr, t], ctx)
      // Type -1 goes from the start, up to the first equal value or as long as they are not smaller.
      let at = 0
      for (const [i, x] of ctx.matrix(arr).data.entries()) {
        const c = lookupCompare(x, v ?? 0)
        if (isNaN(c)) continue
        if (c < 0) break
        at = i + 1
        if (c === 0) break
      }
      return at || ERR.NA
    }
  }))
  // Whether the value is found is looked at before the column.
  correct('VLOOKUP', (old) => ({
    fn: ([v, arr, col, exact], ctx) => {
      table(arr)
      const found = old([v ?? 0, arr, 1, exact], ctx)
      return typeof col === 'number' && col >= 1 && col < 2 ? found : old([v ?? 0, arr, col, exact], ctx)
    }
  }))
  // An error as the criterion counts the cells with this error; a blank cell is 0.
  const criterion = (old: FnDef['fn']) => ([range, crit, ...rest]: Value[], ctx: Ctx) => old([range, crit ?? 0, ...rest], ctx)
  correct('SUMIF', (old) => ({ kinds: 'aea', fn: criterion(old) }))
  correct('COUNTIF', (old) => ({ kinds: 'ae', fn: criterion(old) }))
  // Texts that are no logical value do not count.
  correct('AND', (old) => ({ fn: (args, ctx) => old(args.filter((a) => typeof a !== 'string' || /^(true|false)$/i.test(a)), ctx) }))
  // An error in an array comes before a size that does not fit.
  const errorsFirst = (args: Value[], ctx: Ctx) => {
    for (const a of args) if (isErr(a)) throw a
    for (const a of args) for (const v of ctx.matrix(a).data) if (isErr(v)) throw v
  }
  correct('SUMPRODUCT', (old) => ({ fn: (args, ctx) => (errorsFirst(args, ctx), old(args, ctx)) }))
  correct('FILTER', (old) => ({
    fn: (args, ctx) => {
      for (const a of args.slice(0, 2)) if (isErr(a)) throw a
      return old(args, ctx)
    }
  }))
  correct('XMATCH', (old) => ({ fn: ([v, look, mode, search], ctx) => (vector(look, ctx), typeof search === 'number' && Math.abs(search) === 2 ? halving(v, look, mode, search, ctx) + 1 || ERR.NA : old([v, look, mode, search], ctx)) }))
  correct('XLOOKUP', (old) => ({
    fn: ([v, look, give, none, mode, search], ctx) => {
      vector(look, ctx)
      if (isErr(give)) throw give
      if (typeof search !== 'number' || Math.abs(search) !== 2) return old([v, look, give, none, mode, search], ctx)
      // looked up as the number of the row or column
      const d = dims(look, ctx)
      return old([halving(v, look, mode, search, ctx), Matrix.build(d.rows, d.cols, (r, c) => r + c), give, none], ctx)
    }
  }))
}

/** XLOOKUP and XMATCH look in one row or column. */
function vector(v: Value, ctx: Ctx): void {
  if (isErr(v)) throw v
  const d = dims(v, ctx)
  if (d.rows > 1 && d.cols > 1) throw ERR.VALUE
}

/** Search modes 2 and -2: halves [lo, hi); of equal neighbours the first (mode -2: the last); -1 when not found. */
function halving(target: Scalar, look: Value, mode: Scalar | undefined, search: number, ctx: Ctx): number {
  if (mode === 2) throw ERR.VALUE // no wildcards
  const values = ctx.matrix(look).data
  const d = dims(look, ctx)
  const at = (i: number) => lookupCompare(i < values.length ? values[i] : null, target)
  let lo = 0
  let hi = Math.min(values.length, d.rows * d.cols)
  let smaller = -1
  let larger = -1
  while (lo < hi) {
    let mid = (lo + hi) >> 1
    const c = at(mid)
    if (c === 0) {
      const next = search < 0 ? 1 : -1
      while (mid + next >= 0 && mid + next < values.length && at(mid + next) === 0) mid += next
      return mid
    }
    if (c < 0) smaller = mid
    else if (c > 0) larger = mid
    if (search < 0 ? c > 0 : c < 0) lo = mid + 1
    else hi = mid
  }
  return mode === -1 ? smaller : mode === 1 ? larger : -1
}

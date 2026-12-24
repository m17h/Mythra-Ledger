/** Logical functions, including LET / LAMBDA and the lambda helper functions. */
import type { Node } from '../parser'
import type { Ctx } from '../evaluator'
import { broadcast2, Scope } from '../evaluator'
import { compareScalars, toBool } from '../values'
import { define } from './registry'
import { ERR, isErr, LambdaValue, Matrix, MISSING, RefValue, bool, lambdaArg, num, type Scalar, type Value } from './helpers'

/** Evaluate a node to Scalar or Matrix (refs dereferenced). */
function operandOf(v: Value, ctx: Ctx): Scalar | Matrix {
  if (v instanceof RefValue) {
    if (v.isCell) return ctx.scalar(v)
    return ctx.matrix(v)
  }
  if (v instanceof Matrix) return v.rows === 1 && v.cols === 1 ? v.data[0] : v
  if (v instanceof LambdaValue) return ERR.CALC
  if (v === MISSING) return null
  return v as Scalar
}

function condOf(v: Scalar): boolean | Scalar {
  if (isErr(v)) return v
  const b = toBool(v)
  return b
}

function evalArg(node: Node | undefined, ctx: Ctx): Value {
  if (!node) return MISSING
  return ctx.eval(node)
}

/** Collect logicals for AND/OR/XOR. Returns null when no logical values were found. */
function logicals(args: Value[], ctx: Ctx): boolean[] {
  const out: boolean[] = []
  for (const a of args) {
    ctx.forEach(a, (v, fromRef) => {
      if (isErr(v)) throw v
      if (typeof v === 'boolean') out.push(v)
      else if (typeof v === 'number') out.push(v !== 0)
      else if (!fromRef) {
        if (v === null) out.push(false)
        else {
          // Other texts do not count (AND("abc",TRUE) is TRUE).
          const b = toBool(v)
          if (!isErr(b)) out.push(b)
        }
      }
    })
  }
  if (!out.length) throw ERR.VALUE
  return out
}

function letName(node: Node): string {
  if (node.type !== 'name' || node.sheet !== undefined) throw ERR.VALUE
  return node.upper
}

define('Logical', [
  {
    name: 'IF',
    sig: 'IF(logical_test, [value_if_true], [value_if_false])',
    desc: 'Checks whether a condition is met, and returns one value if TRUE, and another value if FALSE.',
    kinds: 'l',
    min: 2,
    fn: (args: Node[], ctx) => {
      const c = operandOf(ctx.eval(args[0]), ctx)
      if (c instanceof Matrix) {
        const t = args.length > 1 ? operandOf(evalArg(args[1], ctx), ctx) : true
        const f = args.length > 2 ? operandOf(evalArg(args[2], ctx), ctx) : false
        const tf = broadcast2(c, t, (cv, tv) => {
          const b = condOf(cv)
          if (isErr(b)) return b as Scalar
          return b ? tv : '\u0000F'
        })
        return broadcast2(tf, f, (x, fv) => (x === '\u0000F' ? fv : x))
      }
      const b = condOf(c)
      if (isErr(b)) return b as Scalar
      if (b) return args.length > 1 ? evalArg(args[1], ctx) : true
      return args.length > 2 ? evalArg(args[2], ctx) : false
    }
  },
  {
    name: 'IFS',
    sig: 'IFS(logical_test1, value_if_true1, [logical_test2, value_if_true2], ...)',
    desc: 'Checks whether one or more conditions are met and returns a value corresponding to the first TRUE condition.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      if (args.length % 2 !== 0) return ERR.NA
      for (let i = 0; i < args.length; i += 2) {
        const c = operandOf(ctx.eval(args[i]), ctx)
        if (c instanceof Matrix) {
          // array mode: evaluate everything and select element-wise
          const conds: (Scalar | Matrix)[] = [c]
          const vals: (Scalar | Matrix)[] = [operandOf(ctx.eval(args[i + 1]), ctx)]
          for (let j = i + 2; j < args.length; j += 2) {
            conds.push(operandOf(ctx.eval(args[j]), ctx))
            vals.push(operandOf(ctx.eval(args[j + 1]), ctx))
          }
          let R = 1
          let C = 1
          for (const x of [...conds, ...vals]) if (x instanceof Matrix) ((R = Math.max(R, x.rows)), (C = Math.max(C, x.cols)))
          const at = (x: Scalar | Matrix, r: number, cc: number): Scalar =>
            x instanceof Matrix ? (x.get(x.rows === 1 ? 0 : r, x.cols === 1 ? 0 : cc) ?? ERR.NA) : x
          return Matrix.build(R, C, (r, cc) => {
            for (let k = 0; k < conds.length; k++) {
              const b = condOf(at(conds[k], r, cc))
              if (isErr(b)) return b as Scalar
              if (b) return at(vals[k], r, cc)
            }
            return ERR.NA
          })
        }
        const b = condOf(c)
        if (isErr(b)) return b as Scalar
        if (b) return ctx.eval(args[i + 1])
      }
      return ERR.NA
    }
  },
  {
    name: 'IFERROR',
    sig: 'IFERROR(value, value_if_error)',
    desc: 'Returns value_if_error if expression is an error and the value of the expression itself otherwise.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      const v = ctx.eval(args[0])
      const o = operandOf(v, ctx)
      if (o instanceof Matrix) {
        if (!o.data.some(isErr)) return o
        const alt = operandOf(evalArg(args[1], ctx), ctx)
        return broadcast2(o, alt, (x, y) => (isErr(x) ? (y === null ? 0 : y) : x))
      }
      if (isErr(o)) {
        const alt = evalArg(args[1], ctx)
        return alt === MISSING ? 0 : alt
      }
      return v instanceof RefValue ? v : o
    }
  },
  {
    name: 'IFNA',
    sig: 'IFNA(value, value_if_na)',
    desc: 'Returns the value you specify if the expression resolves to #N/A, otherwise returns the result of the expression.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      const v = ctx.eval(args[0])
      const o = operandOf(v, ctx)
      const isNA = (x: Scalar) => isErr(x) && x.code === '#N/A'
      if (o instanceof Matrix) {
        if (!o.data.some(isNA)) return o
        const alt = operandOf(evalArg(args[1], ctx), ctx)
        return broadcast2(o, alt, (x, y) => (isNA(x) ? (y === null ? 0 : y) : x))
      }
      if (isNA(o)) {
        const alt = evalArg(args[1], ctx)
        return alt === MISSING ? 0 : alt
      }
      return v instanceof RefValue ? v : o
    }
  },
  {
    name: 'AND',
    sig: 'AND(logical1, [logical2], ...)',
    desc: 'Checks whether all arguments are TRUE, and returns TRUE if all arguments are TRUE.',
    kinds: 'a',
    fn: (args, ctx) => logicals(args, ctx).every((x) => x)
  },
  {
    name: 'OR',
    sig: 'OR(logical1, [logical2], ...)',
    desc: 'Checks whether any of the arguments are TRUE, and returns TRUE or FALSE. Returns FALSE only if all arguments are FALSE.',
    kinds: 'a',
    fn: (args, ctx) => logicals(args, ctx).some((x) => x)
  },
  {
    name: 'XOR',
    sig: 'XOR(logical1, [logical2], ...)',
    desc: 'Returns a logical Exclusive Or of all arguments.',
    kinds: 'a',
    fn: (args, ctx) => logicals(args, ctx).filter((x) => x).length % 2 === 1
  },
  {
    name: 'NOT',
    sig: 'NOT(logical)',
    desc: 'Changes FALSE to TRUE, or TRUE to FALSE.',
    fn: ([x]) => !bool(x)
  },
  { name: 'TRUE', sig: 'TRUE()', desc: 'Returns the logical value TRUE.', fn: () => true },
  { name: 'FALSE', sig: 'FALSE()', desc: 'Returns the logical value FALSE.', fn: () => false },
  {
    name: 'SWITCH',
    sig: 'SWITCH(expression, value1, result1, [default_or_value2, result2], ...)',
    desc: 'Evaluates an expression against a list of values and returns the result corresponding to the first matching value. If there is no match, an optional default value is returned.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      const e = operandOf(ctx.eval(args[0]), ctx)
      const pairs = Math.floor((args.length - 1) / 2)
      const hasDefault = (args.length - 1) % 2 === 1
      const byElement = (): Matrix => {
        const vals: (Scalar | Matrix)[] = []
        const res: (Scalar | Matrix)[] = []
        for (let i = 0; i < pairs; i++) {
          vals.push(operandOf(ctx.eval(args[1 + 2 * i]), ctx))
          res.push(operandOf(ctx.eval(args[2 + 2 * i]), ctx))
        }
        const def = hasDefault ? operandOf(ctx.eval(args[args.length - 1]), ctx) : ERR.NA
        const at = (x: Scalar | Matrix, r: number, c: number): Scalar => (x instanceof Matrix ? x.get(x.rows === 1 ? 0 : r, x.cols === 1 ? 0 : c) ?? ERR.NA : x)
        const all = [e, ...vals]
        const size = (of: 'rows' | 'cols') => Math.max(...all.map((x) => (x instanceof Matrix ? x[of] : 1)))
        return Matrix.build(size('rows'), size('cols'), (r, c) => {
          const x = at(e, r, c)
          if (isErr(x)) return x
          for (let i = 0; i < pairs; i++) {
            const v = at(vals[i], r, c)
            if (!isErr(v) && compareScalars(x, v) === 0 && typeof x === typeof v) return at(res[i], r, c)
          }
          return at(def, r, c)
        })
      }
      if (e instanceof Matrix) return byElement()
      if (isErr(e)) return e
      for (let i = 0; i < pairs; i++) {
        const v = operandOf(ctx.eval(args[1 + 2 * i]), ctx)
        if (v instanceof Matrix) return byElement()
        if (isErr(v)) return v
        const same = typeof e === typeof v || e === null || v === null
        if (same && compareScalars(e, v) === 0) return ctx.eval(args[2 + 2 * i])
      }
      if (hasDefault) return ctx.eval(args[args.length - 1])
      return ERR.NA
    }
  },
  {
    name: 'LET',
    sig: 'LET(name1, name_value1, calculation_or_name2, [name_value2, calculation_or_name3], ...)',
    desc: 'Assigns calculation results to names. Useful for storing intermediate calculations and values by defining names inside a formula.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      if (args.length < 3 || args.length % 2 === 0) return ERR.VALUE
      const scope = new Scope(ctx.scope)
      let c = ctx.withScope(scope)
      for (let i = 0; i < args.length - 1; i += 2) {
        const name = letName(args[i])
        const v = c.eval(args[i + 1])
        scope.set(name, v)
        c = ctx.withScope(scope)
      }
      return c.eval(args[args.length - 1])
    }
  },
  {
    name: 'LAMBDA',
    sig: 'LAMBDA([parameter1, parameter2, ...], calculation)',
    desc: 'Creates a function value, which can be called within formulas.',
    kinds: 'l',
    min: 1,
    max: 254,
    fn: (args: Node[], ctx) => {
      const params = args.slice(0, -1).map(letName)
      if (new Set(params).size !== params.length) return ERR.VALUE
      return new LambdaValue(params, args[args.length - 1], ctx.scope)
    }
  },
  {
    name: 'ISOMITTED',
    sig: 'ISOMITTED(argument)',
    desc: 'Checks whether the value in a LAMBDA is missing and returns TRUE or FALSE.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      const a = args[0]
      if (a.type === 'missing') return true
      if (a.type !== 'name') return false
      return ctx.scope?.get(a.upper) === MISSING
    }
  },
  {
    name: 'MAP',
    sig: 'MAP(array, [array2], ..., lambda)',
    desc: 'Returns an array formed by mapping each value in the array(s) to a new value by applying a LAMBDA to create a new value.',
    kinds: 'b',
    min: 2,
    max: 254,
    fn: (args: Value[], ctx) => {
      const lam = lambdaArg(args[args.length - 1])
      if (args.some((a) => a === undefined)) return ERR.VALUE
      const arrays = args.slice(0, -1).map((a, i) => {
        if (i > 0 && !(a instanceof RefValue || a instanceof Matrix)) throw ERR.VALUE
        if (isErr(a)) throw a
        return ctx.matrix(a)
      })
      let R = 1
      let C = 1
      for (const m of arrays) ((R = Math.max(R, m.rows)), (C = Math.max(C, m.cols)))
      return Matrix.build(R, C, (r, c) => {
        if (arrays.some((m) => r >= m.rows || c >= m.cols)) return ERR.NA
        const vals: Value[] = arrays.map((m) => m.get(r, c))
        return lambdaScalar(ctx.callLambda(lam, vals), ctx)
      })
    }
  },
  {
    name: 'REDUCE',
    sig: 'REDUCE([initial_value], array, lambda)',
    desc: 'Reduces an array to an accumulated value by applying a LAMBDA to each value and returning the total value in the accumulator.',
    kinds: 'aba',
    min: 3,
    fn: ([init, arr, fn]: Value[], ctx) => {
      if (arr === undefined) return ERR.VALUE
      const lam = lambdaArg(fn)
      let acc: Value = init === null || init === undefined ? 0 : init
      const m = ctx.matrix(arr)
      for (const v of m.data) {
        acc = ctx.callLambda(lam, [acc, v])
        if (acc instanceof RefValue && acc.isCell) acc = ctx.scalar(acc)
      }
      return acc
    }
  },
  {
    name: 'SCAN',
    sig: 'SCAN([initial_value], array, lambda)',
    desc: 'Scans an array by applying a LAMBDA to each value and returns an array that has each intermediate value.',
    kinds: 'aba',
    min: 3,
    fn: ([init, arr, fn]: Value[], ctx) => {
      if (arr === undefined) return ERR.VALUE
      const lam = lambdaArg(fn)
      if (isErr(arr)) return arr
      let acc: Value = init === null || init === undefined ? 0 : init
      const m = ctx.matrix(arr)
      const out: Scalar[] = []
      for (const v of m.data) {
        acc = ctx.callLambda(lam, [acc, v])
        const s = lambdaScalar(acc, ctx)
        acc = s
        out.push(s)
      }
      return new Matrix(m.rows, m.cols, out)
    }
  },
  {
    name: 'BYROW',
    sig: 'BYROW(array, lambda)',
    desc: 'Applies a LAMBDA to each row and returns an array of the results.',
    kinds: 'ba',
    fn: ([arr, fn]: Value[], ctx) => {
      if (arr === undefined) return ERR.VALUE
      if (fn === undefined) return ERR.CALC
      const lam = lambdaArg(fn)
      const m = ctx.matrix(arr)
      return Matrix.col(Array.from({ length: m.rows }, (_, r) => lambdaScalar(ctx.callLambda(lam, [Matrix.row(m.rowAt(r))]), ctx)))
    }
  },
  {
    name: 'BYCOL',
    sig: 'BYCOL(array, lambda)',
    desc: 'Applies a LAMBDA to each column and returns an array of the results.',
    kinds: 'ba',
    fn: ([arr, fn]: Value[], ctx) => {
      if (arr === undefined) return ERR.VALUE
      if (fn === undefined) return ERR.CALC
      const lam = lambdaArg(fn)
      const m = ctx.matrix(arr)
      return Matrix.row(Array.from({ length: m.cols }, (_, c) => lambdaScalar(ctx.callLambda(lam, [Matrix.col(m.colAt(c))]), ctx)))
    }
  },
  {
    name: 'MAKEARRAY',
    sig: 'MAKEARRAY(rows, columns, lambda)',
    desc: 'Returns a calculated array of a specified row and column size, by applying a LAMBDA.',
    kinds: 'vva',
    fn: ([rows, cols, fn], ctx) => {
      const lam = lambdaArg(fn)
      const R = Math.trunc(num(rows))
      const C = Math.trunc(num(cols))
      if (R < 1 || C < 1) return ERR.VALUE
      return Matrix.build(R, C, (r, c) => lambdaScalar(ctx.callLambda(lam, [r + 1, c + 1]), ctx))
    }
  }
])

/** A lambda result used as an array element must be a single value; an array makes the whole result #CALC!. */
function lambdaScalar(v: Value, ctx: Ctx): Scalar {
  if (v instanceof RefValue ? !v.isCell : v instanceof Matrix && v.data.length !== 1) throw ERR.CALC
  if (v instanceof RefValue) return ctx.scalar(v)
  if (v instanceof Matrix) return v.data[0]
  if (v instanceof LambdaValue) return ERR.CALC
  if (v === MISSING) return 0
  return v === null ? 0 : (v as Scalar)
}

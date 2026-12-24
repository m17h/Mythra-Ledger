/** Dynamic-array functions (FILTER, SORT, UNIQUE, TAKE, VSTACK, ...). */
import type { Ctx } from '../evaluator'
import { compareText, toBool } from '../values'
import { define } from './registry'
import { ERR, isErr, Matrix, RefValue, boolOr, dims, intOr, num, option, type Scalar, type Value } from './helpers'

const C = 'Lookup & Reference'

function truthy(v: Scalar): boolean {
  if (isErr(v)) throw v
  if (v === null) return false
  const b = toBool(v)
  if (isErr(b)) throw b
  return b
}

/** The array of a function here; it cannot be left out, and an error by itself is the result. */
function arrayArg(v: Value | undefined, ctx: Ctx): Matrix {
  if (v === undefined) throw ERR.VALUE
  if (isErr(v)) throw v
  return ctx.matrix(v)
}

/** Sort order used by SORT/SORTBY: numbers < text < logicals < errors; blanks are kept out (they are always last). */
function sortCompare(a: Scalar, b: Scalar): number {
  const rank = (v: Scalar) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3)
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number') return a - (b as number)
  if (typeof a === 'string') return compareText(a, b as string)
  if (typeof a === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0)
  return 0
}

function keyOf(v: Scalar): string {
  if (typeof v === 'string') return 's:' + v.toLowerCase()
  if (typeof v === 'number') return 'n:' + v
  if (typeof v === 'boolean') return 'b:' + v
  if (v === null) return 'z'
  return 'e:' + v.code
}

function rowsOf(m: Matrix): Scalar[][] {
  return m.toRows()
}

function pickIndex(i: number, n: number): number {
  const k = Math.trunc(i)
  if (k === 0 || Math.abs(k) > n) throw ERR.VALUE
  return k > 0 ? k - 1 : n + k
}

function stack(arrays: Matrix[], vertical: boolean): Matrix {
  if (vertical) {
    const width = Math.max(...arrays.map((m) => m.cols))
    const rows: Scalar[][] = []
    for (const m of arrays) for (let r = 0; r < m.rows; r++) rows.push(Array.from({ length: width }, (_, c) => (c < m.cols ? m.get(r, c) : ERR.NA)))
    return Matrix.fromRows(rows)
  }
  const height = Math.max(...arrays.map((m) => m.rows))
  const cols = arrays.reduce((s, m) => s + m.cols, 0)
  return Matrix.build(height, cols, (r, c) => {
    let off = c
    for (const m of arrays) {
      if (off < m.cols) return r < m.rows ? m.get(r, off) : ERR.NA
      off -= m.cols
    }
    return ERR.NA
  })
}

function toLine(m: Matrix, ignore: number, byCol: boolean): Scalar[] {
  const out: Scalar[] = []
  const push = (v: Scalar) => {
    if ((ignore === 1 || ignore === 3) && v === null) return
    if ((ignore === 2 || ignore === 3) && isErr(v)) return
    out.push(v)
  }
  if (byCol) for (let c = 0; c < m.cols; c++) for (let r = 0; r < m.rows; r++) push(m.get(r, c))
  else for (const v of m.data) push(v)
  return out
}

function sortRows(rows: Scalar[][], keys: { values: Scalar[]; order: number }[]): number[] {
  const idx = rows.map((_, i) => i)
  idx.sort((x, y) => {
    for (const k of keys) {
      const p = k.values[x]
      const q = k.values[y]
      if (p === null || q === null) {
        if (p === q) continue
        return p === null ? 1 : -1
      }
      const c = sortCompare(p, q)
      if (c !== 0) return k.order < 0 ? -c : c
    }
    return x - y
  })
  return idx
}

function sizeOf(v: Value | undefined, ctx: Ctx): { rows: number; cols: number } {
  if (v === undefined) throw ERR.VALUE
  if (isErr(v)) throw v
  return dims(v, ctx)
}

/** Part of an array; of a range it is a range. */
function part(v: Value, r0: number, c0: number, rows: number, cols: number, ctx: Ctx): Value {
  if (v instanceof RefValue) {
    const a = v.areas[0]
    return RefValue.area(a.sheetId, a.r1 + r0, a.c1 + c0, a.r1 + r0 + rows - 1, a.c1 + c0 + cols - 1)
  }
  const m = ctx.matrix(v)
  return Matrix.build(rows, cols, (i, j) => m.get(r0 + i, c0 + j))
}

function vectorValues(v: Value, ctx: Ctx): Scalar[] {
  return ctx.matrix(v).data
}

define(C, [
  {
    name: 'FILTER',
    sig: 'FILTER(array, include, [if_empty])',
    desc: 'Filters a range or array based on criteria you define.',
    kinds: 'b',
    fn: ([a, inc, ifEmpty], ctx) => {
      const m = arrayArg(a, ctx)
      const f = arrayArg(inc, ctx)
      let out: Matrix | null = null
      if (f.cols === 1 && f.rows === m.rows && !(f.rows === 1 && m.rows === 1 && m.cols > 1)) {
        const keep: number[] = []
        for (let r = 0; r < m.rows; r++) if (truthy(f.get(r, 0))) keep.push(r)
        if (keep.length) out = Matrix.build(keep.length, m.cols, (r, c) => m.get(keep[r], c))
      } else if (f.rows === 1 && f.cols === m.cols) {
        const keep: number[] = []
        for (let c = 0; c < m.cols; c++) if (truthy(f.get(0, c))) keep.push(c)
        if (keep.length) out = Matrix.build(m.rows, keep.length, (r, c) => m.get(r, keep[c]))
      } else throw ERR.VALUE
      if (out) return out
      if (ifEmpty !== undefined) return ifEmpty
      throw ERR.CALC
    }
  },
  {
    name: 'SORT',
    sig: 'SORT(array, [sort_index], [sort_order], [by_col])',
    desc: 'Sorts a range or array.',
    kinds: 'aaav',
    fn: ([a, si, so, bc], ctx) => {
      let m = ctx.matrix(a)
      const byCol = boolOr(bc, false)
      if (byCol) m = m.transpose()
      const indices = si === undefined || si === null ? [1] : vectorValues(si, ctx).map((x) => Math.trunc(num(x)))
      const orders = so === undefined || so === null ? [1] : vectorValues(so, ctx).map((x) => Math.trunc(num(x)))
      if (orders.some((o) => o !== 1 && o !== -1)) throw ERR.VALUE
      const rows = rowsOf(m)
      const keys = indices.map((ix, k) => {
        if (ix < 1 || ix > m.cols) throw ERR.VALUE
        const order = orders[Math.min(k, orders.length - 1)]
        return { values: rows.map((r) => r[ix - 1]), order }
      })
      const idx = sortRows(rows, keys)
      const out = Matrix.fromRows(idx.map((i) => rows[i]))
      return byCol ? out.transpose() : out
    }
  },
  {
    name: 'SORTBY',
    sig: 'SORTBY(array, by_array1, [sort_order1], [by_array2, sort_order2], ...)',
    desc: 'Sorts a range or array based on the values in a corresponding range or array.',
    kinds: 'b(bo)',
    fn: (args, ctx) => {
      const m = arrayArg(args[0], ctx)
      const keys: { values: Scalar[]; order: number }[] = []
      let byCol: boolean | null = null
      for (let i = 1; i < args.length; i += 2) {
        const b = arrayArg(args[i], ctx)
        const order = intOr(args[i + 1], 1)
        if (order !== 1 && order !== -1) throw ERR.VALUE
        let col: boolean
        if (b.cols === 1 && b.rows === m.rows) col = false
        else if (b.rows === 1 && b.cols === m.cols) col = true
        else throw ERR.VALUE
        if (byCol !== null && byCol !== col) throw ERR.VALUE
        byCol = col
        keys.push({ values: b.data, order })
      }
      const mm = byCol ? m.transpose() : m
      const rows = rowsOf(mm)
      const idx = sortRows(rows, keys)
      const out = Matrix.fromRows(idx.map((i) => rows[i]))
      return byCol ? out.transpose() : out
    }
  },
  {
    name: 'UNIQUE',
    sig: 'UNIQUE(array, [by_col], [exactly_once])',
    desc: 'Returns the unique values from a range or array.',
    kinds: 'avv',
    fn: ([a, bc, eo], ctx) => {
      let m = ctx.matrix(a)
      const byCol = boolOr(bc, false)
      const once = boolOr(eo, false)
      if (byCol) m = m.transpose()
      const rows = rowsOf(m)
      const counts = new Map<string, number>()
      const firstIdx = new Map<string, number>()
      rows.forEach((r, i) => {
        const k = r.map(keyOf).join('\u0001')
        counts.set(k, (counts.get(k) ?? 0) + 1)
        if (!firstIdx.has(k)) firstIdx.set(k, i)
      })
      const keep: Scalar[][] = []
      for (const [k, i] of firstIdx) if (!once || counts.get(k) === 1) keep.push(rows[i])
      if (!keep.length) throw ERR.CALC
      const out = Matrix.fromRows(keep)
      return byCol ? out.transpose() : out
    }
  },
  {
    name: 'CHOOSECOLS',
    sig: 'CHOOSECOLS(array, col_num1, [col_num2], ...)',
    desc: 'Returns the specified columns from an array.',
    kinds: 'ba',
    fn: ([a, ...cols], ctx) => {
      const m = arrayArg(a, ctx)
      const picks = cols.flatMap((c: Value) => vectorValues(c, ctx)).map((c: Scalar) => pickIndex(num(c), m.cols))
      return Matrix.build(m.rows, picks.length, (r, c) => m.get(r, picks[c]))
    }
  },
  {
    name: 'CHOOSEROWS',
    sig: 'CHOOSEROWS(array, row_num1, [row_num2], ...)',
    desc: 'Returns the specified rows from an array.',
    kinds: 'ba',
    fn: ([a, ...rs], ctx) => {
      const m = arrayArg(a, ctx)
      const picks = rs.flatMap((c: Value) => vectorValues(c, ctx)).map((c: Scalar) => pickIndex(num(c), m.rows))
      return Matrix.build(picks.length, m.cols, (r, c) => m.get(picks[r], c))
    }
  },
  {
    name: 'TAKE',
    sig: 'TAKE(array, rows, [columns])',
    desc: 'Returns a specified number of contiguous rows or columns from the start or end of an array.',
    kinds: 'boo',
    fn: ([a, r, c], ctx) => {
      const m = sizeOf(a, ctx)
      const rr = intOr(r, m.rows)
      const cc = intOr(c, m.cols)
      if (rr === 0 || cc === 0) throw ERR.CALC
      const nr = Math.min(Math.abs(rr), m.rows)
      const nc = Math.min(Math.abs(cc), m.cols)
      const r0 = rr > 0 ? 0 : m.rows - nr
      const c0 = cc > 0 ? 0 : m.cols - nc
      return part(a, r0, c0, nr, nc, ctx)
    }
  },
  {
    name: 'DROP',
    sig: 'DROP(array, rows, [columns])',
    desc: 'Excludes a specified number of rows or columns from the start or end of an array.',
    kinds: 'boo',
    fn: ([a, r, c], ctx) => {
      const m = sizeOf(a, ctx)
      const rr = intOr(r, 0)
      const cc = intOr(c, 0)
      const nr = m.rows - Math.abs(rr)
      const nc = m.cols - Math.abs(cc)
      if (nr <= 0 || nc <= 0) throw ERR.CALC
      const r0 = rr > 0 ? rr : 0
      const c0 = cc > 0 ? cc : 0
      return part(a, r0, c0, nr, nc, ctx)
    }
  },
  {
    name: 'VSTACK',
    sig: 'VSTACK(array1, [array2], ...)',
    desc: 'Appends arrays vertically and in sequence to return a larger array.',
    kinds: 'b',
    fn: (args, ctx) => stack(args.map((a: Value) => arrayArg(a, ctx)), true)
  },
  {
    name: 'HSTACK',
    sig: 'HSTACK(array1, [array2], ...)',
    desc: 'Appends arrays horizontally and in sequence to return a larger array.',
    kinds: 'b',
    fn: (args, ctx) => stack(args.map((a: Value) => arrayArg(a, ctx)), false)
  },
  {
    name: 'TOCOL',
    sig: 'TOCOL(array, [ignore], [scan_by_column])',
    desc: 'Returns the array in a single column.',
    kinds: 'bvv',
    fn: ([a, ig, sc], ctx) => {
      const line = toLine(arrayArg(a, ctx), option(ig, 3), boolOr(sc, false))
      if (!line.length) throw ERR.CALC
      return Matrix.col(line)
    }
  },
  {
    name: 'TOROW',
    sig: 'TOROW(array, [ignore], [scan_by_column])',
    desc: 'Returns the array in a single row.',
    kinds: 'bvv',
    fn: ([a, ig, sc], ctx) => {
      const line = toLine(arrayArg(a, ctx), option(ig, 3), boolOr(sc, false))
      if (!line.length) throw ERR.CALC
      return Matrix.row(line)
    }
  },
  {
    name: 'WRAPROWS',
    sig: 'WRAPROWS(vector, wrap_count, [pad_with])',
    desc: 'Wraps the provided row or column of values by rows after a specified number of elements.',
    kinds: 'bvo',
    fn: ([a, w, p], ctx) => {
      const m = arrayArg(a, ctx)
      if (m.rows > 1 && m.cols > 1) throw ERR.VALUE
      if (m.data.length === 1 && m.data[0] === null) throw ERR.VALUE
      if (Math.trunc(num(w)) < 1) throw ERR.NUM
      const n = Math.min(Math.trunc(num(w)), m.data.length)
      const pad: Scalar = p === undefined ? ERR.NA : (p as Scalar)
      const rows = Math.ceil(m.data.length / n)
      return Matrix.build(rows, n, (r, c) => (r * n + c < m.data.length ? m.data[r * n + c] : pad))
    }
  },
  {
    name: 'WRAPCOLS',
    sig: 'WRAPCOLS(vector, wrap_count, [pad_with])',
    desc: 'Wraps the provided row or column of values by columns after a specified number of elements.',
    kinds: 'bvo',
    fn: ([a, w, p], ctx) => {
      const m = arrayArg(a, ctx)
      if (m.rows > 1 && m.cols > 1) throw ERR.VALUE
      if (m.data.length === 1 && m.data[0] === null) throw ERR.VALUE
      if (Math.trunc(num(w)) < 1) throw ERR.NUM
      const n = Math.min(Math.trunc(num(w)), m.data.length)
      const pad: Scalar = p === undefined ? ERR.NA : (p as Scalar)
      const cols = Math.ceil(m.data.length / n)
      return Matrix.build(n, cols, (r, c) => (c * n + r < m.data.length ? m.data[c * n + r] : pad))
    }
  },
  {
    name: 'EXPAND',
    sig: 'EXPAND(array, rows, [columns], [pad_with])',
    desc: 'Expands an array to the specified dimensions.',
    kinds: 'aooa',
    fn: ([a, r, c, p], ctx) => {
      const m = arrayArg(a, ctx)
      const rr = intOr(r, m.rows)
      const cc = intOr(c, m.cols)
      if (rr < m.rows || cc < m.cols) throw ERR.VALUE
      const pad = p === undefined ? ERR.NA : ctx.scalar(p)
      if (p !== undefined && ctx.matrix(p).data.length > 1) throw ERR.VALUE
      return Matrix.build(rr, cc, (i, j) => (i < m.rows && j < m.cols ? m.get(i, j) : pad))
    }
  }
])

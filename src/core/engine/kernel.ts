/**
 * Compiled formula kernels (Wave B step 4).
 *
 * A shape template (shape.ts: one AST per formula shape) is compiled once into a tree of closures
 * that evaluates a formula of that shape directly from its reference positions, without
 * instantiating an AST per formula and without the interpreter's dispatch. Kernels cover the
 * common scalar subset (literals, single-cell and range references on the formula's own sheet,
 * arithmetic / comparison / concatenation operators, unary minus and percent, SUM); anything they
 * do not handle exactly returns FALLBACK and the formula is evaluated by the interpreter instead,
 * so a kernel never changes a result. (No `new Function`: the renderer's CSP forbids it.)
 */
import { MAX_COLS as MAX_COLS_, MAX_ROWS as MAX_ROWS_ } from '../model/address'
import type { EngineHost } from './evaluator'
import { scalarBinary as scalarBinary_ } from './evaluator'
import type { Node } from './parser'
import { ERR as ERR_, errorOf, isErr as isErr_, toNumber as toNumber_, type Scalar } from './values'
import type { CellValue } from '../model/types'

// Hot imports rebound to module-local bindings: under vitest's SSR transform every imported
// binding is a module-namespace getter per access (bench and test timings), bundled builds are
// unaffected.
const MAX_COLS = MAX_COLS_
const MAX_ROWS = MAX_ROWS_
const scalarBinary = scalarBinary_
const ERR = ERR_
const isErr: typeof isErr_ = isErr_
const toNumber = toNumber_

/** Returned by a kernel when the interpreter must evaluate the formula. */
export const FALLBACK: unique symbol = Symbol('fallback')
type Out = Scalar | typeof FALLBACK

/** What a kernel evaluates against: the formula's sheet and its references' positions. */
export interface KEnv {
  host: EngineHost
  sheetId: string
  /** [r1, c1, r2, c2] per reference of the shape, in source order (r1 < 0: #REF!). */
  pos: number[]
  /**
   * Formula groups: the sheet id per reference that points at another sheet (undefined: the
   * formula's own sheet). Group templates are shared between formulas that differ only in sheet
   * prefixes, so a kernel never trusts the template's own sheet names when this is given.
   * Absent (single formulas: templates keep their sheet names): a reference with a sheet name
   * falls back to the interpreter.
   */
  sheets?: (string | undefined)[]
  /**
   * Bulk Kahan sum of a rectangle in row-major order continuing `st` (only when every precedent is
   * already calculated): the first error, or null when added. Absent: per-cell readCell.
   */
  sum?: (r1: number, c1: number, r2: number, c2: number, st: { s: number; comp: number }) => Scalar | null
}

export type Kernel = (e: KEnv) => Out
type K = (e: KEnv) => Out

const kernels = new WeakMap<Node, Kernel | null>()

/** The kernel of a shape template (cached), or null when the template is outside the subset. */
export function kernelOf(t: Node): Kernel | null {
  let k = kernels.get(t)
  if (k !== undefined) return k
  const at = { i: 0 }
  try {
    k = compile(t, at)
  } catch {
    k = null
  }
  kernels.set(t, k)
  return k
}

/** Thrown while compiling: not in the subset. */
const NO = {}

/**
 * Compile `node`; `at.i` counts references in the order shape.instantiate substitutes them
 * (func args, call callee then args, unary/postfix/spill arg, bin left then right, union items).
 */
function compile(node: Node, at: { i: number }): K {
  switch (node.type) {
    case 'num': {
      const v = node.value
      return () => v
    }
    case 'str': {
      const v = node.value
      return () => v
    }
    case 'bool': {
      const v = node.value
      return () => v
    }
    case 'ref': {
      const r = node.ref
      if (r.sheet !== undefined || r.trim || r.kind !== 'cell') throw NO
      const k = at.i++
      const i = 4 * k
      return (e) => {
        // (another sheet in this group: the interpreter)
        if (e.sheets !== undefined && e.sheets[k] !== undefined) return FALLBACK
        const r1 = e.pos[i]
        if (r1 < 0) return ERR.REF
        return e.host.readCell(e.sheetId, r1, e.pos[i + 1])
      }
    }
    case 'unary': {
      if (node.op !== '-' && node.op !== '+') throw NO
      if (node.arg.type === 'ref' && node.arg.ref.kind !== 'cell') throw NO
      const a = compile(node.arg, at)
      if (node.op === '+') return a
      return (e) => {
        const x = a(e)
        if (x === FALLBACK || isErr(x)) return x
        const n = toNumber(x)
        return isErr(n) ? n : n === 0 ? 0 : -n
      }
    }
    case 'postfix': {
      if (node.arg.type === 'ref' && node.arg.ref.kind !== 'cell') throw NO
      const a = compile(node.arg, at)
      return (e) => {
        const x = a(e)
        if (x === FALLBACK || isErr(x)) return x
        const n = toNumber(x)
        return isErr(n) ? n : n / 100
      }
    }
    case 'bin': {
      const op = node.op
      if (op === ':' || op === ' ') throw NO
      // a range operand would broadcast: interpreter
      if ((node.left.type === 'ref' && node.left.ref.kind !== 'cell') || (node.right.type === 'ref' && node.right.ref.kind !== 'cell')) throw NO
      const a = compile(node.left, at)
      const b = compile(node.right, at)
      switch (op) {
        case '+':
          return (e) => {
            const x = a(e)
            if (x === FALLBACK) return x
            const y = b(e)
            if (y === FALLBACK) return y
            return scalarBinary('+', x, y)
          }
        default:
          return (e) => {
            const x = a(e)
            if (x === FALLBACK) return x
            const y = b(e)
            if (y === FALLBACK) return y
            return scalarBinary(op, x, y)
          }
      }
    }
    case 'func': {
      const lk = compileLookup(node, at)
      if (lk) return lk
      if (node.name !== 'SUM' || !node.args.length) throw NO
      // SUM over references (numbers only; text / logicals skipped; first error wins) and
      // numeric literals, Kahan-summed in argument / row-major order like collectNumbers + ksum
      const parts: ({ i: number } | { v: number })[] = []
      const sumRefs: number[] = []
      for (const a of node.args) {
        if (a.type === 'ref') {
          const r = a.ref
          if (r.sheet !== undefined || r.trim || r.kind === 'error') throw NO
          if (r.kind !== 'cell' && r.kind !== 'range') throw NO
          parts.push({ i: 4 * at.i++ })
          sumRefs.push(at.i - 1)
        } else if (a.type === 'num') parts.push({ v: a.value })
        else throw NO
      }
      return (e) => {
        if (e.sheets !== undefined) for (const k of sumRefs) if (e.sheets[k] !== undefined) return FALLBACK
        let s = 0
        let comp = 0
        const add = (x: number) => {
          const y = x - comp
          const t = s + y
          comp = t - s - y
          s = t
        }
        const st = { s: 0, comp: 0 }
        for (const p of parts) {
          if ('v' in p) {
            add(p.v)
            continue
          }
          const pos = e.pos
          const r1 = pos[p.i]
          if (r1 < 0) return ERR.REF
          const c1 = pos[p.i + 1]
          let r2 = pos[p.i + 2]
          let c2 = pos[p.i + 3]
          // blank-skipping: scan only up to the sheet's used bounds (Ctx.clip)
          const b = e.host.bounds(e.sheetId)
          r2 = Math.max(r1, Math.min(r2, b.maxRow))
          c2 = Math.max(c1, Math.min(c2, b.maxCol))
          if (r2 >= MAX_ROWS || c2 >= MAX_COLS) return FALLBACK
          if (e.sum !== undefined && (r2 - r1 + 1) * (c2 - c1 + 1) > 256) {
            st.s = s
            st.comp = comp
            const err = e.sum(r1, c1, r2, c2, st)
            if (err !== null) return err
            s = st.s
            comp = st.comp
            continue
          }
          for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
              const v = e.host.readCell(e.sheetId, r, c)
              if (typeof v === 'number') add(v)
              else if (typeof v === 'object' && v) return errorOf(v)
            }
          }
        }
        return s
      }
    }
    default:
      throw NO
  }
}

// ---------------------------------------------------------------------------
// Lookup kernels (exact match through the engine's verified exact-match index)
// ---------------------------------------------------------------------------

type FuncNode = Extract<Node, { type: 'func' }>
type Area4 = { sheetId: string; r1: number; c1: number; r2: number; c2: number }

/** A range argument: reference index i (any sheet). Null result: #REF! position or unresolved sheet. */
function areaArg(node: Node, at: { i: number }): (e: KEnv) => Area4 | null | typeof FALLBACK {
  if (node.type !== 'ref') throw NO
  const r = node.ref
  if (r.trim || (r.kind !== 'cell' && r.kind !== 'range')) throw NO
  const i = 4 * at.i++
  const named = r.sheet !== undefined
  const k = i / 4
  return (e) => {
    const sheetId = e.sheets !== undefined ? (e.sheets[k] ?? e.sheetId) : named ? undefined : e.sheetId
    if (sheetId === undefined) return FALLBACK
    const r1 = e.pos[i]
    if (r1 < 0) return null
    return { sheetId, r1, c1: e.pos[i + 1], r2: e.pos[i + 2], c2: e.pos[i + 3] }
  }
}

/** A lookup value argument: a scalar kernel (blank and errors are handled by the caller). */
function keyArg(node: Node, at: { i: number }): K {
  return compile(node, at)
}

/** The exact-match key the interpreter would search with, or FALLBACK (wildcards: the scan). */
function exactKey(v: Scalar, wild: boolean): Scalar | typeof FALLBACK {
  if (v === null) return FALLBACK
  if (wild && typeof v === 'string' && /[*?~]/.test(v)) return FALLBACK
  return v
}

/** A literal argument value (num / bool / str), or undefined. */
function literal(node: Node | undefined): Scalar | undefined {
  if (!node) return undefined
  if (node.type === 'num' || node.type === 'bool' || node.type === 'str') return node.value
  return undefined
}

/**
 * VLOOKUP(key, table, n, FALSE|0), MATCH(key, column, 0), INDEX(column, MATCH(key, column, 0)),
 * XLOOKUP(key, column, column[, literal]) and IFERROR / IFNA around a kernel: the cases the
 * interpreter answers through findExact (lookup.ts), with the same index and the same reads.
 * Anything else (approximate match, wildcards, blank keys, multi-cell results, horizontal ranges)
 * returns FALLBACK. Null when the node is not one of these shapes (the caller decides).
 */
function compileLookup(node: FuncNode, at: { i: number }): K | null {
  const a = node.args
  switch (node.name) {
    case 'VLOOKUP': {
      if (a.length !== 4) return null
      const ci = literal(a[2])
      const rl = literal(a[3])
      if (typeof ci !== 'number' || !(rl === false || rl === 0)) return null
      const col = Math.trunc(ci)
      const key = keyArg(a[0], at)
      const table = areaArg(a[1], at)
      return (e) => {
        let v = key(e)
        if (v === FALLBACK) return v
        if (isErr(v)) return v
        const t = table(e)
        if (t === null || t === FALLBACK) return FALLBACK
        if (v === null) v = 0 // a blank key looks for 0
        const k = exactKey(v, true)
        if (k === FALLBACK || !e.host.exactMatch) return FALLBACK
        const r = e.host.exactMatch({ sheetId: t.sheetId, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c1 }, k, false)
        if (r < 0) return ERR.NA
        if (col < 1) return ERR.VALUE
        if (col > t.c2 - t.c1 + 1) return ERR.REF
        const out = e.host.readCell(t.sheetId, t.r1 + r, t.c1 + col - 1)
        return out === null ? FALLBACK : out
      }
    }
    case 'MATCH': {
      if (a.length !== 3 || literal(a[2]) !== 0) return null
      const key = keyArg(a[0], at)
      const arr = areaArg(a[1], at)
      return (e) => {
        let v = key(e)
        if (v === FALLBACK || isErr(v)) return v
        const t = arr(e)
        if (t === null || t === FALLBACK || t.c1 !== t.c2 || t.r1 === t.r2) return FALLBACK
        if (v === null) v = 0 // a blank key looks for 0
        const k = exactKey(v, true)
        if (k === FALLBACK || !e.host.exactMatch) return FALLBACK
        const r = e.host.exactMatch(t, k, false)
        return r < 0 ? ERR.NA : r + 1
      }
    }
    case 'INDEX': {
      if (a.length !== 2 || a[1].type !== 'func' || a[1].name !== 'MATCH') return null
      const arr = areaArg(a[0], at)
      const m = compileLookup(a[1], at)
      if (!m) throw NO
      return (e) => {
        const t = arr(e)
        const k = m(e)
        if (t === null || t === FALLBACK || k === FALLBACK) return FALLBACK
        if (isErr(k)) return k
        if (typeof k !== 'number' || t.c1 !== t.c2 || t.r1 === t.r2 || k > t.r2 - t.r1 + 1) return FALLBACK
        const out = e.host.readCell(t.sheetId, t.r1 + k - 1, t.c1)
        return out === null ? FALLBACK : out
      }
    }
    case 'XLOOKUP': {
      if (a.length !== 3 && a.length !== 4) return null
      const nf = a.length === 4 ? literal(a[3]) : undefined
      if (a.length === 4 && nf === undefined) return null
      const key = keyArg(a[0], at)
      const look = areaArg(a[1], at)
      const ret = areaArg(a[2], at)
      return (e) => {
        const v = key(e)
        if (v === FALLBACK || isErr(v)) return v
        const t = look(e)
        const u = ret(e)
        if (t === null || t === FALLBACK || u === null || u === FALLBACK) return FALLBACK
        // vertical lookup array, a one-column return array of the same height
        if (t.c1 !== t.c2 || t.r1 === t.r2 || u.c1 !== u.c2 || u.r2 - u.r1 !== t.r2 - t.r1) return FALLBACK
        const k = exactKey(v, false)
        if (k === FALLBACK || !e.host.exactMatch) return FALLBACK
        const r = e.host.exactMatch(t, k, false)
        if (r < 0) return nf !== undefined ? nf : ERR.NA
        const out = e.host.readCell(u.sheetId, u.r1 + r, u.c1)
        return out === null ? FALLBACK : out
      }
    }
    case 'IFERROR':
    case 'IFNA': {
      if (a.length !== 2) return null
      const x = compile(a[0], at)
      const y = compile(a[1], at)
      const na = node.name === 'IFNA'
      return (e) => {
        const v = x(e)
        if (v === FALLBACK || v === null) return FALLBACK
        if (!(na ? isErr(v) && v.code === '#N/A' : isErr(v))) return v
        const w = y(e)
        return w === null ? FALLBACK : w
      }
    }
  }
  return null
}

// ---------------------------------------------------------------------------
// Vector kernels: a formula group's members over bulk-read columns
// ---------------------------------------------------------------------------

/** Values of one column for logical rows base.. (kinds: 0 blank, 1 number, 2 other). */
export interface VCol {
  nums: Float64Array
  kinds: Uint8Array
  others: CellValue[]
  base: number
  len: number
}

/** Evaluation state of a vector kernel: the member row and each reference's columns / rows. */
export interface VEnv {
  row: number
  /** Set by the kernel when the member needs the scalar path (non-numbers, #REF!, #DIV/0!, ...). */
  bad: boolean
  /**
   * The first error read (operand order): the member's result when `bad` stays false. Arithmetic
   * and SUM propagate an error operand and pick the leftmost, so with no other failure the scalar
   * result is exactly the first error read.
   */
  err: CellValue | null
  /** cols[i][k]: column k (c1 + k) of reference i. */
  cols: VCol[][]
  rel1: boolean[]
  rel2: boolean[]
  /** Row offset (relative endpoint) or absolute row position. */
  d1: number[]
  d2: number[]
}

export type VKernel = (e: VEnv) => number

const vkernels = new WeakMap<Node, VKernel | null>()

/**
 * The numeric vector kernel of a template: evaluates one member to a number from the bulk-read
 * columns, or sets env.bad (the scalar kernel / interpreter then evaluates that member). Covers
 * literals, cell references, + - * / ^, unary +/-, % and SUM over references and numbers; null
 * when the template has anything else (comparisons, text, other functions).
 */
export function vectorKernelOf(t: Node): VKernel | null {
  let k = vkernels.get(t)
  if (k !== undefined) return k
  try {
    k = vcompile(t, { i: 0 })
  } catch {
    k = null
  }
  vkernels.set(t, k)
  return k
}

/** A cell of reference i at row `row`, column index k, as a number (bad for non-numbers). */
function vread(e: VEnv, i: number, k: number, row: number): number {
  const c = e.cols[i][k]
  const x = row - c.base
  if (x >= c.len && row < MAX_ROWS) return 0 // past the last used row: blank
  if (x < 0 || x >= c.len) {
    e.bad = true
    return 0
  }
  const kd = c.kinds[x]
  if (kd === 1) return c.nums[x]
  if (kd === 0) return 0
  const v = c.others[x]
  if (isErr(v)) {
    if (e.err === null) e.err = v
  } else e.bad = true
  return 0
}

function vcompile(node: Node, at: { i: number }): VKernel {
  switch (node.type) {
    case 'num': {
      const v = node.value
      return () => v
    }
    case 'ref': {
      const r = node.ref
      if (r.sheet !== undefined || r.trim || r.kind !== 'cell') throw NO
      const i = at.i++
      return (e) => {
        const row = e.rel1[i] ? e.row + e.d1[i] : e.d1[i]
        return vread(e, i, 0, row)
      }
    }
    case 'unary': {
      if (node.op !== '-' && node.op !== '+') throw NO
      if (node.arg.type === 'ref' && node.arg.ref.kind !== 'cell') throw NO
      const a = vcompile(node.arg, at)
      if (node.op === '+') return a
      return (e) => {
        const x = a(e)
        return x === 0 ? 0 : -x
      }
    }
    case 'postfix': {
      if (node.arg.type === 'ref' && node.arg.ref.kind !== 'cell') throw NO
      const a = vcompile(node.arg, at)
      return (e) => a(e) / 100
    }
    case 'bin': {
      const op = node.op
      if ((node.left.type === 'ref' && node.left.ref.kind !== 'cell') || (node.right.type === 'ref' && node.right.ref.kind !== 'cell')) throw NO
      if (op !== '+' && op !== '-' && op !== '*' && op !== '/' && op !== '^') throw NO
      const a = vcompile(node.left, at)
      const b = vcompile(node.right, at)
      switch (op) {
        case '+':
          return (e) => {
            const x = a(e)
            const y = b(e)
            const r = x + y
            // Excel cancels tiny binary residue (see evaluator.arith)
            if (r !== 0 && Math.abs(r) < Math.max(Math.abs(x), Math.abs(y)) * 1e-15) return 0
            if (!isFinite(r)) e.bad = true
            return r
          }
        case '-':
          return (e) => {
            const x = a(e)
            const y = b(e)
            const r = x - y
            if (r !== 0 && Math.abs(r) < Math.max(Math.abs(x), Math.abs(y)) * 1e-15) return 0
            if (!isFinite(r)) e.bad = true
            return r
          }
        case '*':
          return (e) => {
            const r = a(e) * b(e)
            if (!isFinite(r)) e.bad = true
            return r
          }
        case '/':
          return (e) => {
            const x = a(e)
            const y = b(e)
            if (y === 0) {
              e.bad = true
              return 0
            }
            const r = x / y
            if (!isFinite(r)) e.bad = true
            return r
          }
        default:
          return (e) => {
            const x = a(e)
            const y = b(e)
            const r = Math.pow(x, y)
            // zero bases, negative bases and overflow: the scalar path (Excel's special cases)
            if (x <= 0 || !isFinite(r)) e.bad = true
            return r
          }
      }
    }
    case 'func': {
      if (node.name !== 'SUM' || !node.args.length) throw NO
      const parts: ({ i: number; w: number } | { v: number })[] = []
      for (const a of node.args) {
        if (a.type === 'ref') {
          const r = a.ref
          if (r.sheet !== undefined || r.trim || (r.kind !== 'cell' && r.kind !== 'range')) throw NO
          parts.push({ i: at.i++, w: r.c2 - r.c1 + 1 })
        } else if (a.type === 'num') parts.push({ v: a.value })
        else throw NO
      }
      return (e) => {
        let s = 0
        let comp = 0
        for (const p of parts) {
          let add: number
          if ('v' in p) {
            add = p.v
            const y = add - comp
            const t = s + y
            comp = t - s - y
            s = t
            continue
          }
          const i = p.i
          const r1 = e.rel1[i] ? e.row + e.d1[i] : e.d1[i]
          const r2 = e.rel2[i] ? e.row + e.d2[i] : e.d2[i]
          if (r1 < 0 || r2 < r1 || r2 >= MAX_ROWS) {
            e.bad = true
            return 0
          }
          const cols = e.cols[i]
          for (let r = r1; r <= r2; r++) {
            for (let k = 0; k < cols.length; k++) {
              const c = cols[k]
              const x = r - c.base
              if (x >= c.len) continue // past the last used row: blank
              if (x < 0) {
                e.bad = true
                return 0
              }
              const kd = c.kinds[x]
              if (kd === 1) {
                const y = c.nums[x] - comp
                const t = s + y
                comp = t - s - y
                s = t
              } else if (kd === 2 && errorOf(c.others[x])) {
                // SUM's result is its range's first error (row-major)
                if (e.err === null) e.err = errorOf(c.others[x])
                return 0
              }
            }
          }
        }
        return s
      }
    }
    default:
      throw NO
  }
}

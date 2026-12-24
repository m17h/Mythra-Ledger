/**
 * AST evaluator. Pure with respect to the workbook: all cell reads go through
 * the EngineHost (which triggers on-demand recalculation of dirty precedents).
 *
 * Semantics follow dynamic-array Excel: functions that expect scalars are
 * "lifted" element-wise over array/range arguments (broadcasting 1-row /
 * 1-column arrays), and implicit intersection only happens via the @ operator.
 */
import type { ErrorValue, TableDef } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { OnlineAnswer, OnlineKey } from '../online'
import { MAX_COLS, MAX_ROWS } from '../model/address'
import type { Node, NodeOf, StructSpec } from './parser'
import type { RefInfo } from './tokenizer'
import {
  ERR,
  isErr,
  LambdaValue,
  Matrix,
  MISSING,
  RefMatrix,
  RefValue,
  compareScalars,
  lookupEquals,
  numEq,
  power,
  toNumber,
  toText,
  errorFromCode,
  type Area,
  type Scalar,
  type ScopeLike,
  type Value
} from './values'
import { getFunction, kindAt, type FnDef } from './functions/registry'
import type { CritKey } from './rangecache'

// ---------------------------------------------------------------------------
// Host interface (implemented by FormulaEngine)
// ---------------------------------------------------------------------------

export interface TableHit {
  sheetId: string
  table: TableDef
}

export interface EngineHost {
  readonly workbook: Workbook
  /** Value of a cell, recalculating it first if it is a dirty formula. */
  readCell(sheetId: string, row: number, col: number): Scalar
  /** The formula at this cell reads more than the reference it was given (SUMIF(A1:A9,x,B1)). */
  readsBeyond?(sheetId: string, row: number, col: number): void
  sheetIdByName(name: string): string | undefined
  /** Sheet ids spanned by a 3D reference, in workbook order. */
  sheetIdsBetween(a: string, b: string): string[] | undefined
  /** Max used row/col on a sheet (inclusive, -1 when empty). */
  bounds(sheetId: string): { maxRow: number; maxCol: number }
  /**
   * Materialised end of an open-ended area (reaching the last row and/or column): the last used
   * row / column inside the area's own columns / rows (never before its start).
   */
  openEnd?(area: Area): { r2: number; c2: number }
  lookupName(name: string, sheetId: string): { ast: Node | null } | undefined
  findTable(name: string): TableHit | undefined
  tableAt(sheetId: string, row: number, col: number): TableHit | undefined
  /** Area covered by the spill anchored at a cell, or #REF!. */
  spillArea(sheetId: string, row: number, col: number): Area | ErrorValue
  getFormula(sheetId: string, row: number, col: number): string | undefined
  /** Marked Hidden on a protected sheet: its text is not to be shown. */
  formulaHidden(sheetId: string, row: number, col: number): boolean
  isRowHidden(sheetId: string, row: number): boolean
  /**
   * Exact match in a single row/column area (cells up to the sheet's used bounds): the first (or
   * last) offset whose value lookupEquals `target` (not null), or -1. Exactly a linear scan's
   * answer; backed by an index cached by the engine until any cell in the area is written.
   */
  exactMatch?(area: Area, target: Scalar, last: boolean): number
  /** The first `len` values of a 1-D area (cached snapshot, same invalidation as exactIndex). */
  lookupValues?(area: Area, len: number): Scalar[]
  /**
   * Positions (flat r * cols + c of the area's grid, ascending, within the first rows x cols)
   * that may satisfy an equality criterion. A superset: callers verify with the predicate.
   */
  criteriaCandidates?(area: Area, rows: number, cols: number, key: CritKey): ArrayLike<number>
  /**
   * Row-major snapshot of the first rows x cols cells of an area, or null when reads must go
   * through readCell (only offered while every cell read is known to be calculated already).
   */
  gridValues?(area: Area, rows: number, cols: number): Scalar[] | null
  /** A result depending only on the contents of `areas` and `key`, cached until they change. */
  memoResult?(areas: Area[], key: string, compute: () => number | ErrorValue): number | ErrorValue
  /** What the web answered; undefined: not known yet, and asked for when a cell is being calculated. */
  answer?(key: OnlineKey): OnlineAnswer | undefined
  /** Current date-time serial (NOW). */
  now(): number
  random(): number
}

// ---------------------------------------------------------------------------
// Scopes (LET / LAMBDA)
// ---------------------------------------------------------------------------

export class Scope implements ScopeLike {
  private vars = new Map<string, Value>()
  constructor(private readonly parent: ScopeLike | null) {}
  set(name: string, v: Value): void {
    this.vars.set(name.toUpperCase(), v)
  }
  get(name: string): Value | undefined {
    const v = this.vars.get(name)
    if (v !== undefined) return v
    return this.parent?.get(name)
  }
}

// ---------------------------------------------------------------------------
// Context
// ---------------------------------------------------------------------------

export class Ctx {
  /** Recursion depth for names / lambdas (guards against runaway recursion). */
  depth = 0
  constructor(
    public readonly host: EngineHost,
    public readonly sheetId: string,
    public readonly row: number,
    public readonly col: number,
    public readonly scope: ScopeLike | null = null
  ) {}

  withScope(scope: ScopeLike | null): Ctx {
    const c = new Ctx(this.host, this.sheetId, this.row, this.col, scope)
    c.depth = this.depth + 1
    if (c.depth > 1000) throw ERR.CALC
    return c
  }

  eval(node: Node): Value {
    return evalNode(node, this)
  }

  /** Evaluate and reduce to a scalar (single-cell refs dereferenced; arrays -> top-left). */
  evalScalar(node: Node): Scalar {
    return this.scalar(evalNode(node, this))
  }

  /** Reduce any value to a scalar. Multi-cell references give #VALUE!. */
  scalar(v: Value): Scalar {
    if (v instanceof RefValue) {
      const a = v.single
      if (!a) return ERR.VALUE
      if (a.r1 === a.r2 && a.c1 === a.c2) return this.host.readCell(a.sheetId, a.r1, a.c1)
      return ERR.VALUE
    }
    if (v instanceof Matrix) return v.rows && v.cols ? v.data[0] : ERR.CALC
    if (v instanceof LambdaValue) return ERR.CALC
    if (v === MISSING) return null
    return v as Scalar
  }

  /** Reduce to a scalar, taking the top-left cell of a multi-cell range (used where Excel takes the first value). */
  firstScalar(v: Value): Scalar {
    if (v instanceof RefValue) {
      const a = v.areas[0]
      return this.host.readCell(a.sheetId, a.r1, a.c1)
    }
    return this.scalar(v)
  }

  /** Clip an area to the used bounds of its sheet (never below one row/column). */
  clip(a: Area): Area {
    const b = this.host.bounds(a.sheetId)
    return {
      sheetId: a.sheetId,
      r1: a.r1,
      c1: a.c1,
      r2: Math.max(a.r1, Math.min(a.r2, b.maxRow)),
      c2: Math.max(a.c1, Math.min(a.c2, b.maxCol))
    }
  }

  /** Materialise an area as a Matrix (clipped to the used range for whole-column/row refs). */
  areaMatrix(area: Area): Matrix {
    const host0 = this.host
    let a: Area
    if (host0.openEnd) {
      // Explicit ranges keep their size (as in Excel). Open-ended ones (A:A, 1:1, A2:A1048576)
      // end at their last used cell: a function of their contents, so order-independent.
      if (area.r2 === MAX_ROWS - 1 || area.c2 === MAX_COLS - 1) {
        const e = host0.openEnd(area)
        a = { sheetId: area.sheetId, r1: area.r1, c1: area.c1, r2: e.r2, c2: e.c2 }
      } else a = area
    } else a = this.clip(area)
    const rows = a.r2 - a.r1 + 1
    const cols = a.c2 - a.c1 + 1
    const data: Scalar[] = new Array(rows * cols)
    const host = this.host
    let k = 0
    for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) data[k++] = host.readCell(a.sheetId, r, c)
    return new Matrix(rows, cols, data)
  }

  /** Convert to a Matrix. Throws #VALUE! for multi-area references, #CALC! for lambdas. */
  matrix(v: Value): Matrix {
    if (v instanceof Matrix) return v
    if (v instanceof RefValue) {
      const a = v.single
      if (!a) throw ERR.VALUE
      return this.areaMatrix(a)
    }
    if (v instanceof LambdaValue) throw ERR.CALC
    return new Matrix(1, 1, [v === MISSING ? null : (v as Scalar)])
  }

  /**
   * Visit every scalar in a value. For references, blank cells are skipped and
   * `fromRef` is true; for arrays `fromRef` is also true (Excel treats array
   * contents like range contents in aggregates); direct scalars have fromRef=false.
   */
  forEach(v: Value, cb: (v: Scalar, fromRef: boolean) => void): void {
    if (v instanceof RefValue) {
      for (const area of v.areas) this.forEachInArea(area, (x) => cb(x, true))
    } else if (v instanceof Matrix) {
      for (const x of v.data) cb(x, true)
    } else if (v instanceof LambdaValue) {
      cb(ERR.CALC, false)
    } else cb(v === MISSING ? null : (v as Scalar), false)
  }

  /** Visit non-blank cells of an area in row-major order (clipped to used bounds). */
  forEachInArea(area: Area, cb: (v: Scalar, r: number, c: number) => void): void {
    const a = this.clip(area)
    const host = this.host
    for (let r = a.r1; r <= a.r2; r++) {
      for (let c = a.c1; c <= a.c2; c++) {
        const x = host.readCell(a.sheetId, r, c)
        if (x !== null) cb(x, r, c)
      }
    }
  }

  /** Invoke a LAMBDA value with already-evaluated arguments. */
  callLambda(fn: Value, args: Value[]): Value {
    if (!(fn instanceof LambdaValue)) return isErr(fn) ? fn : ERR.VALUE
    return invokeLambda(fn, args, this)
  }

  isLambda(v: Value): v is LambdaValue {
    return v instanceof LambdaValue
  }
}

// ---------------------------------------------------------------------------
// References
// ---------------------------------------------------------------------------

/** Resolve a parsed reference to areas, relative to the formula's sheet. */
export function resolveRef(ref: RefInfo, host: EngineHost, sheetId: string): RefValue | ErrorValue {
  if (ref.kind === 'error') return ERR.REF
  let ids: string[]
  if (ref.sheet !== undefined) {
    if (ref.sheet2 !== undefined) {
      const span = host.sheetIdsBetween(ref.sheet, ref.sheet2)
      if (!span) return ERR.REF
      ids = span
    } else {
      const id = host.sheetIdByName(ref.sheet)
      if (id === undefined) return ERR.REF
      ids = [id]
    }
  } else ids = [sheetId]
  return new RefValue(ids.map((id) => ({ sheetId: id, r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 })))
}

/** Resolve a structured table reference to an area. */
export function resolveStructured(spec: StructSpec, host: EngineHost, sheetId: string, row: number, col: number): Area | ErrorValue {
  const hit = spec.table ? host.findTable(spec.table) : host.tableAt(sheetId, row, col)
  if (!hit) return spec.table ? ERR.NAME : ERR.REF
  const t = hit.table
  const rg = t.range
  const hdr = t.headerRow ? 1 : 0
  const tot = t.totalsRow ? 1 : 0
  const dataR1 = rg.start.row + hdr
  const dataR2 = Math.max(dataR1, rg.end.row - tot)
  let c1 = rg.start.col
  let c2 = rg.end.col
  if (spec.col1 !== undefined) {
    const find = (name: string) => t.columns.findIndex((c) => c.name.toLowerCase() === name.toLowerCase())
    const i1 = find(spec.col1)
    const i2 = spec.col2 !== undefined ? find(spec.col2) : i1
    if (i1 < 0 || i2 < 0) return ERR.REF
    c1 = rg.start.col + Math.min(i1, i2)
    c2 = rg.start.col + Math.max(i1, i2)
  }
  const sp = new Set(spec.specials)
  let r1 = dataR1
  let r2 = dataR2
  if (sp.has('#This Row')) {
    if (row < dataR1 || row > dataR2) return ERR.VALUE
    r1 = r2 = row
  } else if (sp.has('#All')) {
    r1 = rg.start.row
    r2 = rg.end.row
  } else if (sp.size) {
    const hasH = sp.has('#Headers')
    const hasD = sp.has('#Data')
    const hasT = sp.has('#Totals')
    if (hasH && !hdr) return ERR.REF
    if (hasT && !tot) return ERR.REF
    if (hasH && !hasD && !hasT) r1 = r2 = rg.start.row
    else if (hasT && !hasD && !hasH) r1 = r2 = rg.end.row
    else {
      r1 = hasH ? rg.start.row : dataR1
      r2 = hasT ? rg.end.row : dataR2
    }
  }
  return { sheetId: hit.sheetId, r1, c1, r2, c2 }
}

/**
 * TRIMRANGE / trim-range operators: drop blank rows and columns from the edges of an area.
 * Modes: 0 none, 1 leading, 2 trailing, 3 both. A completely blank area gives #REF!.
 */
export function trimArea(area: Area, rowMode: number, colMode: number, host: EngineHost): Area | ErrorValue {
  if (rowMode === 0 && colMode === 0) return area
  const b = host.bounds(area.sheetId)
  const r2 = Math.min(area.r2, b.maxRow)
  const c2 = Math.min(area.c2, b.maxCol)
  let minR = Infinity
  let maxR = -1
  let minC = Infinity
  let maxC = -1
  for (let r = area.r1; r <= r2; r++) {
    for (let c = area.c1; c <= c2; c++) {
      if (host.readCell(area.sheetId, r, c) === null) continue
      if (r < minR) minR = r
      if (r > maxR) maxR = r
      if (c < minC) minC = c
      if (c > maxC) maxC = c
    }
  }
  if (maxR < 0) return ERR.REF
  return {
    sheetId: area.sheetId,
    r1: rowMode & 1 ? minR : area.r1,
    r2: rowMode & 2 ? maxR : area.r2,
    c1: colMode & 1 ? minC : area.c1,
    c2: colMode & 2 ? maxC : area.c2
  }
}

function areaOf(v: Value): Area | null {
  if (v instanceof RefValue && v.areas.length === 1) return v.areas[0]
  return null
}

// ---------------------------------------------------------------------------
// Operators
// ---------------------------------------------------------------------------

/** Convert an operand to Scalar or Matrix (refs dereferenced). */
function operand(v: Value, ctx: Ctx): Scalar | Matrix {
  if (v instanceof RefValue) {
    const a = v.single
    if (!a) return ERR.VALUE
    if (a.r1 === a.r2 && a.c1 === a.c2) return ctx.host.readCell(a.sheetId, a.r1, a.c1)
    return ctx.areaMatrix(a)
  }
  if (v instanceof Matrix) return v.rows === 1 && v.cols === 1 ? v.data[0] : v
  if (v instanceof LambdaValue) return ERR.CALC
  if (v === MISSING) return null
  return v as Scalar
}

/** Fast path: evaluate a node to a Scalar|Matrix operand without allocating RefValues for single cells. */
function evalOperand(node: Node, ctx: Ctx): Scalar | Matrix {
  if (node.type === 'ref' && node.ref.kind === 'cell' && node.ref.sheet === undefined) {
    return ctx.host.readCell(ctx.sheetId, node.ref.r1, node.ref.c1)
  }
  if (node.type === 'num') return node.value
  return operand(evalNode(node, ctx), ctx)
}

function arith(op: string, a: Scalar, b: Scalar): Scalar {
  if (isErr(a)) return a
  if (isErr(b)) return b
  const x = typeof a === 'number' ? a : toNumber(a)
  if (isErr(x)) return x
  const y = typeof b === 'number' ? b : toNumber(b)
  if (isErr(y)) return y
  let r: number
  switch (op) {
    case '+':
      r = x + y
      // Excel cancels tiny binary residue: 0.1+0.2-0.3 style results within 1e-15 relative become 0
      if (r !== 0 && Math.abs(r) < Math.max(Math.abs(x), Math.abs(y)) * 1e-15) r = 0
      break
    case '-':
      r = x - y
      if (r !== 0 && Math.abs(r) < Math.max(Math.abs(x), Math.abs(y)) * 1e-15) r = 0
      break
    case '*':
      r = x * y
      break
    case '/':
      if (y === 0) return ERR.DIV0
      r = x / y
      break
    case '^':
      if (x === 0 && y === 0) return ERR.NUM
      if (x === 0 && y < 0) return ERR.DIV0
      r = power(x, y)
      break
    default:
      return ERR.VALUE
  }
  if (!isFinite(r)) return ERR.NUM
  return r
}

function compareOp(op: string, a: Scalar, b: Scalar): Scalar {
  if (isErr(a)) return a
  if (isErr(b)) return b
  if (typeof a === 'object' && a && typeof b === 'object' && b && (op === '=' || op === '<>')) return lookupEquals(a, b) === (op === '=')
  if ((typeof a === 'object' && a) || (typeof b === 'object' && b)) return op === '=' ? false : op === '<>' ? true : ERR.VALUE
  const c = compareScalars(a, b)
  switch (op) {
    case '=':
      return c === 0
    case '<>':
      return c !== 0
    case '<':
      return c < 0
    case '>':
      return c > 0
    case '<=':
      return c <= 0
    case '>=':
      return c >= 0
  }
  return ERR.VALUE
}

export function scalarBinary(op: string, a: Scalar, b: Scalar): Scalar {
  switch (op) {
    case '+':
    case '-':
    case '*':
    case '/':
    case '^':
      return arith(op, a, b)
    case '&': {
      if (isErr(a)) return a
      if (isErr(b)) return b
      const x = toText(a), y = toText(b)
      return isErr(x) ? x : isErr(y) ? y : x + y
    }
    default:
      return compareOp(op, a, b)
  }
}

/** Element-wise application with Excel broadcasting rules. */
export function broadcast2(a: Scalar | Matrix, b: Scalar | Matrix, f: (x: Scalar, y: Scalar) => Scalar): Scalar | Matrix {
  if (!(a instanceof Matrix) && !(b instanceof Matrix)) return f(a, b)
  const ar = a instanceof Matrix ? a.rows : 1
  const ac = a instanceof Matrix ? a.cols : 1
  const br = b instanceof Matrix ? b.rows : 1
  const bc = b instanceof Matrix ? b.cols : 1
  const R = Math.max(ar, br)
  const C = Math.max(ac, bc)
  const data: Scalar[] = new Array(R * C)
  for (let r = 0; r < R; r++) {
    for (let c = 0; c < C; c++) {
      const x = pick(a, r, c)
      const y = pick(b, r, c)
      data[r * C + c] = x === undefined || y === undefined ? ERR.NA : f(x, y)
    }
  }
  return new Matrix(R, C, data)
}

function pick(v: Scalar | Matrix, r: number, c: number): Scalar | undefined {
  if (!(v instanceof Matrix)) return v
  const rr = v.rows === 1 ? 0 : r
  const cc = v.cols === 1 ? 0 : c
  if (rr >= v.rows || cc >= v.cols) return undefined
  return v.data[rr * v.cols + cc]
}

function mapScalar(v: Scalar | Matrix, f: (x: Scalar) => Scalar): Scalar | Matrix {
  if (v instanceof Matrix) return v.map((x) => f(x))
  return f(v)
}

// ---------------------------------------------------------------------------
// Node evaluation
// ---------------------------------------------------------------------------

export function evalNode(node: Node, ctx: Ctx): Value {
  switch (node.type) {
    case 'num':
      return node.value
    case 'str':
      return node.value
    case 'bool':
      return node.value
    case 'err':
      return errorFromCode(node.code) ?? ERR.VALUE
    case 'missing':
      return MISSING
    case 'ref': {
      const v = resolveRef(node.ref, ctx.host, ctx.sheetId)
      if (!node.ref.trim || !(v instanceof RefValue)) return v
      const mode = node.ref.trim === 'all' ? 3 : node.ref.trim === 'leading' ? 1 : 2
      const out: Area[] = []
      for (const a of v.areas) {
        const t = trimArea(a, mode, mode, ctx.host)
        if (isErr(t)) return t
        out.push(t)
      }
      return new RefValue(out)
    }
    case 'array':
      return Matrix.fromRows(node.rows)
    case 'bin':
      return evalBinary(node, ctx)
    case 'unary': {
      if (node.op === '@') return implicitIntersect(evalNode(node.arg, ctx), ctx)
      const v = evalOperand(node.arg, ctx)
      if (node.op === '+') return v
      return mapScalar(v, (x) => {
        if (isErr(x)) return x
        const n = toNumber(x)
        return isErr(n) ? n : n === 0 ? 0 : -n
      })
    }
    case 'postfix': {
      const v = evalOperand(node.arg, ctx)
      return mapScalar(v, (x) => {
        if (isErr(x)) return x
        const n = toNumber(x)
        return isErr(n) ? n : n / 100
      })
    }
    case 'spill': {
      const target = evalNode(node.arg, ctx)
      const a = areaOf(target)
      if (!a) return isErr(target) ? target : ERR.REF
      const sp = ctx.host.spillArea(a.sheetId, a.r1, a.c1)
      return isErr(sp) ? sp : new RefValue([sp])
    }
    case 'union': {
      const areas: Area[] = []
      for (const it of node.items) {
        const v = evalNode(it, ctx)
        if (!(v instanceof RefValue)) return isErr(v) ? v : ERR.VALUE
        areas.push(...v.areas)
      }
      return new RefValue(areas)
    }
    case 'name':
      return evalName(node, ctx)
    case 'struct': {
      const a = resolveStructured(node.spec, ctx.host, ctx.sheetId, ctx.row, ctx.col)
      return isErr(a) ? a : new RefValue([a])
    }
    case 'func':
      return evalFunc(node, ctx)
    case 'call': {
      const callee = evalNode(node.callee, ctx)
      if (!(callee instanceof LambdaValue)) return isErr(callee) ? callee : ERR.VALUE
      const args = node.args.map((a) => (a.type === 'missing' ? MISSING : evalNode(a, ctx)))
      return invokeLambda(callee, args, ctx)
    }
  }
}

function evalBinary(node: NodeOf<'bin'>, ctx: Ctx): Value {
  const op = node.op
  if (op === ':') return rangeOp(evalNode(node.left, ctx), evalNode(node.right, ctx))
  if (op === ' ') return intersectOp(evalNode(node.left, ctx), evalNode(node.right, ctx))
  const a = evalOperand(node.left, ctx)
  const b = evalOperand(node.right, ctx)
  if (!(a instanceof Matrix) && !(b instanceof Matrix)) return scalarBinary(op, a, b)
  return broadcast2(a, b, (x, y) => scalarBinary(op, x, y))
}

function rangeOp(a: Value, b: Value): Value {
  if (isErr(a)) return a
  if (isErr(b)) return b
  if (!(a instanceof RefValue) || !(b instanceof RefValue)) return ERR.VALUE
  const all = [...a.areas, ...b.areas]
  const sheet = all[0].sheetId
  if (all.some((x) => x.sheetId !== sheet)) return ERR.VALUE
  let r1 = Infinity
  let c1 = Infinity
  let r2 = -1
  let c2 = -1
  for (const x of all) {
    r1 = Math.min(r1, x.r1)
    c1 = Math.min(c1, x.c1)
    r2 = Math.max(r2, x.r2)
    c2 = Math.max(c2, x.c2)
  }
  return new RefValue([{ sheetId: sheet, r1, c1, r2, c2 }])
}

function intersectOp(a: Value, b: Value): Value {
  if (isErr(a)) return a
  if (isErr(b)) return b
  if (!(a instanceof RefValue) || !(b instanceof RefValue)) return ERR.VALUE
  const out: Area[] = []
  for (const x of a.areas) {
    for (const y of b.areas) {
      if (x.sheetId !== y.sheetId) continue
      const r1 = Math.max(x.r1, y.r1)
      const c1 = Math.max(x.c1, y.c1)
      const r2 = Math.min(x.r2, y.r2)
      const c2 = Math.min(x.c2, y.c2)
      if (r1 <= r2 && c1 <= c2) out.push({ sheetId: x.sheetId, r1, c1, r2, c2 })
    }
  }
  return out.length ? new RefValue(out) : ERR.NULL
}

/** The @ operator: of a range the cell in the formula's row or column (also on another sheet), of an array the first value. */
export function implicitIntersect(v: Value, ctx: Ctx): Value {
  if (v instanceof RefValue) {
    const a = v.single
    if (!a) return ERR.VALUE
    if (a.r1 === a.r2 && a.c1 === a.c2) return v
    if (a.c1 === a.c2 && ctx.row >= a.r1 && ctx.row <= a.r2) return RefValue.cell(a.sheetId, ctx.row, a.c1)
    if (a.r1 === a.r2 && ctx.col >= a.c1 && ctx.col <= a.c2) return RefValue.cell(a.sheetId, a.r1, ctx.col)
    return ERR.VALUE
  }
  if (v instanceof Matrix) return v.rows && v.cols ? v.data[0] : ERR.VALUE
  return v
}

function evalName(node: NodeOf<'name'>, ctx: Ctx): Value {
  if (node.sheet === undefined && ctx.scope) {
    const v = ctx.scope.get(node.upper)
    if (v !== undefined) return v
  }
  let sheetId = ctx.sheetId
  if (node.sheet !== undefined) {
    const id = ctx.host.sheetIdByName(node.sheet)
    if (id === undefined) return ERR.REF
    sheetId = id
  }
  const def = ctx.host.lookupName(node.name, sheetId)
  if (def) {
    if (!def.ast) return ERR.NAME
    const c = new Ctx(ctx.host, ctx.sheetId, ctx.row, ctx.col, null)
    c.depth = ctx.depth + 1
    if (c.depth > 200) return ERR.NAME
    return evalNode(def.ast, c)
  }
  const t = ctx.host.findTable(node.name)
  if (t) {
    const a = resolveStructured({ table: node.name, specials: [] }, ctx.host, ctx.sheetId, ctx.row, ctx.col)
    return isErr(a) ? a : new RefValue([a])
  }
  const fn = getFunction(node.upper)
  if (fn) return new LambdaValue([], null, null, fn.name)
  return ERR.NAME
}

// ---------------------------------------------------------------------------
// Functions & lambdas
// ---------------------------------------------------------------------------

type FuncNode = NodeOf<'func'> & { def?: FnDef | null }

function evalFunc(node: FuncNode, ctx: Ctx): Value {
  let def = node.def
  if (def === undefined) def = node.def = getFunction(node.name) ?? null
  if (!def) {
    // user-defined LAMBDA via LET variable or defined name
    let target: Value | undefined = ctx.scope?.get(node.name)
    if (target === undefined) {
      const nm = ctx.host.lookupName(node.raw, ctx.sheetId)
      if (nm?.ast) {
        const c = new Ctx(ctx.host, ctx.sheetId, ctx.row, ctx.col, null)
        c.depth = ctx.depth + 1
        if (c.depth > 200) return ERR.NAME
        target = evalNode(nm.ast, c)
      }
    }
    if (target instanceof LambdaValue) {
      const args = node.args.map((a) => (a.type === 'missing' ? MISSING : evalNode(a, ctx)))
      return invokeLambda(target, args, ctx)
    }
    if (target !== undefined && isErr(target)) return target
    return ERR.NAME
  }
  const argc = node.args.length
  if (argc < def.min || argc > def.max) return ERR.VALUE
  const raw: (Value | Node)[] = new Array(argc)
  for (let i = 0; i < argc; i++) {
    const a = node.args[i]
    if (kindAt(def, i) === 'l') raw[i] = a
    else raw[i] = a.type === 'missing' ? MISSING : evalNode(a, ctx)
  }
  return applyFunction(def, raw, ctx)
}

function prepScalar(v: Value, ctx: Ctx): Scalar | Matrix {
  if (v instanceof RefValue) {
    const a = v.single
    if (!a) return ERR.VALUE
    if (a.r1 === a.r2 && a.c1 === a.c2) return ctx.host.readCell(a.sheetId, a.r1, a.c1)
    return ctx.areaMatrix(a)
  }
  if (v instanceof Matrix) return v.rows === 1 && v.cols === 1 ? v.data[0] : v
  if (v instanceof LambdaValue) return ERR.CALC
  if (v === MISSING) return null
  return v as Scalar
}

function callImpl(def: FnDef, args: unknown[], ctx: Ctx): Value {
  try {
    const r = def.fn(args, ctx)
    return r === undefined ? ERR.VALUE : r
  } catch (e) {
    if (isErr(e)) return e
    throw e
  }
}

/** Functions that work on each reference of an array of references (OFFSET(A1,{0;1;2},0)). */
const EACH_REFERENCE = new Set(
  'SUBTOTAL,SUMIF,SUMIFS,COUNTIF,COUNTIFS,AVERAGEIF,AVERAGEIFS,MAXIFS,MINIFS,COUNTBLANK,RANK,RANK.EQ,RANK.AVG,N,T,ROW,COLUMN'.split(',')
)
/** Functions that take the first cell of each. */
const FIRST_CELLS = new Set('SUM,PRODUCT,MAX,MIN,AVERAGE,COUNT,COUNTA,SUMSQ,STDEV,STDEV.S,STDEV.P,VAR,VAR.S,VAR.P'.split(','))
/** Functions whose results stay references when they are called with an array of arguments. */
const GIVES_REFERENCES = new Set(['OFFSET', 'INDIRECT', 'TAKE', 'DROP'])

function forEachReference(def: FnDef, raw: (Value | Node)[], ctx: Ctx): Matrix {
  let R = 1
  let C = 1
  const spread = raw.map((v, i) => v instanceof RefMatrix || (v instanceof Matrix && 'veoxy'.includes(kindAt(def, i))))
  raw.forEach((v, i) => {
    if (!spread[i]) return
    R = Math.max(R, (v as Matrix).rows)
    C = Math.max(C, (v as Matrix).cols)
  })
  return Matrix.build(R, C, (r, c) =>
    ctx.firstScalar(
      applyFunction(
        def,
        raw.map((v, i) => (!spread[i] ? v : v instanceof RefMatrix ? v.at(r, c) : (pick(v as Matrix, r, c) ?? ERR.NA))),
        ctx
      )
    )
  )
}

/** Apply a function definition to evaluated (or lazy) arguments, handling kinds and lifting. */
export function applyFunction(def: FnDef, raw: (Value | Node)[], ctx: Ctx): Value {
  const n = raw.length
  for (let i = 0; i < n; i++) {
    if (!(raw[i] instanceof RefMatrix)) continue
    if (EACH_REFERENCE.has(def.name)) return forEachReference(def, raw, ctx)
    if (FIRST_CELLS.has(def.name)) {
      raw = raw.map((v) => (v instanceof RefMatrix ? v.map((x, r, c) => ctx.firstScalar(v.at(r, c))) : v))
      break
    }
  }
  const args: unknown[] = new Array(n)
  let lift = false
  for (let i = 0; i < n; i++) {
    const k = kindAt(def, i)
    const v = raw[i]
    switch (k) {
      case 'l':
        args[i] = v
        break
      case 'v':
      case 'e':
      case 'o': {
        const s = k === 'o' && v === MISSING ? (undefined as unknown as Scalar) : prepScalar(v as Value, ctx)
        if (s instanceof Matrix) lift = true
        args[i] = s
        break
      }
      case 'x':
      case 'y': {
        if (v === MISSING) {
          args[i] = k === 'x' ? ERR.NA : undefined
          break
        }
        const s = prepScalar(v as Value, ctx)
        if (s instanceof Matrix) {
          if (v instanceof RefValue) args[i] = ERR.VALUE
          else {
            lift = true
            args[i] = new Matrix(s.rows, s.cols, s.data.map((e) => (typeof e === 'boolean' ? ERR.VALUE : e)))
          }
        } else args[i] = typeof s === 'boolean' ? ERR.VALUE : s
        break
      }
      case 'z':
        if (v === MISSING) {
          if (i < def.min) return ERR.NA
          args[i] = undefined
        } else if (typeof v === 'boolean') return ERR.VALUE
        else args[i] = v
        break
      case 'b':
        args[i] = v === MISSING ? undefined : v
        break
      case 'r':
        if (v instanceof RefValue) args[i] = v
        else if (isErr(v)) return v as ErrorValue
        else return ERR.VALUE
        break
      default:
        args[i] = v === MISSING ? null : v
    }
  }
  if (!lift) {
    for (let i = 0; i < n; i++) if ('voxy'.includes(kindAt(def, i)) && isErr(args[i])) return args[i] as ErrorValue
    return callImpl(def, args, ctx)
  }
  // lifted application
  let R = 1
  let C = 1
  for (let i = 0; i < n; i++) {
    const a = args[i]
    if (a instanceof Matrix && 'veoxy'.includes(kindAt(def, i))) {
      R = Math.max(R, a.rows)
      C = Math.max(C, a.cols)
    }
  }
  const out: Scalar[] = new Array(R * C)
  const refs: (RefValue | undefined)[] | null = GIVES_REFERENCES.has(def.name) ? new Array(R * C) : null
  let anyRef = false
  const el: unknown[] = new Array(n)
  for (let r = 0; r < R; r++) {
    for (let c = 0; c < C; c++) {
      let err: Scalar | undefined
      for (let i = 0; i < n; i++) {
        const a = args[i]
        const k = kindAt(def, i)
        if (a instanceof Matrix && 'veoxy'.includes(k)) {
          const x = pick(a, r, c)
          el[i] = x === undefined ? ERR.NA : x
        } else el[i] = a
        if (err === undefined && 'voxy'.includes(k) && isErr(el[i])) err = el[i] as Scalar
      }
      if (err !== undefined) {
        out[r * C + c] = err
        continue
      }
      const res = callImpl(def, el.slice(), ctx)
      if (refs && res instanceof RefValue) {
        refs[r * C + c] = res
        out[r * C + c] = ERR.VALUE
        anyRef = true
      } else out[r * C + c] = ctx.firstScalar(res)
    }
  }
  if (refs && anyRef) return new RefMatrix(R, C, out, refs)
  return new Matrix(R, C, out)
}

/** Call a LambdaValue with evaluated args. */
export function invokeLambda(lam: LambdaValue, args: Value[], ctx: Ctx): Value {
  if (lam.builtin) {
    const def = getFunction(lam.builtin)
    if (!def || def.kinds.includes('l')) return ERR.VALUE
    if (args.length < def.min || args.length > def.max) return ERR.VALUE
    return applyFunction(def, args, ctx)
  }
  if (args.length > lam.params.length) return ERR.VALUE
  const scope = new Scope(lam.scope)
  for (let i = 0; i < lam.params.length; i++) scope.set(lam.params[i], i < args.length ? args[i] : MISSING)
  if (!lam.body) return ERR.VALUE
  return evalNode(lam.body, ctx.withScope(scope))
}

// ---------------------------------------------------------------------------
// Result normalisation
// ---------------------------------------------------------------------------

/** Convert a formula result into a Scalar or Matrix for writing into cells. */
export function finalizeResult(v: Value, ctx: Ctx): Scalar | Matrix {
  if (v instanceof RefValue) {
    const a = v.single
    if (!a) return ERR.VALUE
    if (a.r1 === a.r2 && a.c1 === a.c2) return ctx.host.readCell(a.sheetId, a.r1, a.c1)
    // guard against spilling absurdly large ranges (whole columns are clipped)
    return ctx.areaMatrix(a)
  }
  if (v instanceof Matrix) {
    if (v.rows === 0 || v.cols === 0) return ERR.CALC
    if (v.rows === 1 && v.cols === 1) return v.data[0]
    return v
  }
  if (v instanceof LambdaValue) return ERR.CALC
  if (v === MISSING) return null
  return v as Scalar
}

export { numEq, MAX_COLS, MAX_ROWS }

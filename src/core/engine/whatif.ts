/**
 * Substitution: what cells would show if some input cells held other values, without touching the
 * document. Data tables, Solver and scenario reports are built on it.
 *
 * It is an EngineHost over the real one. Cells the inputs can reach (the static dependency graph,
 * plus everything volatile: RAND in a data table draws a new number for each cell) are evaluated
 * here, on demand and at most once per trial; all other reads go to the engine, caches included.
 * Nothing is written, so a trial cannot leave traces and can stop anywhere.
 *
 * Differences to a real recalculation: a circular reference keeps the value the document shows.
 */
import { MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'
import type { ErrorValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { CellRef, FormulaEngine } from './engine'
import { Ctx, evalNode, finalizeResult, type EngineHost, type TableHit } from './evaluator'
import { isExternalFormula } from './fileformat'
import { FALLBACK, kernelOf, type Kernel } from './kernel'
import { parseFormula, type Node } from './parser'
import type { CritKey } from './rangecache'
import { instantiateShape, scanShape, shapeTemplate, type Shape } from './shape'
import { ERR, isErr, lookupEquals, Matrix, type Area, type Scalar } from './values'

/** Cells as sorted, disjoint runs of rows per column. */
class Region {
  private sheets = new Map<string, Map<number, { lo: number[]; hi: number[] }>>()

  has(sheetId: string, row: number, col: number): boolean {
    const runs = this.sheets.get(sheetId)?.get(col)
    if (!runs) return false
    const i = lastAtMost(runs.lo, row)
    return i >= 0 && runs.hi[i] >= row
  }

  meets(a: Area): boolean {
    const cols = this.sheets.get(a.sheetId)
    if (!cols) return false
    const hit = (runs: { lo: number[]; hi: number[] } | undefined) => {
      if (!runs) return false
      const i = lastAtMost(runs.lo, a.r2)
      return i >= 0 && runs.hi[i] >= a.r1
    }
    if (a.c2 - a.c1 < cols.size) {
      for (let c = a.c1; c <= a.c2; c++) if (hit(cols.get(c))) return true
      return false
    }
    for (const [c, runs] of cols) if (c >= a.c1 && c <= a.c2 && hit(runs)) return true
    return false
  }

  /** Add rows of a column; returns the runs that are new. */
  add(sheetId: string, col: number, lo: number, hi: number): [number, number][] {
    let cols = this.sheets.get(sheetId)
    if (!cols) this.sheets.set(sheetId, (cols = new Map()))
    let runs = cols.get(col)
    if (!runs) cols.set(col, (runs = { lo: [], hi: [] }))
    const fresh: [number, number][] = []
    let from = Math.max(0, lastAtMost(runs.lo, lo))
    if (from < runs.lo.length && runs.hi[from] < lo - 1) from++
    let to = from, at = lo, a = lo, b = hi
    while (to < runs.lo.length && runs.lo[to] <= hi + 1) {
      if (runs.lo[to] > at) fresh.push([at, runs.lo[to] - 1])
      at = Math.max(at, runs.hi[to] + 1)
      a = Math.min(a, runs.lo[to])
      b = Math.max(b, runs.hi[to])
      to++
    }
    if (at <= hi) fresh.push([at, hi])
    runs.lo.splice(from, to - from, a)
    runs.hi.splice(from, to - from, b)
    return fresh
  }
}

/** Index of the last entry <= x in a sorted list, or -1. */
function lastAtMost(list: number[], x: number): number {
  let a = 0, b = list.length
  while (a < b) {
    const m = (a + b) >> 1
    if (list[m] <= x) a = m + 1
    else b = m
  }
  return a - 1
}

interface Compiled {
  external: boolean
  kernel: Kernel | null
  pos: number[]
  /** Built on first use when there is a kernel. */
  ast: Node | null | undefined
  shape: Shape | null
  template: Node | null
  text: string
}

/** Nested evaluation deeper than this starts again from the innermost cell (long chains of formulas). */
const MAX_DEPTH = 120

export class Substitution implements EngineHost {
  readonly workbook: Workbook
  private region = new Region()
  private sheetNo = new Map<string, number>()
  private memo = new Map<number, Scalar>()
  private arrays = new Map<number, Scalar | Matrix>()
  private code = new Map<number, Compiled>()
  private busy = new Set<number>()
  private anchors: CellRef[] = []
  private depth = 0
  private need: CellRef | null = null
  private external = false
  private inputBounds = new Map<string, { maxRow: number; maxCol: number }>()
  /** Formula evaluations so far (diagnostics). */
  evaluations = 0

  constructor(readonly engine: FormulaEngine, private readonly inputs: readonly CellRef[], private readonly base: EngineHost = engine) {
    this.workbook = engine.workbook
    const queue: [string, number, number, number][] = []
    const reach = (sheetId: string, range: RangeAddress) => {
      const sheet = this.workbook.getSheet(sheetId)
      if (!sheet) return
      for (let col = range.start.col; col <= range.end.col; col++) {
        for (const [lo, hi] of this.region.add(sheetId, col, range.start.row, range.end.row)) queue.push([sheetId, col, lo, hi])
      }
    }
    for (const i of inputs) {
      reach(i.sheetId, { start: i, end: i })
      const b = this.inputBounds.get(i.sheetId) ?? { maxRow: -1, maxCol: -1 }
      this.inputBounds.set(i.sheetId, { maxRow: Math.max(b.maxRow, i.row), maxCol: Math.max(b.maxCol, i.col) })
    }
    const boxes = new Map<string, RangeAddress[]>()
    for (const b of engine.arrayBoxes()) {
      const k = `${b.sheetId}|${b.range.start.col}`
      const list = boxes.get(k)
      if (list) list.push(b.range)
      else boxes.set(k, [b.range])
    }
    for (const v of engine.volatileCells()) reach(v.sheetId, { start: v, end: v })
    for (let q = queue.pop(); q; q = queue.pop()) {
      const [sheetId, col, lo, hi] = q
      // The cells of an array formula or a spill hang on its first cell.
      for (const box of boxes.get(`${sheetId}|${col}`) ?? []) {
        if (box.start.row < lo || box.start.row > hi) continue
        this.anchors.push({ sheetId, ...box.start })
        reach(sheetId, box)
      }
      for (const d of engine.getRangeDependents(sheetId, { start: { row: lo, col }, end: { row: hi, col } }, true)) reach(d.sheetId, d.range)
    }
  }

  /** Whether the inputs can change this cell. */
  affects(c: CellRef): boolean {
    return this.region.has(c.sheetId, c.row, c.col)
  }

  /** Start a trial with these values in the input cells. */
  set(values: readonly Scalar[]): this {
    this.memo.clear()
    this.arrays.clear()
    this.inputs.forEach((c, i) => this.memo.set(this.key(c.sheetId, c.row, c.col), values[i] ?? null))
    return this
  }

  /** What a cell shows in this trial. */
  value(cell: CellRef): Scalar {
    const stack = [cell]
    let v: Scalar = null
    while (stack.length) {
      const c = stack[stack.length - 1]
      this.depth = 0
      this.need = null
      try {
        v = this.readCell(c.sheetId, c.row, c.col)
        stack.pop()
      } catch (e) {
        if (e !== this || !this.need) throw e
        this.busy.clear()
        stack.push(this.need)
      }
    }
    return v
  }

  private key(sheetId: string, row: number, col: number): number {
    let n = this.sheetNo.get(sheetId)
    if (n === undefined) this.sheetNo.set(sheetId, (n = this.sheetNo.size))
    return (n * MAX_ROWS + row) * MAX_COLS + col
  }

  readCell(sheetId: string, row: number, col: number): Scalar {
    if (!this.region.has(sheetId, row, col)) {
      if (this.anchors.length) {
        const v = this.grown(sheetId, row, col)
        if (v !== undefined) return v
      }
      return this.base.readCell(sheetId, row, col)
    }
    const k = this.key(sheetId, row, col)
    const known = this.memo.get(k)
    if (known !== undefined) return known
    const cell = this.workbook.getSheet(sheetId)?.cells.peek(row * MAX_COLS + col)
    let v: Scalar
    const box = cell?.arrayRange
    if (!cell) v = this.grown(sheetId, row, col) ?? null
    else if (box) v = this.member(sheetId, box, row, col)
    else if (cell.formula !== undefined) {
      const r = this.array(sheetId, row, col)
      v = r instanceof Matrix ? (r.data.length ? r.data[0] : ERR.CALC) : r
      if (v === null) v = 0
    } else if (cell.spillParent) v = this.grown(sheetId, row, col) ?? null
    else v = this.base.readCell(sheetId, row, col)
    this.memo.set(k, v)
    return v
  }

  /** A cell of a legacy array formula. */
  private member(sheetId: string, box: RangeAddress, row: number, col: number): Scalar {
    const m = this.array(sheetId, box.start.row, box.start.col)
    if (!(m instanceof Matrix)) return m ?? 0
    const r = m.rows === 1 ? 0 : row - box.start.row, c = m.cols === 1 ? 0 : col - box.start.col
    return r < m.rows && c < m.cols ? m.get(r, c) ?? 0 : ERR.NA
  }

  /** The value a spill puts into a cell in this trial (its size can differ from the one shown). */
  private grown(sheetId: string, row: number, col: number): Scalar | undefined {
    for (const a of this.anchors) {
      if (a.sheetId !== sheetId || row < a.row || col < a.col || (row === a.row && col === a.col)) continue
      if (this.busy.has(this.key(sheetId, a.row, a.col))) continue
      const cell = this.workbook.getSheet(sheetId)?.cells.peek(a.row * MAX_COLS + a.col)
      if (!cell || cell.arrayRange) continue
      const m = this.array(sheetId, a.row, a.col)
      if (m instanceof Matrix && row - a.row < m.rows && col - a.col < m.cols) return m.get(row - a.row, col - a.col) ?? 0
    }
    return undefined
  }

  /** The whole result of the formula in a cell. */
  private array(sheetId: string, row: number, col: number): Scalar | Matrix {
    const k = this.key(sheetId, row, col)
    const done = this.arrays.get(k)
    if (done !== undefined) return done
    const shown = () => this.base.readCell(sheetId, row, col)
    if (this.busy.has(k)) return shown()
    if (this.depth >= MAX_DEPTH) {
      this.need = { sheetId, row, col }
      throw this
    }
    const code = this.compile(k, sheetId, row, col)
    if (code.external || this.engine.getBlockedSpill(sheetId, row, col)) return shown()
    this.busy.add(k)
    this.depth++
    this.evaluations++
    const before = this.external
    this.external = false
    let v: Scalar | Matrix
    try {
      const fast = code.kernel ? code.kernel({ host: this, sheetId, pos: code.pos }) : FALLBACK
      if (fast !== FALLBACK) v = fast as Scalar
      else {
        if (code.ast === undefined) code.ast = code.template ? instantiateShape(code.template, code.shape!) : tryParse(code.text)
        const ctx = new Ctx(this, sheetId, row, col)
        v = code.ast ? finalizeResult(evalNode(code.ast, ctx), ctx) : ERR.NAME
      }
      if (this.external) v = shown()
    } catch (e) {
      if (isErr(e)) v = e
      else if (e instanceof RangeError) v = ERR.CALC
      else throw e
    }
    this.external = before
    // (a function that catches everything must not swallow the restart)
    if (this.need) throw this
    this.busy.delete(k)
    this.depth--
    this.arrays.set(k, v)
    // One that shows a single value now can spill in a trial; readers come to its first cell first.
    if (v instanceof Matrix && !this.workbook.getSheet(sheetId)?.getCell(row, col)?.arrayRange && !this.anchors.some((a) => a.sheetId === sheetId && a.row === row && a.col === col)) this.anchors.push({ sheetId, row, col })
    return v
  }

  private compile(k: number, sheetId: string, row: number, col: number): Compiled {
    const known = this.code.get(k)
    if (known) return known
    const text = this.engine.getFormula(sheetId, row, col) ?? ''
    const shape = scanShape(text)
    const template = shape && shapeTemplate(text, shape)
    const c: Compiled = { external: isExternalFormula(text), kernel: template ? kernelOf(template) : null, pos: [], ast: undefined, shape, template, text }
    if (c.kernel) for (const r of shape!.refs) c.pos.push(r.r1, r.c1, r.r2, r.c2)
    this.code.set(k, c)
    return c
  }

  // ----- the rest of EngineHost ------------------------------------------------

  sheetIdByName(name: string): string | undefined { return this.base.sheetIdByName(name) }
  sheetIdsBetween(a: string, b: string): string[] | undefined { return this.base.sheetIdsBetween(a, b) }
  findTable(name: string): TableHit | undefined { return this.base.findTable(name) }
  tableAt(sheetId: string, row: number, col: number): TableHit | undefined { return this.base.tableAt(sheetId, row, col) }
  getFormula(sheetId: string, row: number, col: number): string | undefined { return this.base.getFormula(sheetId, row, col) }
  formulaHidden(sheetId: string, row: number, col: number): boolean { return this.base.formulaHidden(sheetId, row, col) }
  isRowHidden(sheetId: string, row: number): boolean { return this.base.isRowHidden(sheetId, row) }
  now(): number { return this.base.now() }
  random(): number { return this.base.random() }

  lookupName(name: string, sheetId: string): { ast: Node | null } | undefined {
    const hit = this.engine.lookupNameQuietly(name, sheetId)
    if (hit?.external) this.external = true
    return hit
  }

  bounds(sheetId: string): { maxRow: number; maxCol: number } {
    const b = this.base.bounds(sheetId), i = this.inputBounds.get(sheetId)
    return i ? { maxRow: Math.max(b.maxRow, i.maxRow), maxCol: Math.max(b.maxCol, i.maxCol) } : b
  }

  openEnd(area: Area): { r2: number; c2: number } {
    const e = this.base.openEnd?.(area) ?? { r2: Math.max(area.r1, this.bounds(area.sheetId).maxRow), c2: Math.max(area.c1, this.bounds(area.sheetId).maxCol) }
    let { r2, c2 } = e
    for (const i of this.inputs) {
      if (i.sheetId !== area.sheetId || i.row < area.r1 || i.row > area.r2 || i.col < area.c1 || i.col > area.c2) continue
      if (area.r2 === MAX_ROWS - 1) r2 = Math.max(r2, i.row)
      if (area.c2 === MAX_COLS - 1) c2 = Math.max(c2, i.col)
    }
    return { r2, c2 }
  }

  spillArea(sheetId: string, row: number, col: number): Area | ErrorValue {
    if (!this.region.has(sheetId, row, col)) return this.base.spillArea(sheetId, row, col)
    const m = this.array(sheetId, row, col)
    return m instanceof Matrix ? { sheetId, r1: row, c1: col, r2: row + m.rows - 1, c2: col + m.cols - 1 } : { sheetId, r1: row, c1: col, r2: row, c2: col }
  }

  /** The cells of a one-row or one-column area up to the used part of the sheet. */
  private line(area: Area, len = Infinity): Scalar[] {
    const b = this.bounds(area.sheetId), down = area.c1 === area.c2
    const n = Math.min(len, down ? Math.min(area.r2, b.maxRow) - area.r1 + 1 : Math.min(area.c2, b.maxCol) - area.c1 + 1)
    return Array.from({ length: Math.max(0, n) }, (_, i) => (down ? this.readCell(area.sheetId, area.r1 + i, area.c1) : this.readCell(area.sheetId, area.r1, area.c1 + i)))
  }

  exactMatch(area: Area, target: Scalar, last: boolean): number {
    if (this.base.exactMatch && !this.region.meets(area)) return this.base.exactMatch(area, target, last)
    const v = this.line(area)
    return last ? v.findLastIndex((x) => x !== null && lookupEquals(x, target)) : v.findIndex((x) => x !== null && lookupEquals(x, target))
  }

  lookupValues(area: Area, len: number): Scalar[] {
    return this.base.lookupValues && !this.region.meets(area) ? this.base.lookupValues(area, len) : this.line({ ...area }, len)
  }

  criteriaCandidates(area: Area, rows: number, cols: number, key: CritKey): ArrayLike<number> {
    if (this.base.criteriaCandidates && !this.region.meets(area)) return this.base.criteriaCandidates(area, rows, cols, key)
    return Array.from({ length: rows * cols }, (_, i) => i)
  }

  gridValues(area: Area, rows: number, cols: number): Scalar[] | null {
    return this.region.meets(area) ? null : this.base.gridValues?.(area, rows, cols) ?? null
  }

  memoResult(areas: Area[], key: string, compute: () => number | ErrorValue): number | ErrorValue {
    return this.base.memoResult && !areas.some((a) => this.region.meets(a)) ? this.base.memoResult(areas, key, compute) : compute()
  }
}

function tryParse(text: string): Node | null {
  try {
    return parseFormula(text)
  } catch {
    return null
  }
}

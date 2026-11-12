/**
 * FormulaEngine: dependency graph + incremental recalculation for a Workbook.
 *
 * Graph model
 *  - Every formula cell is an FNode. Precedent cells are indexed in reverse on
 *    the *target* sheet: single-cell refs in `cellDeps`, ranges as shared
 *    RangeGroups in a bucketed RangeIndex (whole columns stay one vertex).
 *  - Vertices = FNodes + RangeGroups. Edges: cell -> formulas using it,
 *    cell -> groups containing it, group -> formulas using the group.
 *
 * Recalculation
 *  - Changed cells/formulas seed an iterative Tarjan SCC traversal over the
 *    reachable subgraph; that marks everything downstream dirty and yields a
 *    topological evaluation order. Cyclic SCCs are circular references (0 +
 *    flagged, or iterated when wb.props.iterativeCalc is enabled).
 *  - Reads of dirty formulas during evaluation recalc them on demand, which
 *    keeps dynamic references (INDIRECT/OFFSET) and spill growth correct.
 *  - Dynamic-array results spill into neighbouring cells (cell.spillParent);
 *    if blocked the anchor shows #SPILL!.
 *
 * Scale
 *  - Formulas are parsed once per shape (shape.ts: the text with its plain references
 *    abstracted), and each shape's dependency plan is worked out once, so building the
 *    graph for 800k filled-down formulas costs a scan per formula, not a parse.
 *  - Inserting/deleting rows or columns rebuilds the graph but keeps cached values (cells move
 *    with the formulas that reference them) and only recalculates what the band can change
 *    (rebuildForBand).
 */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import { nowSerial } from '../model/dates'
import type { Cell, CellValue, DefinedName, ErrorValue, StructuralChange } from '../model/types'
import type { ChangeSet, Workbook, WorkbookEngine } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import { RangeGroup, RangeIndex, type TarjanFields } from './depindex'
import { Ctx, evalNode, finalizeResult, resolveStructured, type EngineHost, type TableHit } from './evaluator'
import { FormulaSyntaxError, parseFormula, type Node } from './parser'
import { ERR, isErr, lookupKey, Matrix, type Area, type Scalar } from './values'
import { getFunction } from './functions/registry'
import { adjustFormulaText, translateFormulaText } from './adjust'
import { instantiateShape, scanShape, shapeTemplate } from './shape'
import type { RefInfo } from './tokenizer'

/**
 * Precedents of a formula shape, worked out once from its template AST: the indexes (in source
 * order) of the references that register as dependencies, plus the node flags. Null when the
 * template needs the general walk (names, tables, LAMBDA calls, spill refs, unknown functions).
 */
interface DepPlan {
  refs: number[]
  volatile: boolean
  usesHidden: boolean
  positional: boolean
  errRef: boolean
}
const depPlans = new WeakMap<Node, DepPlan | null>()

function depPlan(t: Node): DepPlan | null {
  let p = depPlans.get(t)
  if (p !== undefined) return p
  const plan: DepPlan = { refs: [], volatile: false, usesHidden: false, positional: false, errRef: false }
  let idx = 0
  const walk = (node: Node): boolean => {
    switch (node.type) {
      case 'ref':
        plan.refs.push(idx++)
        return true
      case 'func': {
        const def = getFunction(node.name)
        if (!def) return false
        if (def.volatile) plan.volatile = true
        if (def.usesHidden) plan.usesHidden = true
        if (def.refOnly) plan.positional = true
        for (const a of node.args) {
          if (def.refOnly && a.type === 'ref') {
            idx++ // a reference argument, not a dependency (counted to keep indexes aligned)
            continue
          }
          if (!walk(a)) return false
        }
        return true
      }
      case 'unary':
      case 'postfix':
        return walk(node.arg)
      case 'bin':
        return walk(node.left) && walk(node.right)
      case 'union':
        return node.items.every(walk)
      case 'err':
        if (node.code === '#REF!') plan.errRef = true
        return true
      case 'name':
      case 'struct':
      case 'call':
      case 'spill':
        return false
      default:
        return true
    }
  }
  p = walk(t) ? plan : null
  depPlans.set(t, p)
  return p
}
import './functions'

// ---------------------------------------------------------------------------
// Graph structures
// ---------------------------------------------------------------------------

interface Rect {
  ss: SheetState
  r1: number
  c1: number
  r2: number
  c2: number
}

export class FNode implements TarjanFields {
  ast: Node | null = null
  parseError: string | null = null
  /** Single-cell precedents as flat [sheet, key, sheet, key, ...] pairs (null: none). */
  cellDeps: (SheetState | number)[] | null = null
  /** Range precedents as flat [sheet, group, ...] pairs (null: none). */
  groups: (SheetState | RangeGroup<FNode>)[] | null = null
  volatile = false
  usesHidden = false
  /** Uses a function whose result depends on reference geometry, not values (ROW, ROWS, FORMULATEXT, ...). */
  positional = false
  /** Reads a defined name / LET variable / user LAMBDA. */
  usesName = false
  /** Reads a table (structured reference or table name). */
  usesTable = false
  /** Contains a #REF! reference (or one to a missing sheet). */
  errRef = false
  dirty = false
  computing = false
  iterMember = false
  removed = false
  /** Inclusive end of the current spill (anchor is row/col). */
  spill: { r2: number; c2: number } | null = null
  /** Intended spill extent while blocked (#SPILL!). */
  blockedArea: { r2: number; c2: number } | null = null
  arrayRange: RangeAddress | undefined
  circular = false
  tPass = 0
  tIdx = 0
  tLow = 0
  tOn = false
  tSelf = 0
  constructor(
    readonly ss: SheetState,
    readonly key: number,
    readonly row: number,
    readonly col: number,
    readonly formula: string
  ) {}
}

type Vertex = FNode | RangeGroup<FNode>

export class SheetState {
  readonly nodes = new Map<number, FNode>()
  /** Referenced cell key -> the formula using it, or a set when several do (most cells have one). */
  readonly cellDeps = new Map<number, FNode | Set<FNode>>()
  readonly ranges = new RangeIndex<FNode>()
  /** spill child cell key -> anchor node */
  readonly spillOwner = new Map<number, FNode>()
  maxRow = -1
  maxCol = -1
  constructor(readonly sheet: Sheet) {}
  get id(): string {
    return this.sheet.id
  }
  touch(row: number, col: number): void {
    if (row > this.maxRow) this.maxRow = row
    if (col > this.maxCol) this.maxCol = col
  }
}

export interface EngineOptions {
  /** Override the clock (Excel serial) — useful for tests. */
  now?: () => number
  /** Override the random source — useful for tests. */
  random?: () => number
}

export interface CellRef {
  sheetId: string
  row: number
  col: number
}

export interface PrecedentRef {
  sheetId: string
  range: RangeAddress
}

const key = (row: number, col: number) => row * MAX_COLS + col

// ---------------------------------------------------------------------------
// Engine
// ---------------------------------------------------------------------------

export class FormulaEngine implements WorkbookEngine, EngineHost {
  readonly workbook: Workbook
  options: EngineOptions
  private states = new Map<string, SheetState>()
  private sheetByName = new Map<string, string>()
  private sheetSig = new Map<string, string>()
  private nameMap = new Map<string, { def: DefinedName; ast: Node | null }>()
  private tableMap = new Map<string, TableHit>()
  private volatile = new Set<FNode>()
  private blocked = new Set<FNode>()
  private circular = new Set<FNode>()
  private pendingSeeds = new Set<FNode>()
  private pendingRects: Rect[] = []
  private pass = 0
  private lateRects: Rect[] = []
  private circularHit = false
  private evalDepth = 0
  /** Sheet state of the last readCell (formulas mostly read their own sheet). Reset by buildGraph. */
  private lastRead: SheetState | undefined
  /** Exact-match lookup indexes (VLOOKUP/MATCH/XLOOKUP), invalidated by writes/dirtiness inside their area. */
  private lookupCache = new Map<string, { sheetId: string; r1: number; c1: number; r2: number; c2: number; index: Map<string, number> }>()
  /** Number of formula evaluations performed (diagnostics / tests). */
  evaluations = 0

  constructor(wb: Workbook, options: EngineOptions = {}) {
    this.workbook = wb
    this.options = options
    // Expose the WorkbookEngine contract as own, bound properties so that code which
    // copies the engine object (e.g. `{ ...wb.engine, translateFormula }` in tests) keeps working.
    const self = this as unknown as Record<string, unknown>
    for (const k of ['onChange', 'rebuild', 'recalculate', 'adjustFormula', 'translateFormula', 'evaluate', 'validate']) {
      self[k] = (self[k] as (...a: unknown[]) => unknown).bind(this)
    }
  }

  // =========================================================================
  // WorkbookEngine
  // =========================================================================

  rebuild(): void {
    this.recalcFrom(this.buildGraph().nodes, [])
  }

  /**
   * After inserting/deleting rows or columns, every cell moved together with the formulas that
   * reference it, so cached values stay valid. Rebuild the graph (cheap: one parse per formula
   * shape) but only recalculate what the band can change: formulas whose references touch the
   * band's edge (ranges that grew or shrank, refs restored by undo), #REF! formulas, positional
   * functions, spills, tables, names (when they changed) and any cells edited in the same step.
   * The edge region covers both directions, so it also handles undo/redo and rollbacks.
   */
  private rebuildForBand(band: Extract<StructuralChange, { kind: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols' }>, cs: ChangeSet): void {
    const { nodes, spillAnchors } = this.buildGraph()
    const ss = this.states.get(band.sheetId)!
    const rows = band.kind === 'insertRows' || band.kind === 'deleteRows'
    const d = band.count
    // Direction of what actually happened: undo and rollback reverse the recorded change.
    const reversed = (cs.origin === 'undo') !== !!cs.rolledBack
    const inserted = (band.kind === 'insertRows' || band.kind === 'insertCols') !== reversed
    const max = (rows ? MAX_ROWS : MAX_COLS) - 1
    // Inserted lines: references into them (ranges that grew; refs restored by undoing a delete).
    // Deleted lines: ranges across the seam [at-1, at] (they shrank); deleted single refs are #REF!.
    const lo = inserted ? band.at : Math.max(0, band.at - 1)
    const hi = Math.min(inserted ? band.at + d - 1 : band.at, max)
    const seeds = new Set<FNode>()
    const alt = (st: SheetState, r: number, c: number, fn: (r: number, c: number) => void) => {
      fn(r, c)
      if (st !== ss) return
      if (rows) {
        fn(r + d, c)
        fn(r - d, c)
      } else {
        fn(r, c + d)
        fn(r, c - d)
      }
    }
    // Spill anchors, from the spill cells' (possibly pre-shift) anchor addresses.
    for (let i = 0; i < spillAnchors.length; i += 2) {
      const st = spillAnchors[i] as SheetState
      const k = spillAnchors[i + 1] as number
      const r = Math.floor(k / MAX_COLS)
      alt(st, r, k - r * MAX_COLS, (ar, ac) => {
        const a = ar >= 0 && ac >= 0 ? st.nodes.get(key(ar, ac)) : undefined
        if (a) seeds.add(a)
      })
    }
    for (const n of nodes) {
      if (n.errRef || n.positional || n.usesTable || n.arrayRange || (cs.names && n.usesName)) seeds.add(n)
      else if (n.ss === ss && (rows ? n.row : n.col) >= lo && (rows ? n.row : n.col) <= hi) seeds.add(n)
      else {
        const v = n.ss.sheet.cells.get(n.key)?.value
        if (isErr(v) && v.code === '#SPILL!') seeds.add(n)
      }
    }
    const starts: Vertex[] = [...seeds]
    const r1 = rows ? lo : 0
    const r2 = rows ? hi : MAX_ROWS - 1
    const c1 = rows ? 0 : lo
    const c2 = rows ? MAX_COLS - 1 : hi
    if (inserted) this.dependentsOfRect({ ss, r1, c1, r2, c2 }, starts)
    else ss.ranges.queryRect(r1, c1, r2, c2, (g) => starts.push(g))
    // Other edits in the same step: their keys may be in pre- or post-shift coordinates.
    const rects: Rect[] = []
    for (const [sheetId, keys] of cs.cells) {
      const st = this.states.get(sheetId)
      if (!st) continue
      for (const k of keys) {
        const r = Math.floor(k / MAX_COLS)
        alt(st, r, k - r * MAX_COLS, (ar, ac) => {
          if (ar < 0 || ac < 0 || ar >= MAX_ROWS || ac >= MAX_COLS) return
          const node = st.nodes.get(key(ar, ac))
          if (node) starts.push(node)
          rects.push({ ss: st, r1: ar, c1: ac, r2: ar, c2: ac })
        })
      }
    }
    this.recalcFrom(starts, rects)
  }

  /** Rebuild sheet states, names, tables and the dependency graph from the workbook (no recalc). */
  private buildGraph(): { nodes: FNode[]; spillAnchors: (SheetState | number)[] } {
    const wb = this.workbook
    this.lastRead = undefined
    this.states.clear()
    this.lookupCache.clear()
    this.volatile.clear()
    this.blocked.clear()
    this.circular.clear()
    this.pendingSeeds.clear()
    this.pendingRects = []
    this.sheetByName.clear()
    this.sheetSig.clear()
    const anchorKeys: (SheetState | number)[] = []
    // One pass over every cell: drop stale spill values and collect the formula cells (nodes are
    // created after names and tables are known). No copy of the cell map: deletions are deferred.
    const fSheets: SheetState[] = []
    const fKeys: number[] = []
    const fCells: Cell[] = []
    for (const sheet of wb.sheets) {
      const ss = new SheetState(sheet)
      this.states.set(sheet.id, ss)
      this.sheetByName.set(sheet.name.toLowerCase(), sheet.id)
      this.sheetSig.set(sheet.id, this.signature(sheet))
      let stale: number[] | null = null
      for (const [k, cell] of sheet.cells) {
        if (cell.formula !== undefined) {
          fSheets.push(ss)
          fKeys.push(k)
          fCells.push(cell)
        } else if (cell.spillParent !== undefined) {
          anchorKeys.push(ss, key(cell.spillParent.row, cell.spillParent.col))
          if (cell.styleId) {
            cell.value = null
            delete cell.spillParent
          } else (stale ??= []).push(k)
        }
      }
      if (stale) for (const k of stale) sheet.cells.delete(k)
      const b = sheet.cells.bounds()
      if (b) ss.touch(b.end.row, b.end.col)
    }
    this.buildNames()
    this.buildTables()
    const all: FNode[] = []
    for (let i = 0; i < fKeys.length; i++) {
      const k = fKeys[i]
      const cell = fCells[i]
      const r = Math.floor(k / MAX_COLS)
      const c = k - r * MAX_COLS
      if (isArrayMember(cell, r, c)) continue
      all.push(this.createNode(fSheets[i], k, r, c, cell))
    }
    // [sheet, anchor key, ...] as recorded on the spill cells (stale after a band shift)
    return { nodes: all, spillAnchors: anchorKeys }
  }

  onChange(cs: ChangeSet): void {
    if (cs.sheetList || cs.names || cs.structural.length) {
      const band = !cs.sheetList && cs.structural.length === 1 ? cs.structural[0] : null
      if (
        band &&
        (band.kind === 'insertRows' || band.kind === 'deleteRows' || band.kind === 'insertCols' || band.kind === 'deleteCols') &&
        this.states.has(band.sheetId) &&
        !this.circular.size &&
        !this.pendingSeeds.size &&
        !this.pendingRects.length &&
        !this.workbook.props.iterativeCalc &&
        this.workbook.props.calcMode !== 'manual'
      )
        this.rebuildForBand(band, cs)
      else this.rebuild()
      return
    }
    const seeds = new Set<FNode>()
    const rects: Rect[] = []
    for (const id of cs.sheetProps) {
      const ss = this.states.get(id)
      if (!ss) {
        this.rebuild()
        return
      }
      const sig = this.signature(ss.sheet)
      const prev = this.sheetSig.get(id)
      if (sig !== prev) {
        if (prev && prev.split('\u0001')[0] === sig.split('\u0001')[0] && prev.split('\u0001')[1] === sig.split('\u0001')[1]) {
          // only merges changed: re-check spills on this sheet
          this.sheetSig.set(id, sig)
          for (const n of ss.nodes.values()) if (n.spill || n.blockedArea) seeds.add(n)
        } else {
          this.rebuild()
          return
        }
      }
    }
    for (const [sheetId, keys] of cs.cells) {
      const ss = this.states.get(sheetId)
      if (!ss) {
        this.rebuild()
        return
      }
      for (const k of keys) this.cellChanged(ss, k, seeds, rects)
    }
    if (cs.layout.size) {
      // hidden rows changed: SUBTOTAL/AGGREGATE may need recalculation
      for (const st of this.states.values()) for (const n of st.nodes.values()) if (n.usesHidden) seeds.add(n)
    }
    if (!seeds.size && !rects.length) return
    if (this.workbook.props.calcMode === 'manual') {
      for (const n of seeds) {
        if (n.removed) continue
        n.dirty = true
        this.compute(n)
        this.pendingSeeds.add(n)
      }
      for (const r of rects) this.pendingRects.push(r)
      return
    }
    this.recalcFrom([...seeds], rects)
  }

  recalculate(full = false): void {
    if (full) {
      const all: FNode[] = []
      for (const ss of this.states.values()) for (const n of ss.nodes.values()) all.push(n)
      this.pendingSeeds.clear()
      this.pendingRects = []
      this.recalcFrom(all, [])
      return
    }
    const seeds = [...this.pendingSeeds].filter((n) => !n.removed)
    const rects = this.pendingRects
    this.pendingSeeds.clear()
    this.pendingRects = []
    this.recalcFrom(seeds, rects)
  }

  adjustFormula(formula: string, formulaSheetId: string, change: StructuralChange): string {
    return adjustFormulaText(formula, formulaSheetId, change, this.workbook)
  }

  translateFormula(formula: string, from: CellAddress, to: CellAddress): string {
    return translateFormulaText(formula, from, to)
  }

  evaluate(formula: string, sheetId: string, at: CellAddress): CellValue | CellValue[][] {
    const f = formula.startsWith('=') ? formula.slice(1) : formula
    let ast: Node
    try {
      ast = parseFormula(f)
    } catch {
      return ERR.NAME
    }
    if (!this.states.has(sheetId)) return ERR.REF
    const ctx = new Ctx(this, sheetId, at.row, at.col)
    try {
      // mirror what a cell holding this formula would show (blank -> 0)
      const v = finalizeResult(evalNode(ast, ctx), ctx)
      return v instanceof Matrix ? v.toRows().map((r) => r.map((x) => (x === null ? 0 : x))) : v === null ? 0 : v
    } catch (e) {
      if (isErr(e)) return e
      return ERR.VALUE
    }
  }

  /**
   * Evaluate a rule formula written relative to `anchor` (e.g. the top-left cell of a
   * conditional-format or data-validation range) for cell `at`: relative references are
   * shifted by (at - anchor) first, exactly like Excel applies CF/validation rules.
   */
  evaluateRelative(formula: string, sheetId: string, anchor: CellAddress, at: CellAddress): CellValue | CellValue[][] {
    const f = formula.startsWith('=') ? formula.slice(1) : formula
    return this.evaluate(translateFormulaText(f, anchor, at), sheetId, at)
  }

  validate(formula: string): string | null {
    const f = formula.startsWith('=') ? formula.slice(1) : formula
    try {
      parseFormula(f)
      return null
    } catch (e) {
      if (e instanceof FormulaSyntaxError) return `${e.message} (at character ${e.position + 1})`
      return String(e)
    }
  }

  // =========================================================================
  // Extra public API (UI / Claude tools)
  // =========================================================================

  /** Cells currently flagged as part of a circular reference. */
  getCircularReferences(): CellRef[] {
    return [...this.circular].filter((n) => !n.removed).map((n) => ({ sheetId: n.ss.id, row: n.row, col: n.col }))
  }

  /** Direct precedents of a formula cell (for trace-precedents arrows). */
  getPrecedents(sheetId: string, row: number, col: number): PrecedentRef[] {
    const n = this.states.get(sheetId)?.nodes.get(key(row, col))
    if (!n) return []
    const out: PrecedentRef[] = []
    const seen = new Set<string>()
    const cd = n.cellDeps ?? []
    for (let i = 0; i < cd.length; i += 2) {
      const ss = cd[i] as SheetState
      const k = cd[i + 1] as number
      const id = `${ss.id}:${k}`
      if (seen.has(id)) continue
      seen.add(id)
      const r = Math.floor(k / MAX_COLS)
      const c = k - r * MAX_COLS
      out.push({ sheetId: ss.id, range: { start: { row: r, col: c }, end: { row: r, col: c } } })
    }
    const gs = n.groups ?? []
    for (let i = 0; i < gs.length; i += 2) {
      const ss = gs[i] as SheetState
      const g = gs[i + 1] as RangeGroup<FNode>
      const id = `${ss.id}:${g.key}`
      if (seen.has(id)) continue
      seen.add(id)
      out.push({ sheetId: ss.id, range: { start: { row: g.r1, col: g.c1 }, end: { row: g.r2, col: g.c2 } } })
    }
    return out
  }

  /** Formula cells that directly depend on a cell (for trace-dependents arrows). */
  getDependents(sheetId: string, row: number, col: number): CellRef[] {
    const ss = this.states.get(sheetId)
    if (!ss) return []
    const set = new Set<FNode>()
    const e = ss.cellDeps.get(key(row, col))
    if (e instanceof FNode) set.add(e)
    else e?.forEach((n) => set.add(n))
    ss.ranges.queryCell(row, col, (g) => g.deps.forEach((n) => set.add(n)))
    return [...set].map((n) => ({ sheetId: n.ss.id, row: n.row, col: n.col }))
  }

  /** The spill range anchored at a cell, if it currently spills. */
  getSpillRange(sheetId: string, row: number, col: number): RangeAddress | null {
    const n = this.states.get(sheetId)?.nodes.get(key(row, col))
    if (!n?.spill) return null
    return { start: { row, col }, end: { row: n.spill.r2, col: n.spill.c2 } }
  }

  /** Whether a formula's spill is blocked (#SPILL!), and the area it wants. */
  getBlockedSpill(sheetId: string, row: number, col: number): RangeAddress | null {
    const n = this.states.get(sheetId)?.nodes.get(key(row, col))
    if (!n?.blockedArea) return null
    return { start: { row, col }, end: { row: n.blockedArea.r2, col: n.blockedArea.c2 } }
  }

  /** Syntax error message for a formula cell that failed to parse. */
  getParseError(sheetId: string, row: number, col: number): string | null {
    return this.states.get(sheetId)?.nodes.get(key(row, col))?.parseError ?? null
  }

  /** Number of formula cells tracked. */
  get formulaCount(): number {
    let n = 0
    for (const ss of this.states.values()) n += ss.nodes.size
    return n
  }

  // =========================================================================
  // EngineHost
  // =========================================================================

  readCell(sheetId: string, row: number, col: number): Scalar {
    let ss = this.lastRead
    if (ss === undefined || ss.sheet.id !== sheetId) {
      ss = this.states.get(sheetId)
      if (ss === undefined) return ERR.REF
      this.lastRead = ss
    }
    const k = row * MAX_COLS + col
    const cells = ss.sheet.cells
    const cell = cells.get(k)
    if (cell === undefined) return null
    if (cell.formula !== undefined) {
      const n = ss.nodes.get(k)
      if (n !== undefined) {
        if (n.dirty) {
          this.ensure(n)
          return cells.get(k)?.value ?? null
        }
      } else {
        const o = ss.spillOwner.get(k)
        if (o !== undefined && o.dirty) {
          this.ensure(o)
          return cells.get(k)?.value ?? null
        }
      }
      return cell.value
    }
    if (cell.spillParent !== undefined) {
      const o = ss.spillOwner.get(k)
      if (o !== undefined && o.dirty) {
        this.ensure(o)
        return cells.get(k)?.value ?? null
      }
    }
    return cell.value
  }

  sheetIdByName(name: string): string | undefined {
    return this.sheetByName.get(name.toLowerCase())
  }

  sheetIdsBetween(a: string, b: string): string[] | undefined {
    const ia = this.workbook.sheets.findIndex((s) => s.name.toLowerCase() === a.toLowerCase())
    const ib = this.workbook.sheets.findIndex((s) => s.name.toLowerCase() === b.toLowerCase())
    if (ia < 0 || ib < 0) return undefined
    const lo = Math.min(ia, ib)
    const hi = Math.max(ia, ib)
    return this.workbook.sheets.slice(lo, hi + 1).map((s) => s.id)
  }

  bounds(sheetId: string): { maxRow: number; maxCol: number } {
    const ss = this.states.get(sheetId)
    return ss ? { maxRow: ss.maxRow, maxCol: ss.maxCol } : { maxRow: -1, maxCol: -1 }
  }

  lookupName(name: string, sheetId: string): { ast: Node | null } | undefined {
    const u = name.toUpperCase()
    return this.nameMap.get(`${sheetId}|${u}`) ?? this.nameMap.get(`|${u}`)
  }

  findTable(name: string): TableHit | undefined {
    return this.tableMap.get(name.toUpperCase())
  }

  tableAt(sheetId: string, row: number, col: number): TableHit | undefined {
    const sheet = this.states.get(sheetId)?.sheet
    if (!sheet) return undefined
    const t = sheet.props.tables.find(
      (x) => row >= x.range.start.row && row <= x.range.end.row && col >= x.range.start.col && col <= x.range.end.col
    )
    return t ? { sheetId, table: t } : undefined
  }

  spillArea(sheetId: string, row: number, col: number): Area | ErrorValue {
    const ss = this.states.get(sheetId)
    if (!ss) return ERR.REF
    const n = ss.nodes.get(key(row, col))
    if (!n) return ERR.REF
    if (n.dirty) this.ensure(n)
    if (n.spill) return { sheetId, r1: row, c1: col, r2: n.spill.r2, c2: n.spill.c2 }
    if (n.blockedArea) return ERR.REF
    return { sheetId, r1: row, c1: col, r2: row, c2: col }
  }

  getFormula(sheetId: string, row: number, col: number): string | undefined {
    return this.states.get(sheetId)?.sheet.cells.get(key(row, col))?.formula
  }

  isRowHidden(sheetId: string, row: number): boolean {
    return this.states.get(sheetId)?.sheet.hiddenRows.has(row) ?? false
  }

  exactIndex(area: Area): Map<string, number> {
    const key = `${area.sheetId}|${area.r1}|${area.c1}|${area.r2}|${area.c2}`
    const hit = this.lookupCache.get(key)
    if (hit) {
      this.lookupCache.delete(key)
      this.lookupCache.set(key, hit)
      return hit.index
    }
    const index = new Map<string, number>()
    const b = this.bounds(area.sheetId)
    const vertical = area.c1 === area.c2
    const len = vertical ? Math.min(area.r2, b.maxRow) - area.r1 + 1 : Math.min(area.c2, b.maxCol) - area.c1 + 1
    for (let i = 0; i < len; i++) {
      const v = vertical ? this.readCell(area.sheetId, area.r1 + i, area.c1) : this.readCell(area.sheetId, area.r1, area.c1 + i)
      const k = lookupKey(v)
      if (k !== null && !index.has(k)) index.set(k, i)
    }
    this.lookupCache.set(key, { ...area, index })
    if (this.lookupCache.size > 64) this.lookupCache.delete(this.lookupCache.keys().next().value!)
    return index
  }

  /** Drop cached lookup indexes overlapping a rectangle. */
  private invalidate(sheetId: string, r1: number, c1: number, r2: number, c2: number): void {
    if (!this.lookupCache.size) return
    for (const [k, e] of this.lookupCache) {
      if (e.sheetId === sheetId && !(r2 < e.r1 || r1 > e.r2 || c2 < e.c1 || c1 > e.c2)) this.lookupCache.delete(k)
    }
  }

  now(): number {
    return this.options.now ? this.options.now() : nowSerial()
  }

  random(): number {
    return this.options.random ? this.options.random() : Math.random()
  }

  // =========================================================================
  // Graph maintenance
  // =========================================================================

  private signature(sheet: Sheet): string {
    return `${sheet.name}\u0001${JSON.stringify(sheet.props.tables)}\u0001${JSON.stringify(sheet.props.merges)}`
  }

  private buildNames(): void {
    this.nameMap.clear()
    for (const def of this.workbook.names) {
      let ast: Node | null = null
      try {
        const f = def.formula.startsWith('=') ? def.formula.slice(1) : def.formula
        ast = parseFormula(f)
      } catch {
        ast = null
      }
      this.nameMap.set(`${def.scopeSheetId ?? ''}|${def.name.toUpperCase()}`, { def, ast })
    }
  }

  private buildTables(): void {
    this.tableMap.clear()
    for (const sheet of this.workbook.sheets) {
      for (const t of sheet.props.tables) this.tableMap.set(t.name.toUpperCase(), { sheetId: sheet.id, table: t })
    }
  }

  private createNode(ss: SheetState, k: number, row: number, col: number, cell: Cell): FNode {
    const n = new FNode(ss, k, row, col, cell.formula!)
    if (cell.arrayRange) n.arrayRange = cell.arrayRange
    // Fast path: one parse and one dependency walk per formula shape.
    const shape = scanShape(n.formula)
    const t = shape && shapeTemplate(n.formula, shape)
    const plan = t ? depPlan(t) : null
    if (t && plan) {
      n.ast = instantiateShape(t, shape!)
      n.volatile = plan.volatile
      n.usesHidden = plan.usesHidden
      n.positional = plan.positional
      n.errRef = plan.errRef
      for (const i of plan.refs) this.addRefDep(n, ss, shape!.refs[i])
    } else {
      try {
        n.ast = t ? instantiateShape(t, shape!) : parseFormula(n.formula)
      } catch (e) {
        n.ast = null
        n.parseError = e instanceof FormulaSyntaxError ? e.message : String(e)
      }
      if (n.ast) this.collectDeps(n, n.ast, ss.id, 0)
    }
    if (n.volatile) this.volatile.add(n)
    ss.nodes.set(k, n)
    return n
  }

  private removeNode(n: FNode): void {
    if (n.spill) this.clearSpill(n)
    const cd = n.cellDeps
    if (cd) {
      for (let i = 0; i < cd.length; i += 2) {
        const ss = cd[i] as SheetState
        const k = cd[i + 1] as number
        const e = ss.cellDeps.get(k)
        if (e === n) ss.cellDeps.delete(k)
        else if (e instanceof Set) {
          e.delete(n)
          if (!e.size) ss.cellDeps.delete(k)
        }
      }
    }
    const gs = n.groups
    if (gs) for (let i = 0; i < gs.length; i += 2) (gs[i] as SheetState).ranges.remove(gs[i + 1] as RangeGroup<FNode>, n)
    if (n.ss.nodes.get(n.key) === n) n.ss.nodes.delete(n.key)
    this.volatile.delete(n)
    this.blocked.delete(n)
    this.circular.delete(n)
    this.pendingSeeds.delete(n)
    n.removed = true
    n.dirty = false
  }

  /** addAreaDep for an unqualified reference on the formula's own sheet (no Area allocation). */
  private addRefDep(n: FNode, ss: SheetState, r: RefInfo): void {
    if (r.r1 === r.r2 && r.c1 === r.c2) {
      const k = key(r.r1, r.c1)
      const e = ss.cellDeps.get(k)
      if (e === undefined) ss.cellDeps.set(k, n)
      else if (e instanceof Set) e.add(n)
      else if (e !== n) ss.cellDeps.set(k, new Set([e, n]))
      ;(n.cellDeps ??= []).push(ss, k)
    } else {
      ;(n.groups ??= []).push(ss, ss.ranges.add(r.r1, r.c1, r.r2, r.c2, n))
    }
  }

  private addAreaDep(n: FNode, a: Area): void {
    const ss = this.states.get(a.sheetId)
    if (!ss) return
    if (a.r1 === a.r2 && a.c1 === a.c2) {
      const k = key(a.r1, a.c1)
      const e = ss.cellDeps.get(k)
      if (e === undefined) ss.cellDeps.set(k, n)
      else if (e instanceof Set) e.add(n)
      else if (e !== n) ss.cellDeps.set(k, new Set([e, n]))
      ;(n.cellDeps ??= []).push(ss, k)
    } else {
      ;(n.groups ??= []).push(ss, ss.ranges.add(a.r1, a.c1, a.r2, a.c2, n))
    }
  }

  /** Walk an AST collecting static precedents. `sheetId` is the sheet unqualified refs resolve to. */
  private collectDeps(n: FNode, node: Node, sheetId: string, depth: number): void {
    switch (node.type) {
      case 'ref': {
        const r = node.ref
        if (r.kind === 'error') {
          n.errRef = true
          return
        }
        let ids: string[] | undefined
        if (r.sheet === undefined) ids = [sheetId]
        else if (r.sheet2 !== undefined) ids = this.sheetIdsBetween(r.sheet, r.sheet2)
        else {
          const id = this.sheetIdByName(r.sheet)
          ids = id ? [id] : undefined
        }
        if (ids) for (const id of ids) this.addAreaDep(n, { sheetId: id, r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 })
        else n.errRef = true
        return
      }
      case 'name': {
        n.usesName = true
        if (depth > 20) return
        const sid = node.sheet !== undefined ? this.sheetIdByName(node.sheet) : sheetId
        if (sid === undefined) return
        const nm = this.lookupName(node.name, sid)
        if (nm?.ast) {
          this.collectDeps(n, nm.ast, sheetId, depth + 1)
          return
        }
        if (this.findTable(node.name)) {
          n.usesTable = true
          const a = resolveStructured({ table: node.name, specials: [] }, this, sheetId, n.row, n.col)
          if (!isErr(a)) this.addAreaDep(n, a)
        }
        return
      }
      case 'struct': {
        n.usesTable = true
        const a = resolveStructured(node.spec, this, n.ss.id, n.row, n.col)
        if (!isErr(a)) this.addAreaDep(n, a)
        return
      }
      case 'spill': {
        if (node.arg.type === 'ref' && node.arg.ref.kind !== 'error') {
          const r = node.arg.ref
          const id = r.sheet !== undefined ? this.sheetIdByName(r.sheet) : sheetId
          if (id) this.addAreaDep(n, { sheetId: id, r1: r.r1, c1: r.c1, r2: r.r1, c2: r.c1 })
        } else this.collectDeps(n, node.arg, sheetId, depth)
        return
      }
      case 'func': {
        const def = getFunction(node.name)
        if (def) {
          if (def.volatile) n.volatile = true
          if (def.usesHidden) n.usesHidden = true
          if (def.refOnly) n.positional = true
          for (const a of node.args) {
            if (def.refOnly && a.type === 'ref') continue
            this.collectDeps(n, a, sheetId, depth)
          }
        } else {
          // user lambda through a defined name
          n.usesName = true
          const nm = depth <= 20 ? this.lookupName(node.raw, sheetId) : undefined
          if (nm?.ast) this.collectDeps(n, nm.ast, sheetId, depth + 1)
          for (const a of node.args) this.collectDeps(n, a, sheetId, depth)
        }
        return
      }
      case 'call':
        this.collectDeps(n, node.callee, sheetId, depth)
        for (const a of node.args) this.collectDeps(n, a, sheetId, depth)
        return
      case 'unary':
      case 'postfix':
        this.collectDeps(n, node.arg, sheetId, depth)
        return
      case 'bin':
        this.collectDeps(n, node.left, sheetId, depth)
        this.collectDeps(n, node.right, sheetId, depth)
        return
      case 'union':
        for (const a of node.items) this.collectDeps(n, a, sheetId, depth)
        return
      case 'err':
        // a bare #REF! left by a deleted reference (or typed): seeded after structural changes
        if (node.code === '#REF!') n.errRef = true
        return
      default:
        return
    }
  }

  private cellChanged(ss: SheetState, k: number, seeds: Set<FNode>, rects: Rect[]): void {
    const row = Math.floor(k / MAX_COLS)
    const col = k - row * MAX_COLS
    const cell = ss.sheet.cells.get(k)
    const formula = cell?.formula
    const member = cell ? isArrayMember(cell, row, col) : false
    const old = ss.nodes.get(k)
    if (old) {
      if (formula !== undefined && !member && old.formula === formula && sameRange(old.arrayRange, cell!.arrayRange)) {
        return // e.g. style-only edit; value preserved by the model
      }
      if (old.spill) rects.push({ ss, r1: row, c1: col, r2: old.spill.r2, c2: old.spill.c2 })
      this.removeNode(old)
    }
    const owner = ss.spillOwner.get(k)
    if (owner && owner !== old && (!cell || cell.spillParent === undefined)) {
      ss.spillOwner.delete(k)
      if (!owner.removed) seeds.add(owner)
    }
    for (const b of this.blocked) {
      if (b.ss === ss && b.blockedArea && row >= b.row && row <= b.blockedArea.r2 && col >= b.col && col <= b.blockedArea.c2) seeds.add(b)
    }
    if (formula !== undefined && !member) seeds.add(this.createNode(ss, k, row, col, cell!))
    if (cell) ss.touch(row, col)
    this.invalidate(ss.id, row, col, row, col)
    rects.push({ ss, r1: row, c1: col, r2: row, c2: col })
  }

  // =========================================================================
  // Recalculation
  // =========================================================================

  private recalcFrom(seeds: Vertex[], rects: Rect[]): void {
    let curSeeds: Vertex[] = seeds
    for (const v of this.volatile) curSeeds.push(v)
    let curRects = rects
    for (let round = 0; round < 25; round++) {
      this.pass++
      const starts: Vertex[] = []
      for (const s of curSeeds) if (!(s instanceof FNode) || !s.removed) starts.push(s)
      for (const r of curRects) this.dependentsOfRect(r, starts)
      if (!starts.length) return
      const order = this.tarjan(starts)
      this.lateRects = []
      for (let i = order.length - 1; i >= 0; i--) {
        const e = order[i]
        if (e instanceof FNode) {
          if (e.tSelf === this.pass) this.evalCycle([e])
          else if (e.dirty) this.compute(e)
        } else if (Array.isArray(e)) {
          const nodes = e.filter((v): v is FNode => v instanceof FNode)
          if (nodes.length) this.evalCycle(nodes)
        }
      }
      if (!this.lateRects.length) return
      curSeeds = []
      curRects = this.lateRects
    }
  }

  /** Push vertices that depend on any cell of the rect. */
  private dependentsOfRect(r: Rect, out: Vertex[]): void {
    const ss = r.ss
    const area = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1)
    if (area <= ss.cellDeps.size) {
      for (let row = r.r1; row <= r.r2; row++) {
        for (let col = r.c1; col <= r.c2; col++) {
          const e = ss.cellDeps.get(key(row, col))
          if (e instanceof FNode) out.push(e)
          else if (e) for (const n of e) out.push(n)
        }
      }
    } else {
      for (const [k, e] of ss.cellDeps) {
        const row = Math.floor(k / MAX_COLS)
        const col = k - row * MAX_COLS
        if (row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) {
          if (e instanceof FNode) out.push(e)
          else for (const n of e) out.push(n)
        }
      }
    }
    ss.ranges.queryRect(r.r1, r.c1, r.r2, r.c2, (g) => out.push(g))
  }

  private neighbors(v: Vertex): Vertex[] {
    if (!(v instanceof FNode)) return [...v.deps]
    const out: Vertex[] = []
    const ss = v.ss
    const e = ss.cellDeps.get(v.key)
    if (e instanceof FNode) out.push(e)
    else if (e) for (const n of e) out.push(n)
    ss.ranges.queryCellInto(v.row, v.col, out)
    if (v.spill) this.dependentsOfRect({ ss, r1: v.row, c1: v.col, r2: v.spill.r2, c2: v.spill.c2 }, out)
    return out
  }

  /**
   * Like neighbors, but a vertex with at most one neighbour returns it bare (or null) instead of
   * allocating an array: the common case in long chains.
   */
  private neighborsLite(v: Vertex): Vertex | Vertex[] | null {
    if (!(v instanceof FNode)) return v.deps.size === 1 ? v.deps.values().next().value! : v.deps.size ? [...v.deps] : null
    const ss = v.ss
    if (!v.spill && !ss.ranges.mayContain(v.row, v.col)) {
      const e = ss.cellDeps.get(v.key)
      if (e === undefined || e instanceof FNode) return e ?? null
    }
    const out = this.neighbors(v)
    return out.length === 1 ? out[0] : out.length ? out : null
  }

  /** Iterative Tarjan SCC. Returns components in reverse topological order. Marks visited FNodes dirty. */
  /**
   * Iterative Tarjan SCC. Returns components in reverse topological order: a lone vertex as
   * itself, a cycle as an array. Marks visited FNodes dirty. The DFS frames live in parallel
   * arrays (no per-vertex frame objects; a 200k-cell chain is 200k frames deep).
   */
  private tarjan(starts: Vertex[]): (Vertex | Vertex[])[] {
    const pass = this.pass
    let index = 0
    const stack: Vertex[] = []
    const out: (Vertex | Vertex[])[] = []
    const fv: Vertex[] = []
    /** Each frame's neighbours: an array, a single vertex, or null. */
    const fnb: (Vertex | Vertex[] | null)[] = []
    const fi: number[] = []
    let depth = 0
    const cache = this.lookupCache
    const visit = (v: Vertex) => {
      v.tPass = pass
      v.tIdx = v.tLow = index++
      v.tOn = true
      stack.push(v)
      if (v instanceof FNode) {
        v.dirty = true
        if (cache.size) this.invalidate(v.ss.id, v.row, v.col, v.spill ? v.spill.r2 : v.row, v.spill ? v.spill.c2 : v.col)
      }
      fv[depth] = v
      fnb[depth] = this.neighborsLite(v)
      fi[depth] = 0
      depth++
    }
    for (const s of starts) {
      if (s.tPass === pass) continue
      visit(s)
      while (depth) {
        const d = depth - 1
        const v = fv[d]
        const nb = fnb[d]
        if (nb !== null && fi[d] < (Array.isArray(nb) ? nb.length : 1)) {
          const w = Array.isArray(nb) ? nb[fi[d]++] : (fi[d]++, nb)
          if (w instanceof FNode && w.removed) continue
          if (w === v) {
            w.tSelf = pass
            continue
          }
          if (w.tPass !== pass) visit(w)
          else if (w.tOn && w.tIdx < v.tLow) v.tLow = w.tIdx
          continue
        }
        depth--
        fnb[depth] = null
        if (depth) {
          const p = fv[depth - 1]
          if (v.tLow < p.tLow) p.tLow = v.tLow
        }
        if (v.tLow === v.tIdx) {
          const top = stack.pop()!
          top.tOn = false
          if (top === v) out.push(v)
          else {
            const comp: Vertex[] = [top]
            let w: Vertex
            do {
              w = stack.pop()!
              w.tOn = false
              comp.push(w)
            } while (w !== v)
            out.push(comp)
          }
        }
      }
    }
    return out
  }

  private ensure(n: FNode): void {
    if (n.iterMember) return
    if (n.computing) {
      this.circularHit = true
      n.circular = true
      this.circular.add(n)
      return
    }
    if (this.evalDepth > 2000) return // pathological on-demand depth: keep the stale value
    this.evalDepth++
    try {
      this.compute(n)
    } finally {
      this.evalDepth--
    }
  }

  private compute(n: FNode): void {
    if (n.computing || n.removed) return
    n.computing = true
    if (n.circular && !n.iterMember) {
      n.circular = false
      this.circular.delete(n)
    }
    this.evaluations++
    let result: Scalar | Matrix
    const ctx = new Ctx(this, n.ss.id, n.row, n.col)
    try {
      result = n.ast ? finalizeResult(evalNode(n.ast, ctx), ctx) : ERR.NAME
    } catch (e) {
      if (isErr(e)) result = e
      else {
        if (!(e instanceof RangeError)) console.error('formula evaluation failed', n.formula, e)
        result = ERR.CALC
      }
    }
    n.computing = false
    n.dirty = false
    this.write(n, result)
  }

  private evalCycle(nodes: FNode[]): void {
    const it = this.workbook.props.iterativeCalc
    if (it?.enabled) {
      for (const n of nodes) n.iterMember = true
      const max = Math.max(1, it.maxIterations || 100)
      for (let k = 0; k < max; k++) {
        let delta = 0
        for (const n of nodes) {
          const before = this.cellValue(n)
          n.dirty = true
          this.compute(n)
          const after = this.cellValue(n)
          if (typeof before === 'number' && typeof after === 'number') delta = Math.max(delta, Math.abs(after - before))
          else if (before !== after) delta = Infinity
        }
        if (delta <= (it.maxChange ?? 0.001)) break
      }
      for (const n of nodes) {
        n.iterMember = false
        n.dirty = false
        n.circular = false
        this.circular.delete(n)
      }
      return
    }
    const saved = this.circularHit
    this.circularHit = false
    for (const n of nodes) if (n.dirty) this.compute(n)
    if (this.circularHit) {
      for (const n of nodes) {
        this.write(n, 0)
        n.circular = true
        this.circular.add(n)
      }
    }
    this.circularHit = saved
  }

  private cellValue(n: FNode): CellValue {
    return n.ss.sheet.cells.get(n.key)?.value ?? null
  }

  // =========================================================================
  // Writing results / spills
  // =========================================================================

  private write(n: FNode, result: Scalar | Matrix): void {
    const cell = n.ss.sheet.cells.get(n.key)
    if (!cell || cell.formula === undefined) return
    if (this.lookupCache.size) {
      const sp = n.spill ?? n.blockedArea
      this.invalidate(n.ss.id, n.row, n.col, sp ? sp.r2 : n.row, sp ? sp.c2 : n.col)
    }
    if (n.arrayRange) {
      this.writeArray(n, cell, result)
      return
    }
    if (result instanceof Matrix) {
      this.writeSpill(n, cell, result)
      return
    }
    if (n.spill) this.clearSpill(n)
    if (n.blockedArea) {
      n.blockedArea = null
      this.blocked.delete(n)
    }
    cell.value = result === null ? 0 : result
  }

  private writeSpill(n: FNode, cell: Cell, m: Matrix): void {
    const ss = n.ss
    const sheet = ss.sheet
    const cells = sheet.cells
    const r2 = n.row + m.rows - 1
    const c2 = n.col + m.cols - 1
    let blocked = r2 >= MAX_ROWS || c2 >= MAX_COLS
    if (!blocked) {
      outer: for (let r = n.row; r <= r2; r++) {
        for (let c = n.col; c <= c2; c++) {
          if (r === n.row && c === n.col) continue
          const k = r * MAX_COLS + c
          const x = cells.get(k)
          if (x === undefined) continue
          if (x.spillParent !== undefined && x.formula === undefined) {
            const o = ss.spillOwner.get(k)
            if (o !== undefined && o !== n && !o.removed) {
              blocked = true
              break outer
            }
          } else if (x.formula !== undefined || (x.value !== null && x.value !== '')) {
            blocked = true
            break outer
          }
        }
      }
      if (!blocked) {
        for (const mg of sheet.props.merges) {
          if (!(mg.end.row < n.row || mg.start.row > r2 || mg.end.col < n.col || mg.start.col > c2)) {
            blocked = true
            break
          }
        }
      }
    }
    if (blocked) {
      if (n.spill) this.clearSpill(n)
      n.blockedArea = { r2: Math.min(r2, MAX_ROWS - 1), c2: Math.min(c2, MAX_COLS - 1) }
      this.blocked.add(n)
      cell.value = ERR.SPILL
      return
    }
    if (n.blockedArea) {
      n.blockedArea = null
      this.blocked.delete(n)
    }
    const old = n.spill
    if (old) {
      for (let r = n.row; r <= old.r2; r++) {
        for (let c = n.col; c <= old.c2; c++) {
          if (r <= r2 && c <= c2) continue
          this.release(n, r * MAX_COLS + c)
        }
      }
    }
    const anchor = { row: n.row, col: n.col }
    const cols = m.cols
    for (let r = n.row; r <= r2; r++) {
      for (let c = n.col; c <= c2; c++) {
        const v = m.data[(r - n.row) * cols + (c - n.col)]
        const val = v === null ? 0 : v
        if (r === n.row && c === n.col) {
          cell.value = val
          continue
        }
        const k = r * MAX_COLS + c
        const x = cells.get(k)
        if (x === undefined) cells.set(k, { value: val, spillParent: anchor })
        else {
          x.value = val
          x.spillParent = anchor
        }
        ss.spillOwner.set(k, n)
      }
    }
    n.spill = { r2, c2 }
    ss.touch(r2, c2)
    this.invalidate(ss.id, n.row, n.col, r2, c2)
    // dependents of newly covered cells were not ordered after this node: recalc them in a late round
    const prevR2 = old ? old.r2 : n.row
    const prevC2 = old ? old.c2 : n.col
    if (r2 > prevR2) this.lateRects.push({ ss, r1: prevR2 + 1, c1: n.col, r2, c2 })
    if (c2 > prevC2) this.lateRects.push({ ss, r1: n.row, c1: prevC2 + 1, r2: Math.min(r2, prevR2), c2 })
  }

  private release(n: FNode, k: number): void {
    const ss = n.ss
    if (ss.spillOwner.get(k) === n) ss.spillOwner.delete(k)
    else return
    const x = ss.sheet.cells.get(k)
    if (x && x.formula === undefined && x.spillParent !== undefined) {
      if (x.styleId) {
        x.value = null
        delete x.spillParent
      } else ss.sheet.cells.delete(k)
    }
  }

  private clearSpill(n: FNode): void {
    const sp = n.spill
    if (!sp) return
    this.invalidate(n.ss.id, n.row, n.col, sp.r2, sp.c2)
    for (let r = n.row; r <= sp.r2; r++) {
      for (let c = n.col; c <= sp.c2; c++) {
        if (r === n.row && c === n.col) continue
        this.release(n, r * MAX_COLS + c)
      }
    }
    n.spill = null
  }

  /** Legacy (CSE) array formula: fill exactly the arrayRange. */
  private writeArray(n: FNode, cell: Cell, result: Scalar | Matrix): void {
    const rg = n.arrayRange!
    const r1 = Math.min(rg.start.row, rg.end.row)
    const r2 = Math.max(rg.start.row, rg.end.row)
    const c1 = Math.min(rg.start.col, rg.end.col)
    const c2 = Math.max(rg.start.col, rg.end.col)
    const m = result instanceof Matrix ? result : new Matrix(1, 1, [result])
    const ss = n.ss
    const cells = ss.sheet.cells
    const anchor = { row: n.row, col: n.col }
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const i = r - r1
        const j = c - c1
        const rr = m.rows === 1 ? 0 : i
        const cc = m.cols === 1 ? 0 : j
        const v = rr < m.rows && cc < m.cols ? m.data[rr * m.cols + cc] : ERR.NA
        const val = v === null ? 0 : v
        if (r === n.row && c === n.col) {
          cell.value = val
          continue
        }
        const k = r * MAX_COLS + c
        const x = cells.get(k)
        if (x === undefined) cells.set(k, { value: val, spillParent: anchor })
        else {
          x.value = val
          if (x.formula === undefined) x.spillParent = anchor
        }
        ss.spillOwner.set(k, n)
      }
    }
    if (r1 === n.row && c1 === n.col) n.spill = { r2, c2 }
    ss.touch(r2, c2)
    this.invalidate(ss.id, r1, c1, r2, c2)
  }
}

function isArrayMember(cell: Cell, row: number, col: number): boolean {
  const ar = cell.arrayRange
  if (!ar) return false
  const r1 = Math.min(ar.start.row, ar.end.row)
  const c1 = Math.min(ar.start.col, ar.end.col)
  return !(r1 === row && c1 === col)
}

function sameRange(a: RangeAddress | undefined, b: RangeAddress | undefined): boolean {
  if (!a || !b) return a === b
  return a.start.row === b.start.row && a.start.col === b.start.col && a.end.row === b.end.row && a.end.col === b.end.col
}

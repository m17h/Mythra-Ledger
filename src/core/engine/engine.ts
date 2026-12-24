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
import { MAX_COLS as MAX_COLS_, MAX_ROWS as MAX_ROWS_, type CellAddress, type RangeAddress } from '../model/address'
import { nowSerial } from '../model/dates'
import { isFormulaHidden } from '../model/protection'
import { isError, sameError, type Cell, type CellValue, type DefinedName, type ErrorValue, type StructuralChange } from '../model/types'
import type { ChangeSet, Workbook, WorkbookEngine } from '../model/workbook'
import { OBJ_SLOT as OBJ_SLOT_, type Sheet } from '../model/sheet'
import { BlockKeySet } from '../model/blockKeys'
import { isTableFormula } from '../model/dataTable'
import { RangeGroup as RangeGroup_, RangeIndex, type TarjanFields } from './depindex'
import { Ctx, evalNode, finalizeResult, resolveStructured, type EngineHost, type TableHit } from './evaluator'
import { isExternalFormula } from './fileformat'
import { FormulaSyntaxError, parseFormula, tryParse, walk, type Node } from './parser'
import { isBookLink, sameName } from '../links/model'
import { linkRefs, nameFormula, readLinks } from '../links/text'
import { shadowSheet } from '../links/cache'
import type { OnlineAnswer, OnlineKey } from '../online'
import { ERR as ERR_, errorOf, isErr as isErr_, Matrix as Matrix_, type Area, type Scalar } from './values'
import { getFunction } from './functions/registry'
import { adjustFormulaText, translateFormulaText } from './adjust'
import { RangeCache, type CritKey } from './rangecache'
import { instantiateShape, scanShape, shapeTemplate } from './shape'
import { colLetters, formatRefInfo, type RefInfo } from './tokenizer'
import {
  StepLog,
  isBand,
  makeStep,
  orderToken,
  physCol as physCol_,
  physKey as physKey_,
  physRow as physRow_,
  posBefore,
  stepText,
  type BandChange,
  type BandStep
} from './structure'
import { quoteSheetName } from '../model/address'
import { FALLBACK as FALLBACK_, kernelOf, vectorKernelOf, type KEnv, type Kernel, type VCol, type VEnv } from './kernel'
import { FGroup as FGroup_, memoisableTemplate, type GroupRef } from './groups'
import { PhysMap } from './physmap'
import { SumCache, sumKey } from './sumcache'
import { takeGroupHints, takeLoadHint, type LoadHint } from './loadhints'

// Hot imports rebound to module-local bindings: under vitest's SSR transform every imported
// binding is a module-namespace getter per access (bench and test timings), bundled builds are
// unaffected.
const MAX_COLS = MAX_COLS_
const MAX_ROWS = MAX_ROWS_
const OBJ_SLOT: typeof OBJ_SLOT_ = OBJ_SLOT_
const ERR = ERR_
const isErr: typeof isErr_ = isErr_
const physKey = physKey_
const physRow = physRow_
const physCol = physCol_
const FALLBACK: typeof FALLBACK_ = FALLBACK_
type RangeGroup<T> = RangeGroup_<T>
const RangeGroup = RangeGroup_
type Matrix = Matrix_
const Matrix = Matrix_
type FGroup = FGroup_
const FGroup = FGroup_

/**
 * Engine feature switches. Formula groups are on by default (GROUPS_DEFAULT; CELLAR_GROUPS=0 / 1
 * overrides it, CELLAR_GROUP_MIN=n sets the size for test runs). groupMin: shortest run of one
 * template that becomes a group.
 */
const env = (globalThis as { process?: { env?: Record<string, string | undefined> } }).process?.env ?? {}
/** Thrown inside group evaluation when a member's result is an array (groups cannot spill), or it reads past its references. */
const GROUP_SPILLS = {}
/** Members of a group evaluated per step of a sliced (cooperative) calculation. */
const GROUP_CHUNK = 16384
/** Cells of a SUM range from which its total is kept incrementally (sumcache.ts). */
const SUM_CACHE_MIN = 8192

/**
 * Formula groups by default: on since 2026-11-12, when the long differential tier (10 000 x 80)
 * with groups on at min 2 had no mismatch beyond the groups-off run. The kill switches stay: env
 * CELLAR_GROUPS=0 / 1 (tests, benches), setFormulaGroups() (the app setting, every engine) and
 * EngineOptions.groups (one engine).
 */
export const GROUPS_DEFAULT = true

export const engineFlags = {
  groups: env.CELLAR_GROUPS === '1' ? true : env.CELLAR_GROUPS === '0' ? false : GROUPS_DEFAULT,
  groupMin: Number(env.CELLAR_GROUP_MIN) || 64
}

/**
 * Kill switch: turn formula groups on / off for every engine without an EngineOptions.groups
 * override. Takes effect at each engine's next rebuild (existing groups keep working until then;
 * with groups off no new ones form). Call `engine.rebuild()` to apply it at once.
 */
export function setFormulaGroups(on: boolean): void {
  engineFlags.groups = on
}

/**
 * Precedents of a formula shape, worked out once from its template AST: the indexes (in source
 * order) of the references that register as dependencies, plus the node flags. Null when the
 * template needs the general walk (names, tables, LAMBDA calls, spill refs, unknown functions).
 */
interface DepPlan {
  refs: number[]
  volatile: boolean
  dynamicRef: boolean
  usesHidden: boolean
  positional: boolean
  errRef: boolean
  online: boolean
}
/** Functions that read as many cells of their third argument as the first has: beyond it, when it is smaller. */
const RESIZES = new Set(['SUMIF', 'AVERAGEIF'])

const depPlans = new WeakMap<Node, DepPlan | null>()

/** Functions that read cells through a reference computed at evaluation time. */
const DYNAMIC_REF = new Set(['OFFSET', 'INDIRECT'])

/** Two plain references that have the same size wherever the formula stands (relative parts move together). */
function sameSize(a: Node, b: Node): boolean {
  if (a.type !== 'ref' || b.type !== 'ref' || a.ref.kind !== b.ref.kind || a.ref.sheet !== b.ref.sheet) return false
  const x = a.ref, y = b.ref
  return x.r2 - x.r1 === y.r2 - y.r1 && x.c2 - x.c1 === y.c2 - y.c1 && x.ar1 === y.ar1 && x.ar2 === y.ar2 && x.ac1 === y.ac1 && x.ac2 === y.ac2
}

function depPlan(t: Node): DepPlan | null {
  let p = depPlans.get(t)
  if (p !== undefined) return p
  const plan: DepPlan = { refs: [], volatile: false, dynamicRef: false, usesHidden: false, positional: false, errRef: false, online: false }
  let idx = 0
  const walk = (node: Node): boolean => {
    switch (node.type) {
      case 'ref':
        plan.refs.push(idx++)
        return true
      case 'func': {
        const def = getFunction(node.name)
        if (!def || def.name === 'TABLE') return false
        if (RESIZES.has(def.name) && node.args.length > 2 && !sameSize(node.args[0], node.args[2])) return false
        if (def.volatile) plan.volatile = true
        if (DYNAMIC_REF.has(def.name)) plan.dynamicRef = true
        if (def.usesHidden) plan.usesHidden = true
        if (def.online) plan.online = true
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
        // "@" of a range depends on one cell of it, not the range: the general walk knows
        if (node.op === '@' && !(node.arg.type === 'ref' && node.arg.ref.kind === 'cell')) return false
        return walk(node.arg)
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
  /** Token the AST's references were derived at (re-derived from ids when the token moved). */
  astTok = 0
  /** The AST's references are not the anchor-time ones. */
  astMoved = false
  /** Shaped formula: anchor-time references (source order) and their [start, end) spans in `formula`. */

  /** Shaped formula: [r1, c1, r2, c2] line ids per shape reference. */
  ids: number[] | null = null
  /** Text the cell holds as far as the engine knows, and the token it was stamped at. */
  srcText: string
  srcTok = -2
  /** The engine's text wins over the cell's (restored by undo). */
  trust = false
  /** Taken off the sheet with its line (kept for undo). */
  parked = false
  /** Shared spillParent object of this anchor's spilled cells (positions kept current). */
  anchorObj: CellAddress | null = null
  /** Shape template (shaped formulas). */
  template: Node | null = null
  /** Compiled kernel of the template (null: interpreter); its AST is only built on fallback. */
  kernel: Kernel | null = null
  parseError: string | null = null
  /** Reads another workbook: keeps the value it was opened with. */
  external = false
  /** Single-cell precedents as flat [sheet, key, sheet, key, ...] pairs (null: none). */
  cellDeps: (SheetState | number)[] | null = null
  /** Range precedents as flat [sheet, group, ...] pairs (null: none). */
  groups: (SheetState | RangeGroup<FNode>)[] | null = null
  volatile = false
  /** Reads cells through a computed reference (OFFSET / INDIRECT): not in the static graph. */
  dynamicRef = false
  usesHidden = false
  /** Uses a function that reads the web. */
  online = false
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
  /**
   * Intended spill of a result found circular because it would cover a cell its evaluation read:
   * kept as graph edges (like a spill) so cycles through it are evaluated together.
   */
  circSpill: { r2: number; c2: number } | null = null
  /**
   * Would-be spill of an anchor zeroed on a cycle through its actual spill (rule 8): kept as graph
   * edges so the anchor and the readers of that box are evaluated together again (FormulaEngine
   * evalCycle); cleared whenever the anchor is computed outside such a cycle.
   */
  cycSpill: { r2: number; c2: number } | null = null
  arrayRange: RangeAddress | undefined
  circular = false
  /** Recalculation (calcGen) in which it was found on a cycle through a computed reference. */
  dynGen = 0
  /** Its text has a range written end-first: a text-only node (see createNode). */
  reversedText = false
  /** Incremental SUM caches of its large ranges (sumcache.ts), by column ids. */
  sums: Map<string, SumCache> | null = null
  tPass = 0
  tIdx = 0
  tLow = 0
  tOn = false
  tSelf = 0
  /** physKey(rid, cid) */
  readonly pk: number
  constructor(
    public ss: SheetState,
    readonly rid: number,
    readonly cid: number,
    /** Text the node was anchored from (at the token it was created). */
    readonly formula: string
  ) {
    this.pk = physKey(rid, cid)
    this.srcText = formula
  }
  get row(): number {
    return this.ss.sheet.rows.pos(this.rid)
  }
  get col(): number {
    return this.ss.sheet.cols.pos(this.cid)
  }
  /** Logical cell key (-1 when off the sheet). */
  get key(): number {
    const r = this.ss.sheet.rows.pos(this.rid)
    const c = this.ss.sheet.cols.pos(this.cid)
    return r < 0 || c < 0 ? -1 : r * MAX_COLS + c
  }
}

type Vertex = FNode | RangeGroup<FNode> | FGroup

export class SheetState {
  /**
   * The sheet holds (or held since the last rebuild) legacy CSE array cells. Their arrayRange is
   * positional and not moved by band edits, so a band edit can turn a member into an anchor (or
   * back): such steps fall back to a full rebuild.
   */
  hasCse = false
  /** Formula nodes by physKey(row id, col id). */
  readonly nodes = new PhysMap<FNode>()
  /** Referenced cell physKey -> the formula using it, or a set when several do (most cells have one). */
  readonly cellDeps = new PhysMap<FNode | Set<FNode>>()
  readonly ranges: RangeIndex<FNode>
  /** Column id -> number of cellDeps keys in it (columns nobody references cell by cell are skipped). */
  readonly depCols = new Map<number, { n: number; rows: Set<number> | null }>()
  /** A cellDeps key appeared (rows kept while the column has few keys). */
  depColInc(pk: number): void {
    const cid = physCol(pk)
    let e = this.depCols.get(cid)
    if (!e) this.depCols.set(cid, (e = { n: 0, rows: new Set() }))
    e.n++
    if (e.rows) {
      if (e.n > 512) e.rows = null
      else e.rows.add(physRow(pk))
    }
  }
  depColDec(pk: number): void {
    const cid = physCol(pk)
    const e = this.depCols.get(cid)
    if (!e) return
    if (--e.n <= 0) this.depCols.delete(cid)
    else e.rows?.delete(physRow(pk))
  }
  /** Formula groups by column id (sorted by first row). */
  readonly groupsByCol = new Map<number, FGroup[]>()
  /** spill child cell physKey -> anchor node */
  readonly spillOwner = new PhysMap<FNode>()
  /**
   * Scan bound for blank-skipping scans (SUM(A:A), lookups, criteria): covers every cell
   * (grows on writes and inserts, never shrinks before a rebuild). Over-estimating only visits
   * more blanks.
   */
  scanRow = -1
  scanCol = -1
  /** Upper bound of the logical columns single-cell precedents are in (grows; follows inserts). */
  depMaxCol = -1
  /**
   * Last used row per column / last used column per row (any cell, spilled values included),
   * kept exact: open-ended ranges (A:A, 1:1, A2:A1048576) are materialised up to the last used
   * cell INSIDE their own columns / rows, which is a function of the range's contents, so the
   * dependency graph captures it and results cannot depend on evaluation order.
   * Stored on line ids (column id -> row id, row id -> column id), so inserts and deletes keep
   * them valid; a maximum whose line was deleted is marked stale and probed again.
   */
  private colMax = new Int32Array(MAX_COLS).fill(-1)
  private colStale: Set<number> | null = null
  private rowMax = new Map<number, number>()
  private rowStale: Set<number> | null = null
  constructor(readonly sheet: Sheet) {
    const rows = sheet.rows
    const cols = sheet.cols
    this.ranges = new RangeIndex<FNode>(
      (id) => rows.pos(id),
      (id) => cols.pos(id),
      (r) => rows.id(r)
    )
  }
  get id(): string {
    return this.sheet.id
  }
  /** Node of the formula at logical (row, col). */
  nodeAt(row: number, col: number): FNode | undefined {
    return this.nodes.getRC(this.sheet.rows.id(row), this.sheet.cols.id(col))
  }
  /** physKey of logical (row, col). */
  pk(row: number, col: number): number {
    return physKey(this.sheet.rows.id(row), this.sheet.cols.id(col))
  }
  touch(row: number, col: number): void {
    if (row > this.scanRow) this.scanRow = row
    if (col > this.scanCol) this.scanCol = col
  }
  /** A cell now exists at (row, col). */
  added(row: number, col: number): void {
    const rows = this.sheet.rows
    const cols = this.sheet.cols
    const rid = rows.id(row)
    const cid = cols.id(col)
    if (cid >= this.colMax.length) {
      const g = new Int32Array(Math.max(cid + 1, this.colMax.length * 2)).fill(-1)
      g.set(this.colMax)
      this.colMax = g
    }
    const cm = this.colMax[cid]
    if (cm < 0 || rows.pos(cm) < row) this.colMax[cid] = rid
    const m = this.rowMax.get(rid)
    if (m === undefined || cols.pos(m) < col) this.rowMax.set(rid, cid)
    if (row > this.scanRow) this.scanRow = row
    if (col > this.scanCol) this.scanCol = col
  }
  /** The cell at (row, col) is gone. */
  removed(row: number, col: number): void {
    const rid = this.sheet.rows.id(row)
    const cid = this.sheet.cols.id(col)
    if (cid < this.colMax.length && this.colMax[cid] === rid) (this.colStale ??= new Set()).add(cid)
    if (this.rowMax.get(rid) === cid) (this.rowStale ??= new Set()).add(rid)
  }
  /**
   * Lines `ids` left the sheet; `at` is where they were (the maxima on them fall back to the line
   * before, then are probed inward).
   */
  linesRemoved(rows: boolean, ids: ArrayLike<number>, at: number): void {
    if (!ids.length) return
    const set = new Set<number>()
    for (let i = 0; i < ids.length; i++) set.add(ids[i])
    if (rows) {
      const prev = at > 0 ? this.sheet.rows.id(at - 1) : -1
      const cm = this.colMax
      for (let cid = 0; cid < cm.length; cid++) {
        if (cm[cid] >= 0 && set.has(cm[cid])) {
          cm[cid] = prev
          if (prev >= 0) (this.colStale ??= new Set()).add(cid)
        }
      }
      for (const id of set) this.rowMax.delete(id)
    } else {
      const prev = at > 0 ? this.sheet.cols.id(at - 1) : -1
      for (const [rid, cid] of this.rowMax) {
        if (!set.has(cid)) continue
        if (prev < 0) this.rowMax.delete(rid)
        else {
          this.rowMax.set(rid, prev)
          ;(this.rowStale ??= new Set()).add(rid)
        }
      }
      for (const id of set) if (id < this.colMax.length) this.colMax[id] = -1
    }
  }
  /** Cells moved around inside a block (sort): its maxima are re-probed. */
  blockMoved(r1: number, r2: number, c1: number, c2: number): void {
    const rows = this.sheet.rows
    const cols = this.sheet.cols
    for (let c = c1; c <= c2; c++) {
      const cid = cols.id(c)
      if (cid >= this.colMax.length) continue
      const cm = this.colMax[cid]
      if (cm >= 0 && rows.pos(cm) >= r1) {
        if (rows.pos(cm) < r2) this.colMax[cid] = rows.id(r2)
        ;(this.colStale ??= new Set()).add(cid)
      }
    }
    for (let r = r1; r <= r2; r++) {
      const rid = rows.id(r)
      const m = this.rowMax.get(rid)
      const at = m === undefined ? -1 : cols.pos(m)
      if (at <= c2) {
        this.rowMax.set(rid, cols.id(Math.max(at, c2)))
        ;(this.rowStale ??= new Set()).add(rid)
      }
    }
  }

  /** Last used row in columns c1..c2 (-1 when they are empty). */
  lastRow(c1: number, c2: number): number {
    if (this.colStale?.size) this.freshen()
    let m = -1
    const cm = this.colMax
    const cols = this.sheet.cols
    const rows = this.sheet.rows
    for (let c = c1; c <= c2; c++) {
      const cid = cols.id(c)
      if (cid >= cm.length || cm[cid] < 0) continue
      const r = rows.pos(cm[cid])
      if (r > m) m = r
    }
    return m
  }
  /** Last used column in rows r1..r2 (-1 when they are empty). */
  lastCol(r1: number, r2: number): number {
    if (this.rowStale?.size) this.freshenRows(r1, r2)
    let m = -1
    const rows = this.sheet.rows
    const cols = this.sheet.cols
    if (r2 - r1 + 1 > this.rowMax.size) {
      for (const [rid, cid] of this.rowMax) {
        const r = rows.pos(rid)
        if (r < r1 || r > r2) continue
        const c = cols.pos(cid)
        if (c > m) m = c
      }
    } else {
      for (let r = r1; r <= r2; r++) {
        const cid = this.rowMax.get(rows.id(r))
        if (cid === undefined) continue
        const c = cols.pos(cid)
        if (c > m) m = c
      }
    }
    return m
  }
  /** Re-tighten the stale row maxima of rows r1..r2 (probing inward). */
  private freshenRows(r1: number, r2: number): void {
    const cells = this.sheet.cells
    const rows = this.sheet.rows
    const cols = this.sheet.cols
    const st = this.rowStale!
    const probe = (rid: number) => {
      const r = rows.pos(rid)
      if (r < r1 || r > r2) return
      st.delete(rid)
      const m = this.rowMax.get(rid)
      let c = r < 0 || m === undefined ? -1 : cols.pos(m)
      while (c >= 0 && !cells.has(r * MAX_COLS + c)) c--
      if (c < 0) this.rowMax.delete(rid)
      else this.rowMax.set(rid, cols.id(c))
    }
    if (r2 - r1 + 1 < st.size) {
      for (let r = r1; r <= r2; r++) {
        const rid = rows.id(r)
        if (st.has(rid)) probe(rid)
      }
    } else for (const rid of [...st]) probe(rid)
  }

  /** Re-tighten stale maxima by probing inward (bounded; else one full rescan). */
  private freshen(): void {
    const cells = this.sheet.cells
    const rows = this.sheet.rows
    const cols = this.sheet.cols
    let budget = 1 << 17
    if (this.colStale) {
      for (const cid of this.colStale) {
        const c = cols.pos(cid)
        const top = this.colMax[cid]
        let r = c < 0 || top < 0 ? -1 : rows.pos(top)
        while (r >= 0 && !cells.has(r * MAX_COLS + c)) {
          if (--budget < 0) return this.rescan()
          r--
        }
        this.colMax[cid] = r < 0 ? -1 : rows.id(r)
      }
      this.colStale = null
    }
    if (this.rowStale && this.rowStale.size < 4096) {
      for (const rid of this.rowStale) {
        const r = rows.pos(rid)
        const m = this.rowMax.get(rid)
        let c = r < 0 || m === undefined ? -1 : cols.pos(m)
        while (c >= 0 && !cells.has(r * MAX_COLS + c)) {
          if (--budget < 0) return this.rescan()
          c--
        }
        if (c < 0) this.rowMax.delete(rid)
        else this.rowMax.set(rid, cols.id(c))
      }
      this.rowStale = null
    }
  }
  private rescan(): void {
    this.colMax.fill(-1)
    this.rowMax.clear()
    this.colStale = this.rowStale = null
    for (const k of this.sheet.cells.keys()) {
      const r = Math.floor(k / MAX_COLS)
      this.added(r, k - r * MAX_COLS)
    }
  }
}


export interface EngineOptions {
  /** Override the clock (Excel serial) — useful for tests. */
  now?: () => number
  /** Override the random source — useful for tests. */
  random?: () => number
  /** Disable the shared lookup / criteria caches (tests compare against the plain scans). */
  noRangeCache?: boolean
  /** Formula groups for this engine (default: engineFlags.groups, see setFormulaGroups). */
  groups?: boolean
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
  private nameMap = new Map<string, { def: DefinedName; ast: Node | null; external: boolean }>()
  private tableMap = new Map<string, TableHit>()
  private volatile = new Set<FNode>()
  /**
   * Formulas whose text may hold references the dependency graph does not index: reference-only
   * arguments (ROW(A1), OFFSET(A1, ...)), unparsable text, legacy array formulas (their member
   * cells carry the text too). formulaCellsReferencing reports them conservatively.
   */
  private textRefNodes = new Set<FNode>()
  private blocked = new Set<FNode>()
  private circular = new Set<FNode>()
  private pendingSeeds = new Set<FNode>()
  private pendingRects: Rect[] = []
  private pass = 0
  /** The pass of the recalculation round in progress (findCycles' Tarjan pass is not one). */
  private calcPass = -1
  private lateRects: Rect[] = []
  /**
   * Reads below-right of the formula being computed (where its spill would go), as
   * column offset -> smallest row offset: a spill covering one of them is a circular reference.
   */
  private tracked: FNode | null = null
  private trackedRow = 0
  /** Formulas being computed (outermost first), and those found on a cycle through a computed reference. */
  private computeStack: FNode[] = []
  private dynCycle = new Set<FNode>()
  /** computeStack[i] was computed on demand for a read of its spill. */
  private computeVia: boolean[] = []
  private nextVia = false
  private trackedCol = 0
  /** An asynchronous rebuild in progress (rebuildAsync). */
  private building: BuildJob | null = null
  /** Resolves when the last rebuildAsync has finished or was cancelled (immediately when none ran). */
  whenReady: Promise<void> = Promise.resolve()
  /**
   * 'building': a cooperative rebuild is running (edits are queued). 'cancelled': cancelBuild
   * stopped it, so the graph is incomplete; the edits made meanwhile are kept, and the next change
   * or recalculate() rebuilds synchronously and applies them. 'ready': the graph is complete.
   */
  get buildState(): 'ready' | 'building' | 'cancelled' {
    return this.building ? 'building' : this.cancelledJob ? 'cancelled' : 'ready'
  }
  /** The cancelled build (its queued edits), until the next rebuild. */
  private cancelledJob: BuildJob | null = null
  /** Values-changed listeners and the batch being collected (null when nobody listens). */
  private vcListeners = new Set<(changed: Map<string, Set<number>>) => void>()
  private vc: Map<string, Set<number>> | null = null
  /** Anchors currently circular through their own intended spill (FNode.circSpill). */
  private circSpills = new Set<FNode>()
  /** Applying a rolled-back change set's cells (cellChanged). */
  private rollingBack = false
  /** Anchors zeroed on a cycle through their own actual spill (FNode.cycSpill). */
  private cycSpills = new Set<FNode>()
  private trackedReads: Map<number, number> | null = null
  /**
   * Set when the formula being evaluated consulted a sheet's used extent (an open-ended range's end,
   * the used bounds a scan stops at, a lookup / criteria cache over the used part of a range): only
   * then can its own spill change what it read beyond the cells tracked in trackedReads.
   */
  private trackedExtent = false
  /** The formula being evaluated used a name that refers to another workbook. */
  private usedExternal = false
  /** Formulas that read the web, and what each asked for when it was last calculated. */
  private onlineNodes = new Set<FNode>()
  private askedBy = new WeakMap<FNode, string>()
  /** What the formula being calculated asked for, and whether answers are missing (1: not allowed, 2: not there yet). */
  private asked: Set<OnlineKey> | null = null
  private missing = 0
  /** Anchors to re-evaluate in the next round (spills displaced or unblocked this round). */
  private lateSeeds: FNode[] = []
  /**
   * Group members formulaCellsReferencing took out of their group without a node (their cell no
   * longer held the member's text): the next onChange re-reads them (a text rewrite is not a cell
   * edit; a rebuild drops the list). Row / column ids, so positions are looked up then.
   */
  private reread: { ss: SheetState; rid: number; cid: number }[] = []
  private circularHit = false
  private evalDepth = 0
  /** Sheet state of the last readCell (formulas mostly read their own sheet). Reset by buildGraph. */
  private lastRead: SheetState | undefined
  private prevRead: SheetState | undefined
  /**
   * Lookup / criteria indexes and criteria-function results per referenced range (MATCH, XLOOKUP,
   * VLOOKUP, SUMIF, COUNTIFS, ...), invalidated by writes / dirtiness inside their area.
   */
  readonly rangeCache = new RangeCache((sheetId, row, col) => this.readCell(sheetId, row, col))
  /** Number of formula evaluations performed (diagnostics / tests). */
  evaluations = 0
  /** Band edits handled without a rebuild / with the full-rebuild fallback (diagnostics / tests). */
  bandIncremental = 0
  bandFallbacks = 0

  // ----- structural state (see structure.ts) -----
  /** Applied band steps by token, for carrying formula text between states. */
  private readonly log: StepLog
  /** Every sheet ever seen (the token sums their order revisions; removed sheets keep counting). */
  private readonly seen = new Set<Sheet>()
  /** Token at the last entry point (orders only change between them). */
  private tok = 0
  /** Old sheet states during a rebuild's scan (their nodes render formula text). */
  private textStates: Map<string, SheetState> | null = null
  /** >0: the provider leaves the cells' text alone (the engine is about to overwrite it). */
  private suppressText = 0
  /** Forward band changes already applied in the current transaction (by adjustCellFormulas). */
  private applied = new Map<BandChange, BandStep>()
  /** Work left by steps applied before onChange: seeds and rects to recalculate. */
  private stepSeeds = new Set<FNode>()
  private stepStarts: Vertex[] = []
  /** A step needed the full-rebuild fallback. */
  private stepFallback = false

  /** Whether new formula groups form (EngineOptions.groups, else the global switch). */
  private get groupsOn(): boolean {
    return this.options.groups ?? engineFlags.groups
  }
  /** Formulas taken off the sheet with their lines, by the change that removed them (for undo). */
  private parkedBy = new WeakMap<BandChange, FNode[]>()
  /** Anchors that currently spill (or fill a CSE range). */
  private spillers = new Set<FNode>()
  /** Formulas re-evaluated after any band change (positional, #REF!, tables, names, CSE). */
  private positionalNodes = new Set<FNode>()
  /**
   * Formulas with a 3D reference (Sheet1:Sheet3!B2): positional on every sheet of the span (rule 10),
   * so every band edit recalculates them. Their fixed-position range groups do not always meet the
   * seam a band step queries (a point B2 after a delete of row 1), so they are seeded here.
   */
  private threeDNodes = new Set<FNode>()
  private errRefNodes = new Set<FNode>()
  private tableUsers = new Set<FNode>()
  private nameUsers = new Set<FNode>()
  /** Some name has a reference without a sheet: it means the sheet of the formula using the name. */
  private ownSheetNames = false
  private arrayNodes = new Set<FNode>()

  constructor(wb: Workbook, options: EngineOptions = {}) {
    this.workbook = wb
    this.options = options
    this.log = new StepLog(wb)
    // Expose the WorkbookEngine contract as own, bound properties so that code which
    // copies the engine object (e.g. `{ ...wb.engine, translateFormula }` in tests) keeps working.
    const self = this as unknown as Record<string, unknown>
    for (const k of ['onChange', 'rebuild', 'recalculate', 'adjustFormula', 'adjustCellFormulas', 'sortTranslator', 'translateFormula', 'evaluate', 'validate', 'formulaCellsReferencing']) {
      self[k] = (self[k] as (...a: unknown[]) => unknown).bind(this)
    }
    if (options.noRangeCache) for (const k of ['exactMatch', 'gridValues', 'lookupValues', 'criteriaCandidates', 'memoResult']) self[k] = undefined
    for (const s of wb.sheets) this.seen.add(s)
    this.tok = this.knownTok = this.token()
    wb.setFormulaProvider({
      revision: (sheet) => {
        if (!this.seen.has(sheet)) this.seen.add(sheet)
        return this.token()
      },
      text: (sheet, key, raw, stamp) => this.formulaText(sheet, key, raw, stamp),
      textMany: (sheet, keys, raws, stamps) => {
        const out = new Map<number, string>()
        let i = 0
        for (const k of keys) {
          const t = this.formulaText(sheet, k, raws?.[i], stamps?.[i])
          if (t !== undefined) out.set(k, t)
          i++
        }
        return out
      }
    })
  }

  // =========================================================================
  // Formula text (provider) and structural steps
  // =========================================================================

  /** Current token: the sum of all order revisions of every sheet seen. */
  private token(): number {
    let t = this.textEpoch
    for (const s of this.seen) t += s.rows.revision + s.cols.revision
    return t
  }

  /** Refresh the cached token (entry points). */
  private syncTok(): number {
    for (const s of this.workbook.sheets) if (!this.seen.has(s)) this.seen.add(s)
    return (this.tok = this.token())
  }

  /** Provider: the current text of the formula cell at logical `key`. */
  private formulaText(sheet: Sheet, key: number, raw: string | undefined, stamp: number | undefined): string | undefined {
    if (this.capture) {
      this.capture.stamp = stamp ?? -1
      return undefined
    }
    if (this.suppressText) return undefined
    const tok = this.token()
    const row = Math.floor(key / MAX_COLS)
    const col = key - row * MAX_COLS
    const pk = physKey(sheet.rows.id(row), sheet.cols.id(col))
    const ss = (this.textStates ?? this.states).get(sheet.id)
    const n = ss !== undefined && ss.sheet === sheet ? ss.nodes.get(pk) : undefined
    // an order change the engine has not been told about yet (mid-transaction / mid-replay):
    // text-only formulas cannot be carried across it, so the text is fixed once it is known
    const behind = tok !== this.knownTok
    if (n !== undefined && !n.parked && (n.trust || (raw === n.srcText && stamp === n.srcTok))) {
      const t = this.renderNode(n, tok)
      // (shaped nodes too when they hold a line that is off the sheet, e.g. an endpoint an insert
      // pushed off the sheet end: not re-anchored yet, the rendering is provisional)
      if (behind && (n.ids === null || this.holdsOffSheet(n))) {
        this.unsure.push({ sheet, pk, from: n.srcText, fromTok: n.srcTok, gave: t, node: n })
        return t
      }
      n.trust = false
      n.srcText = t
      n.srcTok = tok
      return t
    }
    if (n === undefined && ss !== undefined && ss.hasCse && ss.sheet === sheet) {
      // a CSE array member holds its anchor's formula: render the anchor's (the member's own text
      // is not tracked by any node, so it could not be carried exactly across band steps / undo)
      const ar = sheet.cells.peekRaw(row, col)?.arrayRange
      if (ar && isArrayMember({ arrayRange: ar } as Cell, row, col)) {
        const r1 = Math.min(ar.start.row, ar.end.row)
        const c1 = Math.min(ar.start.col, ar.end.col)
        const an = ss.nodes.get(physKey(sheet.rows.id(r1), sheet.cols.id(c1)))
        if (an !== undefined && !an.parked && !an.removed && sameRange(an.arrayRange, ar)) {
          const t = sheet.cells.peek(r1 * MAX_COLS + c1)?.formula
          if (t !== undefined) return t
        }
      }
    }
    if (n === undefined && ss !== undefined && ss.groupsByCol.size && !behind) {
      const g = this.groupAt(ss, row, col)
      if (g !== undefined) return this.renderMember(g, row)
    }
    if (raw === undefined) return undefined
    // text written while no provider was attached (a sheet being built) is current
    if (stamp === undefined || stamp < 0) return raw
    const t = this.log.translate(raw, sheet.id, pk, stamp, tok)
    if (behind) this.unsure.push({ sheet, pk, from: raw, fromTok: stamp, gave: t, node: null })
    return t
  }

  private capture: { stamp: number } | null = null

  /** The text a formula cell holds and the token it was written at (no provider rendering). */
  private rawText(sheet: Sheet, key: number): { raw: string | undefined; tok: number } {
    const cap = { stamp: this.token() }
    this.capture = cap
    let raw: string | undefined
    try {
      raw = key < 0 ? undefined : sheet.cells.peek(key)?.formula
    } finally {
      this.capture = null
    }
    return { raw, tok: cap.stamp < 0 ? this.token() : cap.stamp }
  }

  /** Token up to which every order change has been logged. */
  private knownTok = 0
  /** Formula texts handed out while the engine was behind (see formulaText), to fix once it caught up. */
  private unsure: { sheet: Sheet; pk: number; from: string; fromTok: number; gave: string; node: FNode | null }[] = []

  /** The log caught up: carry the texts handed out meanwhile to the current state. */
  private fixUnsure(): void {
    const tok = this.token()
    if (tok !== this.knownTok || !this.unsure.length) return
    const list = this.unsure
    this.unsure = []
    for (const u of list) {
      const r = u.sheet.rows.pos(physRow(u.pk))
      const c = u.sheet.cols.pos(physCol(u.pk))
      if (r < 0 || c < 0) continue
      const t = this.log.translate(u.from, u.sheet.id, u.pk, u.fromTok, tok)
      this.suppressText++
      try {
        const cell = u.sheet.cells.get(r * MAX_COLS + c)
        if (cell && cell.formula === u.gave && t !== u.gave) {
          cell.formula = t
          u.sheet.cells.noteWrite(r * MAX_COLS + c)
        }
      } finally {
        this.suppressText--
      }
      const n = u.node
      if (n && !n.removed && !n.parked && n.srcText === u.from && n.srcTok === u.fromTok) {
        n.srcText = t
        n.srcTok = tok
      }
    }
  }

  /** Whether a shaped node references a row / column id that is off its sheet now. */
  private holdsOffSheet(n: FNode): boolean {
    const ids = n.ids!
    const rows = n.ss.sheet.rows
    const cols = n.ss.sheet.cols
    for (let i = 0; i < ids.length; i += 2) if (rows.pos(ids[i]) < 0 || cols.pos(ids[i + 1]) < 0) return true
    return false
  }

  /** A node's formula text at the current positions. */
  private renderNode(n: FNode, tok: number): string {
    const ids = n.ids
    const shape = ids === null ? null : scanShape(n.formula)
    if (ids === null || shape === null) return this.log.translate(n.srcText, n.ss.id, n.pk, n.srcTok, tok)
    const refs = shape.refs
    const f = n.formula
    const spans = shape.spans
    const rows = n.ss.sheet.rows
    const cols = n.ss.sheet.cols
    let out = ''
    let last = 0
    for (let i = 0; i < refs.length; i++) {
      const ref = refs[i]
      const s = spans[2 * i]
      const e = spans[2 * i + 1]
      out += f.slice(last, s)
      last = e
      const r1 = rows.pos(ids[4 * i])
      const c1 = cols.pos(ids[4 * i + 1])
      const r2 = rows.pos(ids[4 * i + 2])
      const c2 = cols.pos(ids[4 * i + 3])
      if (r1 < 0 || c1 < 0 || r2 < 0 || c2 < 0) out += '#REF!'
      else if (r1 === ref.r1 && c1 === ref.c1 && r2 === ref.r2 && c2 === ref.c2) out += f.slice(s, e)
      else out += formatRefInfo({ ...ref, r1, c1, r2, c2 }, quoteSheetName)
    }
    return out + f.slice(last)
  }

  /** [r1, c1, r2, c2] of each shape reference of a node at the current positions (r1 = -1: #REF!). */
  private refPositions(n: FNode, into?: number[]): number[] {
    const ids = n.ids!
    const rows = n.ss.sheet.rows
    const cols = n.ss.sheet.cols
    const out = into ?? new Array<number>(ids.length)
    for (let i = 0; i < ids.length; i += 4) {
      const r1 = rows.pos(ids[i])
      const c1 = cols.pos(ids[i + 1])
      const r2 = rows.pos(ids[i + 2])
      const c2 = cols.pos(ids[i + 3])
      const bad = r1 < 0 || c1 < 0 || r2 < 0 || c2 < 0
      out[i] = bad ? -1 : r1
      out[i + 1] = c1
      out[i + 2] = r2
      out[i + 3] = c2
    }
    return out
  }

  /** A node's AST at the current positions (re-derived from its ids after a structural change). */
  private freshAst(n: FNode): Node | null {
    const tok = this.tok
    if (n.astTok === tok && (n.ast !== null || n.parseError !== null)) return n.ast
    n.astTok = tok
    const ids = n.ids
    const shape = ids !== null && n.template !== null ? scanShape(n.formula) : null
    if (shape !== null && ids !== null && n.template !== null) {
      const refs = shape.refs
      const rows = n.ss.sheet.rows
      const cols = n.ss.sheet.cols
      let moved = false
      const now: RefInfo[] = new Array(refs.length)
      for (let i = 0; i < refs.length; i++) {
        const ref = refs[i]
        const r1 = rows.pos(ids[4 * i])
        const c1 = cols.pos(ids[4 * i + 1])
        const r2 = rows.pos(ids[4 * i + 2])
        const c2 = cols.pos(ids[4 * i + 3])
        if (r1 < 0 || c1 < 0 || r2 < 0 || c2 < 0) {
          now[i] = { kind: 'error', r1: 0, c1: 0, r2: 0, c2: 0, ar1: false, ac1: false, ar2: false, ac2: false }
          moved = true
        } else if (r1 === ref.r1 && c1 === ref.c1 && r2 === ref.r2 && c2 === ref.c2) now[i] = ref
        else {
          now[i] = { ...ref, r1, c1, r2, c2 }
          moved = true
        }
      }
      if (moved || n.astMoved || !n.ast) n.ast = instantiateShape(n.template, { key: '', refs: now, spans: shape.spans })
      n.astMoved = moved
      return n.ast
    }
    if (n.parseError !== null) return null
    try {
      n.ast = parseFormula(this.renderNode(n, tok))
    } catch (e) {
      n.ast = null
      n.parseError = e instanceof FormulaSyntaxError ? e.message : String(e)
    }
    return n.ast
  }

  // =========================================================================
  // WorkbookEngine
  // =========================================================================

  /**
   * Rebuild the dependency graph and recalculate. With `trustCachedValues` (a file whose cached
   * values are trustworthy: Cellar-written, or not asking for a full calculation on load) nothing
   * is recalculated except volatile formulas, formulas without a cached value (and what depends
   * on them) and anchors showing #SPILL! (their blocking state is not in the file). Cached spills
   * are adopted as they are.
   */
  rebuild(opts?: { trustCachedValues?: boolean }): void {
    // a pending importer hint (setLoadHint) applies to this rebuild; explicit options win
    const hint = this.consumeLoadHints()
    if (opts === undefined && hint?.cooperative) {
      void this.rebuildAsync({ trustCachedValues: hint.trustCachedValues, onProgress: hint.onProgress })
      return
    }
    this.rebuildNow({ trustCachedValues: opts?.trustCachedValues ?? hint?.trustCachedValues })
  }

  /** Consume the workbook's pending load hint and group hints (importer, see loadhints.ts). */
  private consumeLoadHints(): LoadHint | undefined {
    const groups = takeGroupHints(this.workbook)
    if (groups) for (const h of groups) this.addFormulaGroupHint(h.sheetId, h.anchor, h.range, h.formula)
    return takeLoadHint(this.workbook)
  }

  /** rebuild without consuming load hints (internal rebuilds after sheet-list changes etc.). */
  private rebuildNow(opts?: { trustCachedValues?: boolean }): void {
    this.workbook.beforeMutation()
    try {
      this.rebuildInner(opts)
    } finally {
      this.flushValues()
    }
  }

  private rebuildInner(opts?: { trustCachedValues?: boolean }): void {
    const queued = this.takeQueued()
    const trust = !!opts?.trustCachedValues
    const g = this.buildGraph(trust)
    this.finishRebuild(g.nodes, trust, g.missing)
    // trusted cached values do not include edits made during a superseded build: apply them
    if (trust) this.replay(queued, trust, true)
  }

  /** Stop a running build and take the edits queued by it or by a cancelled one. */
  private takeQueued(): ChangeSet[] {
    const out: ChangeSet[] = []
    if (this.cancelledJob) out.push(...this.cancelledJob.queued)
    if (this.building) {
      this.building.cancelled = true
      out.push(...this.building.queued)
    }
    this.cancelledJob = null
    this.building = null
    return out
  }

  /** The calculation after a graph build: everything, or (trusted) only what the file lacks. */
  /**
   * Spill conflicts: during a full rebuild without prior spills, the anchor first in sheet order
   * wins (deterministic); otherwise the existing spill keeps its cells (Excel).
   */
  private orderRule = false
  /** Rebuild: sheet id -> spilled cell physKey -> its anchor's physKey before the rebuild. */
  private priorOwner = new Map<string, Map<number, number>>()

  private finishRebuild(nodes: FNode[], trust: boolean, missing: FNode[]): void {
    this.orderRule = !trust
    try {
      this.finishRebuildInner(nodes, trust, missing)
    } finally {
      this.orderRule = false
      this.priorOwner.clear()
    }
  }

  /** finishRebuild in steps (cooperative builds): the calculation yields between slices. */
  private *finishRebuildSteps(nodes: FNode[], trust: boolean, missing: FNode[]): Generator<BuildProgress, void> {
    this.orderRule = !trust
    try {
      yield { phase: 'calc', done: 0, total: nodes.length }
      const starts = this.rebuildStarts(nodes, trust, missing)
      yield { phase: 'calc', done: 0, total: nodes.length }
      yield* this.recalcSteps(starts, [], true)
    } finally {
      this.orderRule = false
      this.priorOwner.clear()
    }
  }

  private finishRebuildInner(nodes: FNode[], trust: boolean, missing: FNode[]): void {
    this.recalcFrom(this.rebuildStarts(nodes, trust, missing), [])
  }

  /** What a rebuild calculates: every formula, or (trusted) only what the file lacks. */
  private rebuildStarts(nodes: FNode[], trust: boolean, missing: FNode[]): Vertex[] {
    const starts: Vertex[] = (trust ? missing : nodes).filter((n) => !n.removed)
    for (const g of this.groupSet) {
      if (trust) {
        // trusted load: a member without a cached value is calculated
        const cells = (g.ss as SheetState).sheet.cells
        const col = g.col
        for (let r = g.row1; r <= g.row2; r++) {
          const v = cells.peekRaw(r, col)?.value
          if (v === null || v === undefined || (isErr(v) && v.code === '#SPILL!')) g.mark(r, r)
        }
        if (!g.dirty) continue
      } else g.markAll()
      starts.push(g)
    }
    return starts
  }

  /**
   * WorkbookEngine: formula cells keep their references on line ids, so commands skip the per-cell
   * text rewrite of a band edit. The step is applied right away (later ops of the same transaction
   * may read formula text or ask formulaCellsReferencing); the recalculation waits for onChange.
   */
  adjustCellFormulas(change: StructuralChange): boolean {
    if (change.kind === 'renameSheet' || change.kind === 'deleteSheet' || change.kind === 'shiftCells') {
      // formulas reading that sheet are rewritten as text by commands: groups reading it dissolve
      // (their cells become ordinary formulas at the rebuild that follows)
      const ts = this.states.get(change.sheetId)
      for (const g of [...this.groupSet]) {
        if (!g.removed && g.refs.some((r) => r.target === ts)) {
          this.unlinkGroup(g)
          g.removed = true
        }
      }
      return false
    }
    if (!isBand(change)) return false
    if (this.applied.has(change)) return true
    const step = this.newStep(change, 1, this.syncTok())
    this.applied.set(change, step)
    if (this.building) this.stepFallback = true
    else this.applyStep(step)
    this.fixUnsure()
    return true
  }

  /** Records of the formulas a change rewrote (shared by all its applications). */
  private records = new WeakMap<BandChange, Map<string, [string, string]>>()

  private newStep(change: BandChange, dir: 1 | -1, tok: number): BandStep {
    const step = makeStep(change, dir, tok)
    if (tok > this.knownTok) this.knownTok = tok
    let rec = this.records.get(change)
    if (!rec) this.records.set(change, (rec = new Map()))
    step.records = rec
    this.log.add(step)
    return step
  }

  /**
   * Log (and apply) the band steps of a change set that adjustCellFormulas has not applied yet:
   * undo / redo / rollback replays, and band edits made without commands. Every band edit bumps
   * exactly one order revision, so the k-th of m bands happened at token tok - m + 1 + k.
   */
  private takeSteps(cs: ChangeSet, bands: BandChange[], apply: boolean): void {
    const tok = this.tok
    const m = bands.length
    if (cs.rolledBack) {
      // forward applications (some may be unlogged), then the rollback undid them in reverse
      const base = tok - 2 * m
      for (let i = 0; i < m; i++) if (!this.applied.has(bands[i])) this.newStep(bands[i], 1, base + i + 1)
      for (let j = 0; j < m; j++) {
        const step = this.newStep(bands[m - 1 - j], -1, base + m + j + 1)
        if (apply) this.applyStep(step)
      }
      this.stepFallback = true
      return
    }
    const dir = cs.origin === 'undo' ? -1 : 1
    for (let i = 0; i < m; i++) {
      if (dir === 1 && this.applied.has(bands[i])) continue
      const step = this.newStep(bands[i], dir, tok - m + 1 + i)
      if (apply) this.applyStep(step)
    }
  }

  /**
   * Apply one band step (already done to the sheet's order) to the engine: formulas on lines that
   * left the sheet are parked (and brought back by the opposite step), formulas whose references
   * the step destroyed are rewritten like adjustFormulaText (text recorded for undo), spill
   * extents and maxima follow, and the work to recalculate is collected for onChange.
   */
  private applyStep(step: BandStep): void {
    const ss = this.states.get(step.sheetId)
    if (!ss) {
      this.stepFallback = true
      return
    }
    const wb = this.workbook
    const now = this.tok
    const sheet = ss.sheet
    const rows = step.rows
    const max = (rows ? MAX_ROWS : MAX_COLS) - 1
    const k = step.count
    const at = step.at
    const fwdInsert = step.change.kind === 'insertRows' || step.change.kind === 'insertCols'
    /** Lines that left the sheet / came onto it with this step. */
    const gone = step.insert ? step.end : step.ids
    const back = step.insert ? step.ids : step.end
    const goneSet = new Set<number>()
    for (let i = 0; i < gone.length; i++) goneSet.add(gone[i])
    // range groups re-derive their rectangles: first, as everything below may register ranges, which
    // must be filed by the new order (a range of a first line that comes back was not found again)
    if (rows) ss.ranges.rowsMoved(step.insert, at)
    else ss.ranges.refresh()
    // undoing a step that rewrote formulas: a group holding one of them (re-formed by a rebuild
    // since) dissolves, so the recorded text comes back through the step log
    if (step.dir === -1 && step.records?.size && this.groupSet.size) {
      for (const rk of step.records.keys()) {
        const i = rk.lastIndexOf(':')
        const hs = this.states.get(rk.slice(0, i))
        if (!hs || !hs.groupsByCol.size) continue
        const pk = Number(rk.slice(i + 1))
        const r = hs.sheet.rows.pos(physRow(pk))
        const c = hs.sheet.cols.pos(physCol(pk))
        if (r < 0 || c < 0) continue
        const g = this.groupAt(hs, r, c)
        if (g) this.dissolveForStep(g, step)
      }
    }
    // groups on other sheets whose references to this sheet lose an endpoint
    for (const g of [...this.groupSet]) {
      if (g.ss === ss || g.removed) continue
      for (const ref of g.refs) {
        if (ref.target !== ss) continue
        if (rows ? goneSet.has(ref.d1) || goneSet.has(ref.d2) : goneSet.has(ref.c1) || goneSet.has(ref.c2)) {
          this.dissolveForStep(g, step)
          break
        }
      }
    }
    this.groupsBeforeStep(ss, step)
    this.rangeCache.clear(true)
    this.rangeCache.sumsStep(ss.id, step.rows, step.ids, step.end)
    this.lastRead = undefined
    this.prevRead = undefined

    // 1. formulas on lines that left: park (to bring back with their lines) or drop
    if (gone.length) {
      const hosts: FNode[] = []
      if (rows) {
        const cols = sheet.cols
        const lim = Math.min(ss.scanCol, MAX_COLS - 1)
        for (let i = 0; i < gone.length; i++) {
          const rid = gone[i]
          for (let c = 0; c <= lim; c++) {
            const n = ss.nodes.get(physKey(rid, cols.id(c)))
            if (n) hosts.push(n)
          }
        }
      } else {
        for (const n of ss.nodes.values()) if (goneSet.has(n.cid)) hosts.push(n)
      }
      // undoing an insert removes lines that come back empty on redo: nothing to keep
      const keep = !(step.dir === -1 && fwdInsert)
      for (const n of hosts) {
        if (keep) this.park(n, step)
        else this.removeNode(n)
      }
      if (keep && hosts.length) this.parkedBy.set(step.change, hosts)
      ss.linesRemoved(rows, gone, step.insert ? max + 1 - gone.length : at)
    }
    // 2. formulas coming back with their lines (undo of a delete; lines an insert pushed off)
    if (back.length && step.dir === -1) {
      const list = this.parkedBy.get(step.change)
      if (list) {
        this.parkedBy.delete(step.change)
        for (const n of list) this.unpark(n, ss, step)
      }
    }
    // 3. bounds
    if (step.insert) {
      // lines brought back by undo carry their cells: the scan bound covers them
      if (rows) {
        if (ss.scanRow >= at) ss.scanRow = Math.min(max, ss.scanRow + k)
      } else {
        if (ss.scanCol >= at) ss.scanCol = Math.min(max, ss.scanCol + k)
        if (ss.depMaxCol >= at) ss.depMaxCol = Math.min(max, ss.depMaxCol + k)
      }
      if (step.dir === -1) {
        const b = sheet.cells.bounds()
        if (b) {
          if (b.end.row > ss.scanRow) ss.scanRow = b.end.row
          if (b.end.col > ss.scanCol) ss.scanCol = b.end.col
          // the maxima learn the restored cells
          const cells = sheet.cells
          if (rows) {
            for (let r = at; r < at + k; r++) for (let c = 0; c <= b.end.col; c++) if (cells.has(r * MAX_COLS + c)) ss.added(r, c)
          } else {
            for (let c = at; c < at + k; c++) cells.forEachInColumn(c, (r) => ss.added(r, c))
          }
        }
      }
    }
    // 4. (before any rewrite releases a spill) spill / blocked / circular-spill extents follow; anchors the band cuts recalculate
    const shiftEnd = (end: number): number => {
      if (step.insert) return end >= at ? Math.min(max, end + k) : end
      return end >= at + k ? end - k : end >= at ? at - 1 : end
    }
    const cuts = (a: number, end: number): boolean => (step.insert ? a < at && end >= at : !(end < at || a >= at + k))
    const follow = (n: FNode, ext: { r2: number; c2: number } | null): void => {
      if (!ext || n.ss !== ss) return
      const p = rows ? n.row : n.col
      const before = posBefore(step, rows ? n.rid : n.cid, p)
      const end = rows ? ext.r2 : ext.c2
      if (before >= 0 && cuts(before, end)) this.stepSeeds.add(n)
      const e = Math.max(p, shiftEnd(end))
      if (rows) ext.r2 = e
      else ext.c2 = e
    }
    for (const n of this.spillers) {
      follow(n, n.spill)
      if (n.anchorObj && n.ss === ss) {
        n.anchorObj.row = n.row
        n.anchorObj.col = n.col
      }
    }
    for (const n of this.blocked) {
      follow(n, n.blockedArea)
      if (n.ss === ss) this.stepSeeds.add(n)
    }
    for (const n of this.circSpills) follow(n, n.circSpill)
    for (const n of this.cycSpills) follow(n, n.cycSpill)
    // 5. formulas whose references the step destroys (or, undoing, the ones it rewrote)
    const cand = new Set<FNode>()
    if (gone.length) {
      const cd = ss.cellDeps
      const take = (e: FNode | Set<FNode> | undefined) => {
        if (e instanceof FNode) cand.add(e)
        else if (e) for (const x of e) cand.add(x)
      }
      if (rows && gone.length * MAX_COLS < cd.size) {
        const cols = sheet.cols
        const lim = Math.min(MAX_COLS - 1, ss.depMaxCol)
        for (let i = 0; i < gone.length; i++) for (let c = 0; c <= lim; c++) take(cd.get(physKey(gone[i], cols.id(c))))
      } else {
        for (const [pk, e] of cd) if (goneSet.has(rows ? physRow(pk) : physCol(pk))) take(e)
      }
      ss.ranges.withEndpoint(rows, gone, (g) => g.deps.forEach((x) => x instanceof FNode && cand.add(x)))
      // ranges running to the sheet end are registered on fixed numbers: their readers whose own
      // references hold a line that went (pushed off the end by an insert, or deleted: the first
      // one of A1:A1048576) are re-anchored too
      {
        const holds = (x: unknown): void => {
          if (!(x instanceof FNode) || x.ss !== ss || x.ids === null || cand.has(x)) return
          for (let i = rows ? 0 : 1; i < x.ids.length; i += 2) {
            if (goneSet.has(x.ids[i])) {
              cand.add(x)
              return
            }
          }
        }
        const edge = max - gone.length + 1
        if (rows) ss.ranges.queryRect(edge, 0, max, MAX_COLS - 1, (g) => g.deps.forEach(holds))
        else ss.ranges.queryRect(0, edge, MAX_ROWS - 1, max, (g) => g.deps.forEach(holds))
      }
      for (const n of this.textRefNodes) {
        if (n.ids === null) cand.add(n)
        else if (n.ss === ss) {
          for (let i = rows ? 0 : 1; i < n.ids.length; i += 2) {
            if (goneSet.has(n.ids[i])) {
              cand.add(n)
              break
            }
          }
        }
      }
    }
    if (step.dir === -1 && step.records?.size) {
      for (const key of step.records.keys()) {
        const i = key.lastIndexOf(':')
        const n = this.states.get(key.slice(0, i))?.nodes.get(Number(key.slice(i + 1)))
        if (n) cand.add(n)
      }
    }
    for (const n of cand) {
      if (n.parked || n.removed || n.key < 0) continue
      const host = n.ss.id
      // text written into the cell since the node was anchored (a cut/paste earlier in the same
      // transaction) is the newer one; it was written in the state before this step
      const { raw, tok: rawTok } = this.rawText(n.ss.sheet, n.key)
      const known = raw === undefined || raw === n.srcText || raw === this.renderNode(n, now)
      if (!known && rawTok >= step.tok) {
        // written after this step (during an undo replay): it already reflects it
        const t = this.log.translate(raw!, host, n.pk, rawTok, now)
        if (t !== this.renderNode(n, now)) this.rewrite(n, t)
        continue
      }
      const pre = known ? this.log.translate(n.srcText, host, n.pk, n.srcTok, step.tok - 1) : this.log.translate(raw!, host, n.pk, rawTok, step.tok - 1)
      const post = stepText(step, pre, host, n.pk, wb)
      const target = this.log.translate(post, host, n.pk, step.tok, now)
      // unchanged text, but the node's references no longer render it (an endpoint pushed off the
      // sheet end by an insert: A2:A1048576 stays anchored at the end): re-anchor it too, with a
      // record, so that undo restores the text exactly
      if (post === pre && known && (n.ids === null || this.renderNode(n, now) === target)) continue
      if (step.dir === 1) step.records!.set(host + ':' + n.pk, [pre, post])
      this.rewrite(n, target)
    }
    // 7. what to recalculate: groups whose rectangle grew or shrank, positional formulas, ...
    const lo = step.insert ? at : Math.max(0, at - 1)
    const hi = Math.min(step.insert ? at + k - 1 : at, max)
    // (a rectangle containing every inserted line, or spanning the seam of a delete; whole
    // columns / rows always: their contents shifted)
    const grew = (g: RangeGroup<FNode>): void => {
      const fixed = rows ? g.fixedRows : g.fixedCols
      const a = rows ? g.r1 : g.c1
      const b = rows ? g.r2 : g.c2
      if (fixed || (step.insert ? a <= at && b >= at + k - 1 : a <= at - 1 && b >= at)) this.stepStarts.push(g)
    }
    if (rows) ss.ranges.queryRect(lo, 0, hi, MAX_COLS - 1, grew)
    else ss.ranges.queryRect(0, lo, MAX_ROWS - 1, hi, grew)
    // group members whose ranges grew or shrank
    if (rows) this.pushRect(ss, lo, 0, hi, MAX_COLS - 1)
    else this.pushRect(ss, 0, lo, MAX_ROWS - 1, hi)
    for (const n of this.positionalNodes) this.stepSeeds.add(n)
    for (const n of this.threeDNodes) this.stepSeeds.add(n)
    for (const n of this.errRefNodes) this.stepSeeds.add(n)
    for (const n of this.tableUsers) this.stepSeeds.add(n)
    for (const n of this.arrayNodes) if (n.ss === ss) this.stepFallback = true
    if (ss.hasCse) this.stepFallback = true
  }

  /** Take a formula off the sheet with its line (its node is kept for undo). */
  private park(n: FNode, step: BandStep): void {
    // text-only formulas: freeze the text as it was before the step (the state undo returns to)
    if (n.ids === null) {
      n.srcText = this.log.translate(n.srcText, n.ss.id, n.pk, n.srcTok, step.tok - 1)
      n.srcTok = step.tok - 1
    }
    // its spilled cells that stay on the sheet are released (it is not there to own them), and
    // whatever reads them recalculates
    if (n.spill) {
      const ss = n.ss
      const rows = ss.sheet.rows
      const cols = ss.sheet.cols
      for (const [pk, o] of [...ss.spillOwner]) {
        if (o !== n) continue
        const r = rows.pos(physRow(pk))
        const c = cols.pos(physCol(pk))
        if (r < 0 || c < 0) {
          ss.spillOwner.delete(pk)
          continue
        }
        this.release(n, r * MAX_COLS + c)
        this.stepRects.push({ ss, r1: r, c1: c, r2: r, c2: c })
      }
      n.spill = null
      this.spillers.delete(n)
    }
    this.removeNode(n)
    n.removed = false
    n.parked = true
  }

  /** Bring a parked formula back with its line. */
  private unpark(n: FNode, ss: SheetState, step: BandStep): void {
    if (n.key < 0 || ss.nodes.has(n.pk)) return
    // back in the state it left: its frozen text holds from this step on
    if (n.ids === null) n.srcTok = step.tok
    const cell = ss.sheet.cells.peek(n.key)
    if (!cell || cell.formula === undefined) return
    n.parked = false
    n.ss = ss
    n.dirty = false
    n.spill = n.blockedArea = n.circSpill = n.cycSpill = null
    this.cycSpills.delete(n)
    n.circular = false
    // re-register its precedents (their sheet states may have been rebuilt meanwhile)
    const cd = n.cellDeps
    if (cd) {
      for (let i = 0; i < cd.length; i += 2) {
        const st = this.states.get((cd[i] as SheetState).id)
        if (!st) continue
        cd[i] = st
        this.linkCell(st, cd[i + 1] as number, n)
      }
    }
    const gs = n.groups
    if (gs) {
      for (let i = 0; i < gs.length; i += 2) {
        const st = this.states.get((gs[i] as SheetState).id)
        if (!st) continue
        gs[i] = st
        gs[i + 1] = st.ranges.readd(gs[i + 1] as RangeGroup<FNode>, n)
      }
    }
    ss.nodes.set(n.pk, n)
    this.flag(n)
    // its cell's text is whatever it held when the line left: the node's is current
    const obj = ss.sheet.cells.get(n.key)
    if (obj && obj.formula !== undefined) {
      const t = this.renderNode(n, this.tok)
      n.ast = null
      n.astTok = -1
      if (obj.formula !== t) {
        obj.formula = t
        ss.sheet.cells.noteWrite(n.key)
      }
      n.srcText = t
      n.srcTok = this.tok
      n.trust = true
    }
    this.stepSeeds.add(n)
  }

  /** Give a formula cell new text (a structural rewrite) and re-anchor its node, keeping the value. */
  private rewrite(n: FNode, text: string): void {
    const ss = n.ss
    const row = n.row
    const col = n.col
    this.suppressText++
    let cell: Cell | undefined
    try {
      cell = ss.sheet.cells.get(row * MAX_COLS + col)
    } finally {
      this.suppressText--
    }
    if (!cell || cell.formula === undefined) return
    cell.formula = text
    ss.sheet.cells.noteWrite(row * MAX_COLS + col)
    const spill = n.spill
    // its SUM caches stay valid across the step (row ids; the step marked what it touched): the
    // re-anchored node keeps them
    const sums = n.sums
    n.sums = null
    this.removeNode(n)
    if (spill) this.stepRects.push({ ss, r1: row, c1: col, r2: spill.r2, c2: spill.c2 })
    this.stepSeeds.delete(n)
    const m = this.createNode(ss, row, col, cell)
    if (sums) m.sums = sums
    this.stepSeeds.add(m)
  }
  private stepRects: Rect[] = []

  /**
   * After the band steps of a change set: recalculate only what they can change, or rebuild when
   * a step needs the fallback (CSE arrays, several bands, circular state, manual calc...).
   */
  private finishSteps(cs: ChangeSet, bands: BandChange[]): void {
    const simple =
      bands.length === 1 &&
      !this.stepFallback &&
      !cs.sheetList &&
      cs.structural.length === 1 &&
      !this.circular.size &&
      !this.pendingSeeds.size &&
      !this.pendingRects.length &&
      !this.workbook.props.iterativeCalc &&
      this.workbook.props.calcMode !== 'manual'
    const seeds = this.stepSeeds
    const starts = this.stepStarts
    const rects = this.stepRects
    this.stepSeeds = new Set()
    this.stepStarts = []
    this.stepRects = []
    this.stepFallback = false
    if (!simple) {
      this.bandFallbacks++
      this.rebuildInner()
      return
    }
    this.bandIncremental++
    const band = bands[0]
    const ss = this.states.get(band.sheetId)!
    const rowsAxis = band.kind === 'insertRows' || band.kind === 'deleteRows'
    // tables / merges moved with the lines (adjusted by commands)
    for (const id of cs.sheetProps) {
      const st = this.states.get(id)
      if (!st) continue
      const sig = this.signature(st.sheet)
      if (sig !== this.sheetSig.get(id)) {
        this.sheetSig.set(id, sig)
        this.buildTables()
        for (const n of [...this.tableUsers]) seeds.add(this.recollect(n, rects))
        for (const n of this.spillers) if (n.ss === st) seeds.add(n)
      }
    }
    if (cs.names) {
      this.buildNames()
      for (const n of [...this.nameUsers]) seeds.add(this.recollect(n, rects))
    } else if (this.ownSheetNames) {
      // a name without a sheet ($F$5) stays where it is on the sheet of the formula: other cells are there now
      for (const n of [...this.nameUsers]) if (n.ss === ss) seeds.add(this.recollect(n, rects))
    }
    // other edits in the same step: their keys may be in pre- or post-step coordinates
    const d = band.count
    for (const [sheetId, keys] of cs.cells) {
      const st = this.states.get(sheetId)
      if (!st) continue
      for (const kk of keys) {
        const r = Math.floor(kk / MAX_COLS)
        const c = kk - r * MAX_COLS
        const alts = st !== ss ? [[r, c]] : rowsAxis ? [[r, c], [r + d, c], [r - d, c]] : [[r, c], [r, c + d], [r, c - d]]
        for (const [ar, ac] of alts) {
          if (ar < 0 || ac < 0 || ar >= MAX_ROWS || ac >= MAX_COLS) continue
          this.cellChanged(st, ar * MAX_COLS + ac, seeds, rects)
        }
      }
    }
    const all: Vertex[] = [...starts]
    for (const n of seeds) if (!n.removed && !n.parked) all.push(n)
    this.recalcFrom(all, rects)
  }

  /**
   * Cut/paste (moveRange, text path): commands rewrote the formulas referencing the moved block or
   * the overwritten destination (not marked as cell edits); re-anchor every such formula whose text
   * changed. The moved and overwritten cells themselves are in cs.cells. False: rebuild instead.
   */
  private moveCandidates(cs: ChangeSet, seeds: Set<FNode>, rects: Rect[]): boolean {
    for (const c of cs.structural) {
      if (c.kind !== 'moveRange') return false
      const rows = Math.abs(c.from.end.row - c.from.start.row)
      const cols = Math.abs(c.from.end.col - c.from.start.col)
      const r0 = Math.min(c.from.start.row, c.from.end.row)
      const c0 = Math.min(c.from.start.col, c.from.end.col)
      const dest = { start: { row: r0 + c.dRow, col: c0 + c.dCol }, end: { row: r0 + c.dRow + rows, col: c0 + c.dCol + cols } }
      for (const [sheetId, range] of [[c.sheetId, c.from], [c.toSheetId, dest]] as const) {
        const refs = FormulaEngine.prototype.formulaCellsReferencing.call(this, sheetId, range)
        if (!refs) return false
        for (const r of refs) {
          const ss = this.states.get(r.sheetId)
          if (!ss) return false
          for (const k of r.keys) this.cellChanged(ss, k, seeds, rects)
        }
      }
    }
    // references a cut destroyed (#REF!) come back on undo: those formulas are re-read too
    for (const n of [...this.errRefNodes]) if (!n.removed && !n.parked && n.key >= 0) this.cellChanged(n.ss, n.key, seeds, rects)
    return true
  }

  // =========================================================================
  // Formula groups (groups.ts)
  // =========================================================================

  /** Every live group. */
  private groupSet = new Set<FGroup>()
  /** Template identity numbers (group signatures). */
  private templateIds = new WeakMap<Node, number>()
  private nextTemplateId = 1
  /** Groups split / dissolved (diagnostics / tests). */
  groupSplits = 0

  /** Added to the token to make every formula text stale at once (no order change). */
  private textEpoch = 0
  private hints: { sheetId: string; row: number; col: number; r2: number; formula: string }[] = []
  private hintedGroups: FGroup[] = []

  /**
   * Importer hint (xlsx shared formulas): the formula cells of `range` (one column, starting at
   * `anchor`) are `anchorFormula` filled down. At the next rebuild they become one formula group
   * directly (no per-cell parse or node). Every cell of the range must hold a formula; its text may
   * be the anchor's (the engine renders each member's own text). Ignored unless formula groups are
   * enabled, for ranges that are not a single column, and for formulas groups cannot represent.
   */
  addFormulaGroupHint(sheetId: string, anchor: CellAddress, range: RangeAddress, anchorFormula: string): void {
    const c1 = Math.min(range.start.col, range.end.col)
    const c2 = Math.max(range.start.col, range.end.col)
    const r1 = Math.min(range.start.row, range.end.row)
    const r2 = Math.max(range.start.row, range.end.row)
    if (!this.groupsOn || c1 !== c2 || anchor.col !== c1 || anchor.row !== r1 || r2 - r1 + 1 < 2) return
    const f = anchorFormula.startsWith('=') ? anchorFormula.slice(1) : anchorFormula
    this.hints.push({ sheetId, row: r1, col: c1, r2, formula: f })
  }

  /** Turn the pending hints into groups (linked after the nodes exist); returns sheet -> member keys. */
  private takeHints(): Map<SheetState, Set<number>> | null {
    if (!this.hints.length) return null
    const out = new Map<SheetState, Set<number>>()
    for (const h of this.hints) {
      const ss = this.states.get(h.sheetId)
      if (!ss) continue
      const shape = scanShape(h.formula)
      const t = shape && shapeTemplate(h.formula, shape)
      const plan = t ? depPlan(t) : null
      const kernel = t ? kernelOf(t) : null
      if (!shape || !t || !plan || !kernel || plan.volatile || plan.positional || plan.dynamicRef || plan.usesHidden || plan.online) continue
      const sheet = ss.sheet
      const cells = sheet.cells
      // every member must be a formula cell (stop at the first that is not)
      let r2 = h.row
      while (r2 + 1 <= h.r2 && cells.peekRaw(r2 + 1, h.col)?.formula !== undefined) r2++
      if (r2 === h.row || cells.peekRaw(h.row, h.col)?.formula === undefined) continue
      // a chain reads only above itself
      if (shape.refs.some((r) => r.c1 <= h.col && r.c2 >= h.col && (r.ar1 || r.ar2 || r.r2 >= h.row))) continue
      const rows = sheet.rows
      const cols = sheet.cols
      const refs: GroupRef[] = shape.refs.map((info) => ({
        info,
        target: null,
        rel1: !info.ar1,
        rel2: !info.ar2,
        d1: info.ar1 ? rows.id(info.r1) : info.r1 - h.row,
        d2: info.ar2 ? rows.id(info.r2) : info.r2 - h.row,
        c1: cols.id(info.c1),
        c2: cols.id(info.c2),
        rg: null
      }))
      const pieces: string[] = []
      let last = 0
      for (let i = 0; i < shape.refs.length; i++) {
        pieces.push(h.formula.slice(last, shape.spans[2 * i]))
        last = shape.spans[2 * i + 1]
      }
      pieces.push(h.formula.slice(last))
      const g = new FGroup(ss, cols.id(h.col), rows.id(h.row), rows.id(r2), t, kernel, refs, pieces)
      const col = h.col
      g.selfDown = refs.some((r) => r.rel2 && r.d2 < 0 && cols.pos(r.c1) <= col && cols.pos(r.c2) >= col)
      this.hintedGroups.push(g)
      let keys = out.get(ss)
      if (!keys) out.set(ss, (keys = new Set()))
      for (let r = h.row; r <= r2; r++) keys.add(r * MAX_COLS + h.col)
    }
    this.hints = []
    return out.size ? out : null
  }

  /** Formula groups currently in use (diagnostics / tests). */
  get groupCount(): number {
    return this.groupSet.size
  }

  /** Formula cells held by groups (members, not FNodes; diagnostics / tests). */
  get groupedCellCount(): number {
    let n = 0
    for (const g of this.groupSet) n += g.size
    return n
  }

  /**
   * Rebuild: find vertical runs of one groupable formula (same template, same relative references)
   * in each column BEFORE nodes are created, and make them groups directly (their members get no
   * FNode, AST or per-cell dependency). Returns the indexes (into fKeys) of the members.
   */
  private *planGroups(fSheets: SheetState[], fKeys: number[], fCells: Cell[], order: Int32Array | null): Generator<BuildProgress, Set<number>> {
    const skip = new Set<number>()
    if (!this.groupsOn) return skip
    const min = engineFlags.groupMin
    // per (sheet, column): formula indexes, in row order (canonical order is row-major)
    const byCol = new Map<SheetState, Map<number, number[]>>()
    for (let j = 0; j < fKeys.length; j++) {
      if ((j & 16383) === 16383) yield { phase: 'graph', done: 0, total: fKeys.length }
      const i = order ? order[j] : j
      const k = fKeys[i]
      const c = k % MAX_COLS
      let m = byCol.get(fSheets[i])
      if (!m) byCol.set(fSheets[i], (m = new Map()))
      let l = m.get(c)
      if (!l) m.set(c, (l = []))
      l.push(i)
    }
    for (const [ss, cols] of byCol) {
      for (const [col, list] of cols) {
        if (list.length < min) continue
        let start = 0
        let sig: string | null = null
        const flush = (from: number, to: number): void => {
          if (sig === null || to - from + 1 < min) return
          const first = list[from]
          const row0 = Math.floor(fKeys[first] / MAX_COLS)
          const row1 = Math.floor(fKeys[list[to]] / MAX_COLS)
          const g = this.groupFromText(ss, col, row0, row1, fCells[first].formula!)
          if (!g) return
          this.plannedGroups.push(g)
          for (let j = from; j <= to; j++) skip.add(list[j])
        }
        let prevRow = -2
        for (let j = 0; j <= list.length; j++) {
          if ((++this.planned & 255) === 0) yield { phase: 'graph', done: 0, total: fKeys.length }
          const i = j < list.length ? list[j] : -1
          const row = i >= 0 ? Math.floor(fKeys[i] / MAX_COLS) : -1
          const s = i >= 0 && !fCells[i].arrayRange ? this.textSignature(fCells[i].formula!, row, col, ss) : null
          if (s !== null && s === sig && row === prevRow + 1) {
            prevRow = row
            continue
          }
          flush(start, j - 1)
          start = j
          sig = s
          prevRow = row
        }
      }
    }
    return skip
  }
  private plannedGroups: FGroup[] = []
  private planned = 0

  /** Group key of a formula at (row, col): template + references relative to the row (null: not groupable). */
  private textSignature(text: string, row: number, col: number, host: SheetState): string | null {
    const shape = scanShape(text, true)
    if (!shape) return null
    const t = shapeTemplate(text, shape)
    const plan = t ? depPlan(t) : null
    if (!t || !plan || plan.volatile || plan.positional || plan.dynamicRef || plan.usesHidden || plan.errRef || plan.online) return null
    let tid = this.templateIds.get(t)
    if (tid === undefined) this.templateIds.set(t, (tid = this.nextTemplateId++))
    let s = String(tid)
    for (let i = 0; i < shape.refs.length; i++) {
      const r = shape.refs[i]
      let start = shape.spans[2 * i]
      let target = ''
      if (r.sheet !== undefined) {
        // another sheet: only fully absolute references (they follow their lines by id)
        const id = this.sheetIdByName(r.sheet)
        if (!id || id === host.id || !(r.ar1 && r.ar2 && r.ac1 && r.ac2)) return null
        const prefix = quoteSheetName(r.sheet) + '!'
        if (text.slice(start, start + prefix.length) !== prefix) return null
        start += prefix.length
        target = id + '!'
      } else if (r.c1 <= col && r.c2 >= col && (r.ar1 || r.ar2 || r.r2 >= row)) {
        // reads of its own column: only strictly above itself (a chain), never itself or below
        return null
      }
      // members render their references canonically: the text must already be canonical
      if (!canonicalRef(text, start, shape.spans[2 * i + 1])) return null
      s += '|' + target
      s += `|${r.kind}${r.ar1 ? 'a' + r.r1 : r.r1 - row},${r.ar2 ? 'a' + r.r2 : r.r2 - row},${r.c1},${r.c2},${r.ar1 ? 1 : 0}${r.ac1 ? 1 : 0}${r.ar2 ? 1 : 0}${r.ac2 ? 1 : 0}`
    }
    return s
  }

  /** A group of `text` (written at row0) filled down rows row0..row1 of a column (null: not groupable). */
  private groupFromText(ss: SheetState, col: number, row0: number, row1: number, text: string): FGroup | null {
    const shape = scanShape(text, true)
    const t = shape && shapeTemplate(text, shape)
    if (!shape || !t) return null
    const cols = ss.sheet.cols
    const refs: GroupRef[] = []
    for (const info of shape.refs) {
      const target = info.sheet !== undefined ? this.states.get(this.sheetIdByName(info.sheet) ?? '') : undefined
      if (info.sheet !== undefined && !target) return null
      const tr = (target ?? ss).sheet.rows
      const tc = (target ?? ss).sheet.cols
      refs.push({
        info,
        target: target ?? null,
        rel1: !info.ar1,
        rel2: !info.ar2,
        d1: info.ar1 ? tr.id(info.r1) : info.r1 - row0,
        d2: info.ar2 ? tr.id(info.r2) : info.r2 - row0,
        c1: tc.id(info.c1),
        c2: tc.id(info.c2),
        rg: null
      })
    }
    const pieces: string[] = []
    let last = 0
    for (let i = 0; i < shape.refs.length; i++) {
      pieces.push(text.slice(last, shape.spans[2 * i]))
      last = shape.spans[2 * i + 1]
    }
    pieces.push(text.slice(last))
    const g = new FGroup(ss, cols.id(col), ss.sheet.rows.id(row0), ss.sheet.rows.id(row1), t, kernelOf(t), refs, pieces)
    g.selfDown = refs.some((r) => !r.target && r.rel2 && r.d2 < 0 && cols.pos(r.c1) <= col && cols.pos(r.c2) >= col)
    return g
  }

  /** Register a group's dependency rectangles and index it. */
  private linkGroup(g: FGroup): void {
    const ss = g.ss as SheetState
    const rows = ss.sheet.rows
    const cols = ss.sheet.cols
    const r1 = g.row1
    const r2 = g.row2
    const col = g.col
    for (const ref of g.refs) {
      ref.rg = null
      if (ref.target) {
        const ts = ref.target as SheetState
        const a = ts.sheet.rows.pos(ref.d1)
        const b = ts.sheet.rows.pos(ref.d2)
        const tc1 = ts.sheet.cols.pos(ref.c1)
        const tc2 = ts.sheet.cols.pos(ref.c2)
        if (a < 0 || b < a || tc1 < 0 || tc2 < tc1) continue
        ref.rg = ts.ranges.add(false, false, ref.d1, ref.c1, ref.d2, ref.c2, g as unknown as FNode) as unknown as RangeGroup<unknown>
        if (tc2 > ts.depMaxCol) ts.depMaxCol = tc2
        continue
      }
      const c1 = cols.pos(ref.c1)
      const c2 = cols.pos(ref.c2)
      const a = ref.rel1 ? r1 + ref.d1 : rows.pos(ref.d1)
      let b = ref.rel2 ? r2 + ref.d2 : rows.pos(ref.d2)
      // its own chain: only the targets above the group are outside it
      if (ref.rel2 && ref.d2 < 0 && c1 <= col && c2 >= col) b = Math.min(b, r1 - 1)
      if (b < a) continue
      if (a < 0 || b < 0 || c1 < 0 || c2 < 0) continue
      const lo = Math.max(0, Math.min(a, b))
      const hi = Math.min(MAX_ROWS - 1, Math.max(a, b))
      ref.rg = ss.ranges.add(false, false, rows.id(lo), ref.c1, rows.id(hi), ref.c2, g as unknown as FNode) as unknown as RangeGroup<unknown>
      if (c2 > ss.depMaxCol) ss.depMaxCol = c2
    }
    let list = ss.groupsByCol.get(g.cid)
    if (!list) ss.groupsByCol.set(g.cid, (list = []))
    if (!list.includes(g)) {
      list.push(g)
      list.sort((x, y) => x.row1 - y.row1)
    }
    this.groupSet.add(g)
  }

  private unlinkGroup(g: FGroup): void {
    const ss = g.ss as SheetState
    for (const ref of g.refs) {
      if (ref.rg) ((ref.target ?? ss) as SheetState).ranges.remove(ref.rg as unknown as RangeGroup<FNode>, g as unknown as FNode)
      ref.rg = null
    }
    const list = ss.groupsByCol.get(g.cid)
    if (list) {
      const i = list.indexOf(g)
      if (i >= 0) list.splice(i, 1)
      if (!list.length) ss.groupsByCol.delete(g.cid)
    }
    this.groupSet.delete(g)
  }

  /** Positions of a member's references ([r1, c1, r2, c2] each; r1 = -1: #REF!). */
  /**
   * `rowPos` / `colPos` replace the positions of the references to sheet `preSheet` (default: the
   * group's own sheet), e.g. with the positions before a band step.
   */
  private memberPos(g: FGroup, row: number, rowPos?: (id: number) => number, colPos?: (id: number) => number, preSheet?: string): number[] {
    const host = g.ss as SheetState
    const pre = preSheet ?? host.id
    const out = new Array<number>(g.refs.length * 4)
    for (let i = 0; i < g.refs.length; i++) {
      const ref = g.refs[i]
      const ts = (ref.target ?? host) as SheetState
      const sheet = ts.sheet
      const over = ts.id === pre
      const rp = (over && rowPos) || ((id: number) => sheet.rows.pos(id))
      const cp = (over && colPos) || ((id: number) => sheet.cols.pos(id))
      const r1 = ref.rel1 ? row + ref.d1 : rp(ref.d1)
      const r2 = ref.rel2 ? row + ref.d2 : rp(ref.d2)
      const c1 = cp(ref.c1)
      const c2 = cp(ref.c2)
      const bad = r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0 || r1 >= MAX_ROWS || r2 >= MAX_ROWS
      out[4 * i] = bad ? -1 : r1
      out[4 * i + 1] = c1
      out[4 * i + 2] = r2
      out[4 * i + 3] = c2
    }
    return out
  }

  /** A member's formula text (optionally at other positions: before a band step). */
  private renderMember(g: FGroup, row: number, rowPos?: (id: number) => number, colPos?: (id: number) => number, preSheet?: string): string {
    if (!rowPos && !colPos) {
      const fast = this.memberRenderer(g)
      if (fast) {
        const t = fast(row)
        if (t !== null) return t
      }
    }
    const pos = this.memberPos(g, row, rowPos, colPos, preSheet)
    let out = g.pieces[0]
    for (let i = 0; i < g.refs.length; i++) {
      const r1 = pos[4 * i]
      out += r1 < 0 ? '#REF!' : formatRefInfo({ ...g.refs[i].info, r1, c1: pos[4 * i + 1], r2: pos[4 * i + 2], c2: pos[4 * i + 3] }, quoteSheetName)
      out += g.pieces[i + 1]
    }
    return out
  }

  /**
   * A fast renderer of a group's member text at the current token: column letters, dollar signs
   * and fixed rows are precomputed per reference, only relative row numbers vary (null when a
   * member's reference is out of the sheet: the general path renders #REF!).
   */
  private memberRenderer(g: FGroup): ((row: number) => string | null) | null {
    const tok = this.token()
    if (g.renderTok === tok && g.renderer) return g.renderer
    const sheet = (g.ss as SheetState).sheet
    const D = '$'
    const parts: { lit: string; a: string; rel1: boolean; d1: number; mid: string; rel2: boolean; d2: number; range: boolean }[] = []
    for (let i = 0; i < g.refs.length; i++) {
      const ref = g.refs[i]
      const info = ref.info
      if (info.kind !== 'cell' && info.kind !== 'range') return null
      const ts = ref.target ? (ref.target as SheetState).sheet : sheet
      const c1 = ts.cols.pos(ref.c1)
      const c2 = ts.cols.pos(ref.c2)
      if (c1 < 0 || c2 < 0) return null
      const ab1 = ref.rel1 ? 0 : ts.rows.pos(ref.d1)
      const ab2 = ref.rel2 ? 0 : ts.rows.pos(ref.d2)
      if (ab1 < 0 || ab2 < 0) return null
      parts.push({
        lit: g.pieces[i],
        a: (info.sheet !== undefined ? quoteSheetName(info.sheet) + '!' : '') + (info.ac1 ? D : '') + colLetters(c1) + (info.ar1 ? D : ''),
        rel1: ref.rel1,
        d1: ref.rel1 ? ref.d1 : ab1,
        mid: info.kind === 'range' ? ':' + (info.ac2 ? D : '') + colLetters(c2) + (info.ar2 ? D : '') : '',
        rel2: ref.rel2,
        d2: ref.rel2 ? ref.d2 : ab2,
        range: info.kind === 'range'
      })
    }
    const tail = g.pieces[g.refs.length]
    const fn = (row: number): string | null => {
      let out = ''
      for (const p of parts) {
        const r1 = p.rel1 ? row + p.d1 : p.d1
        if (r1 < 0 || r1 >= MAX_ROWS) return null
        out += p.lit + p.a + (r1 + 1)
        if (p.range) {
          const r2 = p.rel2 ? row + p.d2 : p.d2
          if (r2 < 0 || r2 >= MAX_ROWS) return null
          out += p.mid + (r2 + 1)
        }
      }
      return out + tail
    }
    g.renderTok = tok
    g.renderer = fn
    return fn
  }

  /** Evaluate a group's dirty members in row order; changes propagate to readers. */
  private orderedNode: FNode | null = null
  private spool: VCol[] = []

  /** Bulk SUM (see KEnv.sum): columns read in bulk, added row-major like the per-cell loop. */
  private bulkSum(ss: SheetState, r1: number, c1: number, r2: number, c2: number, st: { s: number; comp: number }, node?: FNode): Scalar | null {
    // a large first range of a node: the exact incremental total when the range is exact-safe
    if (node !== undefined && st.s === 0 && st.comp === 0 && (r2 - r1 + 1) * (c2 - c1 + 1) >= SUM_CACHE_MIN && !this.options.noRangeCache) {
      const cols = ss.sheet.cols
      const key = sumKey(cols.id(c1), cols.id(c2), 0)
      let c = node.sums?.get(key)
      if (c === undefined) {
        c = new SumCache(ss.sheet, key)
        ;(node.sums ??= new Map()).set(key, c)
        this.rangeCache.addSum(ss.id, c)
      }
      const t = c.total(r1, c1, r2, c2)
      if (t !== null) {
        st.s = t
        st.comp = 0
        return null
      }
    }
    const n = r2 - r1 + 1
    const w = c2 - c1 + 1
    const cols: VCol[] = []
    for (let k = 0; k < w; k++) {
      let c = this.spool[k]
      if (!c || c.nums.length < n) c = this.spool[k] = { nums: new Float64Array(Math.max(n, 1024)), kinds: new Uint8Array(Math.max(n, 1024)), others: [], base: r1, len: n }
      c.others.length = 0
      ss.sheet.cells.readColumn(c1 + k, r1, r2, c.nums, c.kinds, c.others)
      cols.push(c)
    }
    let s = st.s
    let comp = st.comp
    for (let i = 0; i < n; i++) {
      for (let k = 0; k < w; k++) {
        const c = cols[k]
        const kd = c.kinds[i]
        if (kd === 1) {
          const y = c.nums[i] - comp
          const t = s + y
          comp = t - s - y
          s = t
        } else if (kd === 2) {
          const v = errorOf(c.others[i])
          if (v) return v
        }
      }
    }
    st.s = s
    st.comp = comp
    return null
  }

  /** Scratch columns for vector group evaluation (reused). */
  private vpool: VCol[] = []

  private vcol(n: number, idx: number): VCol {
    let c = this.vpool[idx]
    if (!c || c.nums.length < n) {
      const size = Math.max(n, c ? c.nums.length * 2 : 1024)
      c = this.vpool[idx] = { nums: new Float64Array(size), kinds: new Uint8Array(size), others: [], base: 0, len: 0 }
    }
    c.others.length = 0
    return c
  }

  /**
   * A group's dirty members over bulk-read columns with its numeric vector kernel (members it
   * cannot handle exactly go through the scalar path). Only in topological order (every precedent
   * already calculated). False when the group has no vector kernel (nothing done).
   */
  private evalGroupVector(g: FGroup, maxRows = Infinity): boolean {
    // (the shared template does not tell references to another sheet apart: scalar path)
    if (g.vk === undefined) g.vk = g.refs.some((r) => r.target) ? null : vectorKernelOf(g.template)
    const vk = g.vk
    if (!vk) return false
    const ss = g.ss as SheetState
    const sheet = ss.sheet
    const cells = sheet.cells
    const rows = sheet.rows
    const cols = sheet.cols
    const col = g.col
    const nr = g.refs.length
    const rel1: boolean[] = new Array(nr)
    const rel2: boolean[] = new Array(nr)
    const d1: number[] = new Array(nr)
    const d2: number[] = new Array(nr)
    const c1s: number[] = new Array(nr)
    const c2s: number[] = new Array(nr)
    for (let i = 0; i < nr; i++) {
      const ref = g.refs[i]
      rel1[i] = ref.rel1
      rel2[i] = ref.rel2
      d1[i] = ref.rel1 ? ref.d1 : rows.pos(ref.d1)
      d2[i] = ref.rel2 ? ref.d2 : rows.pos(ref.d2)
      c1s[i] = cols.pos(ref.c1)
      c2s[i] = cols.pos(ref.c2)
      if ((!ref.rel1 && d1[i] < 0) || (!ref.rel2 && d2[i] < 0) || c1s[i] < 0 || c2s[i] < c1s[i]) return false
    }
    const lo = g.lo
    const hiDirty = g.hi
    const hiAll = g.selfDown ? g.row2 : g.hi
    const hi = Math.min(hiAll, lo + maxRows - 1)
    g.lo = 1
    g.hi = 0
    let stopped = false
    const lastUsed = Math.max(ss.scanRow, hi)
    // bulk-read every column every member reads
    const vcols: VCol[][] = new Array(nr)
    const selfCols: VCol[] = []
    let maxSelf = 0
    let slot = 0
    for (let i = 0; i < nr; i++) {
      const a = Math.max(0, rel1[i] ? lo + d1[i] : d1[i])
      const b = Math.min(lastUsed, MAX_ROWS - 1, rel2[i] ? hi + d2[i] : d2[i])
      const list: VCol[] = []
      for (let c = c1s[i]; c <= c2s[i]; c++) {
        const n = Math.max(0, b - a + 1)
        const vc = this.vcol(n, slot++)
        vc.base = a
        vc.len = n
        if (n) cells.readColumn(c, a, b, vc.nums, vc.kinds, vc.others)
        list.push(vc)
        if (c === col) {
          selfCols.push(vc)
          if (rel1[i] && -d1[i] > maxSelf) maxSelf = -d1[i]
        }
      }
      vcols[i] = list
    }
    const objs: (Cell | undefined)[] = new Array(hi - lo + 1)
    cells.objectsInColumn(col, lo, hi, objs)
    const env: VEnv = { row: 0, bad: false, err: null, cols: vcols, rel1, rel2, d1, d2 }
    const vc = this.vc
    let cmin = -1
    let cmax = -1
    let same = 0
    g.computing = true
    try {
      for (let r = lo; r <= hi; r++) {
        this.evaluations++
        env.row = r
        env.bad = false
        env.err = null
        let val: CellValue = vk(env)
        if (!env.bad && env.err !== null) val = env.err
        else if (env.bad) {
          try {
            val = this.memberValue(g, r)
          } catch (e) {
            if (e !== GROUP_SPILLS) throw e
            g.computing = false
            this.groupSpilled(g)
            return true
          }
        }
        const cell = objs[r - lo]
        if (cell === undefined || cell.formula === undefined) continue
        const old = cell.value
        if (old === val || (isError(old) && isError(val) && sameError(old, val))) same++
        else {
          same = 0
          cell.value = val
          if (vc) this.noteValue(ss, r * MAX_COLS + col)
          if (cmin < 0) cmin = r
          cmax = r
        }
        for (let k = 0; k < selfCols.length; k++) {
          const sc = selfCols[k]
          const x = r - sc.base
          if (x < 0 || x >= sc.len) continue
          if (typeof val === 'number') {
            sc.nums[x] = val
            sc.kinds[x] = 1
          } else {
            sc.others[x] = val
            sc.kinds[x] = val === null ? 0 : 2
          }
        }
        // past the dirty members, a chain stops once its own values stop changing
        if (g.selfDown && r > hiDirty && same >= maxSelf && maxSelf > 0) {
          stopped = true
          break
        }
      }
    } finally {
      g.computing = false
    }
    // the rest of a chunked evaluation stays dirty
    if (!stopped && hi < hiAll) g.mark(hi + 1, Math.max(hiDirty, hi + 1))
    if (cmin >= 0) {
      cells.noteWriteRows(cmin, cmax)
      if (this.rangeCache.size) this.invalidate(ss.id, cmin, col, cmax, col)
      this.pushRect(ss, cmin, col, cmax, col)
    }
    return true
  }

  /**
   * The references of a group that vary per member, when a member's result is a function of the
   * values they read: every other reference is fixed (absolute rows), every varying one is a single
   * relative cell on the group's sheet, and the template is value-only (memoisableTemplate). Null
   * when the group is not memoisable.
   */
  private memoPlan(g: FGroup): number[] | null {
    if (!memoisableTemplate(g.template)) return null
    const out: number[] = []
    for (let i = 0; i < g.refs.length; i++) {
      const ref = g.refs[i]
      if (!ref.rel1 && !ref.rel2) continue
      if (ref.target || ref.info.kind !== 'cell' || !ref.rel1 || !ref.rel2 || ref.d1 !== ref.d2 || ref.c1 !== ref.c2) return null
      out.push(i)
    }
    return out
  }

  /**
   * A group's dirty members with a per-pass memo (ordered evaluation only: every precedent is
   * calculated, so the fixed references read the same values for every member): members whose
   * varying cells hold the same values (same types) get the same result, computed once by the
   * scalar kernel / interpreter. Bit-identical to evaluating every member. False when the group is
   * not memoisable (nothing done).
   */
  private evalGroupMemo(g: FGroup, maxRows: number): boolean {
    if (g.memo === undefined) g.memo = this.memoPlan(g)
    const plan = g.memo
    if (plan === null) return false
    const ss = g.ss as SheetState
    const sheet = ss.sheet
    const cells = sheet.cells
    const cols = sheet.cols
    const col = g.col
    const nv = plan.length
    const ds: number[] = new Array(nv)
    const cs: number[] = new Array(nv)
    for (let k = 0; k < nv; k++) {
      const ref = g.refs[plan[k]]
      ds[k] = ref.d1
      cs[k] = cols.pos(ref.c1)
      if (cs[k] < 0) return false
    }
    const lo = g.lo
    const hiDirty = g.hi
    const hiAll = g.selfDown ? g.row2 : g.hi
    const hi = Math.min(hiAll, lo + maxRows - 1)
    g.lo = 1
    g.hi = 0
    let stopped = false
    // bulk-read the varying cells of every member
    const bufs: VCol[] = new Array(nv)
    const selfBufs: VCol[] = []
    let maxSelf = 0
    for (let k = 0; k < nv; k++) {
      const a = Math.max(0, lo + ds[k])
      const b = Math.min(MAX_ROWS - 1, hi + ds[k])
      const n = Math.max(0, b - a + 1)
      const vc = this.vcol(n, k)
      vc.base = a
      vc.len = n
      if (n) cells.readColumn(cs[k], a, b, vc.nums, vc.kinds, vc.others)
      bufs[k] = vc
      if (cs[k] === col) {
        selfBufs.push(vc)
        if (-ds[k] > maxSelf) maxSelf = -ds[k]
      }
    }
    const objs: (Cell | undefined)[] = new Array(hi - lo + 1)
    cells.objectsInColumn(col, lo, hi, objs)
    // single varying number: a number-keyed map (no key strings); otherwise typed string keys
    const numMemo = new Map<number, CellValue>()
    const strMemo = new Map<string, CellValue>()
    const vcSet = this.vc
    let cmin = -1
    let cmax = -1
    let same = 0
    // the memo stops (for this pass) when the inputs hardly repeat
    let useMemo = true
    let tries = 0
    let hits = 0
    g.computing = true
    try {
      for (let r = lo; r <= hi; r++) {
        this.evaluations++
        let nkey = NaN
        let skey: string | null = nv === 0 ? '' : null
        let bypass = !useMemo
        for (let k = 0; k < nv && !bypass; k++) {
          const row = r + ds[k]
          const vc = bufs[k]
          const x = row - vc.base
          if (row < 0 || row >= MAX_ROWS || x < 0 || x >= vc.len) {
            bypass = true
            break
          }
          const kd = vc.kinds[x]
          let part: string
          if (kd === 1) {
            const v = vc.nums[x]
            if (v === 0 && 1 / v < 0) {
              bypass = true // -0: keep the interpreter's exact behaviour
              break
            }
            if (nv === 1) {
              nkey = v
              break
            }
            part = 'n' + v
          } else if (kd === 0) part = 'z'
          else {
            const v = vc.others[x]
            if (typeof v === 'string') part = 's' + v.length + ':' + v
            else if (typeof v === 'boolean') part = v ? 'b1' : 'b0'
            else if (isErr(v)) part = 'e' + v.code
            else {
              bypass = true
              break
            }
          }
          skey = skey === null ? part : skey + '|' + part
        }
        let val: CellValue | undefined
        if (!bypass) {
          val = skey === null ? numMemo.get(nkey) : strMemo.get(skey)
          tries++
          if (val !== undefined) hits++
          else if (tries === 4096 && hits < 1024) useMemo = false
        }
        if (val === undefined) {
          const prevClean = this.cleanReads
          this.cleanReads = true
          try {
            val = this.memberValue(g, r)
          } catch (e) {
            if (e !== GROUP_SPILLS) throw e
            g.computing = false
            this.groupSpilled(g)
            return true
          } finally {
            this.cleanReads = prevClean
          }
          if (!bypass && numMemo.size + strMemo.size < 65536) {
            if (skey === null) numMemo.set(nkey, val)
            else strMemo.set(skey, val)
          }
        }
        const cell = objs[r - lo]
        if (cell === undefined || cell.formula === undefined) continue
        const old = cell.value
        if (old === val || (isError(old) && isError(val) && sameError(old, val))) same++
        else {
          same = 0
          cell.value = val
          if (vcSet) this.noteValue(ss, r * MAX_COLS + col)
          if (cmin < 0) cmin = r
          cmax = r
        }
        for (let k = 0; k < selfBufs.length; k++) {
          const sc = selfBufs[k]
          const x = r - sc.base
          if (x < 0 || x >= sc.len) continue
          if (typeof val === 'number') {
            sc.nums[x] = val
            sc.kinds[x] = 1
          } else {
            sc.others[x] = val
            sc.kinds[x] = val === null ? 0 : 2
          }
        }
        // past the dirty members, a chain stops once its own values stop changing
        if (g.selfDown && r > hiDirty && same >= maxSelf && maxSelf > 0) {
          stopped = true
          break
        }
      }
    } finally {
      g.computing = false
    }
    if (!stopped && hi < hiAll) g.mark(hi + 1, Math.max(hiDirty, hi + 1))
    if (cmin >= 0) {
      cells.noteWriteRows(cmin, cmax)
      if (this.rangeCache.size) this.invalidate(ss.id, cmin, col, cmax, col)
      this.pushRect(ss, cmin, col, cmax, col)
    }
    return true
  }

  /** One member's value through the scalar kernel (or the interpreter): never null. */
  private memberValue(g: FGroup, r: number): CellValue {
    const ss = g.ss as SheetState
    const pos = this.memberPos(g, r)
    const sheets = (g.sheetIds ??= g.refs.map((ref) => (ref.target ? (ref.target as SheetState).id : undefined)))
    const env: KEnv = { host: this as EngineHost, sheetId: ss.id, pos, sheets }
    let v: Scalar | Matrix | typeof FALLBACK
    try {
      v = g.kernel ? g.kernel(env) : FALLBACK
      if (v === FALLBACK) {
        const refs: RefInfo[] = g.refs.map((ref, i) =>
          pos[4 * i] < 0
            ? { kind: 'error', r1: 0, c1: 0, r2: 0, c2: 0, ar1: false, ac1: false, ar2: false, ac2: false }
            : { ...ref.info, r1: pos[4 * i], c1: pos[4 * i + 1], r2: pos[4 * i + 2], c2: pos[4 * i + 3] }
        )
        const ast = instantiateShape(g.template, { key: '', refs, spans: [] })
        const ctx = new Ctx(this, ss.id, r, g.col)
        v = finalizeResult(evalNode(ast, ctx), ctx)
      }
    } catch (e) {
      if (e === GROUP_SPILLS) throw e
      v = isErr(e) ? e : ERR.CALC
    }
    if (v instanceof Matrix && (v.rows > 1 || v.cols > 1)) throw GROUP_SPILLS
    const val: CellValue = v instanceof Matrix ? (v.data[0] ?? null) : (v as Scalar)
    return val === null ? 0 : val
  }

  /** A member's result would spill: the group becomes ordinary formulas, calculated next round. */
  private groupSpilled(g: FGroup): void {
    if (g.removed) return
    for (const n of this.dissolve(g)) {
      n.dirty = true
      this.lateSeeds.push(n)
    }
  }

  private evalGroup(g: FGroup, ordered = false, maxRows = Infinity): void {
    if (g.computing || g.removed || !g.dirty) return
    // Members are not the formula being computed (when a reader evaluates the group on demand):
    // their reads must not count as that formula's reads (spill-onto-read detection), as for an
    // FNode, whose compute saves and restores the tracking.
    const prevT = this.tracked
    const prevR = this.trackedReads
    this.tracked = null
    this.trackedReads = null
    try {
      this.evalGroupInner(g, ordered, maxRows)
    } finally {
      this.tracked = prevT
      this.trackedReads = prevR
    }
  }

  private evalGroupInner(g: FGroup, ordered: boolean, maxRows: number): void {
    if (ordered && (this.evalGroupVector(g, maxRows) || this.evalGroupMemo(g, maxRows))) return
    const ss = g.ss as SheetState
    const sheet = ss.sheet
    const cells = sheet.cells
    const col = g.col
    const lo = g.lo
    const hiDirty = g.hi
    const hiAll = g.selfDown ? g.row2 : g.hi
    const hi = Math.min(hiAll, lo + maxRows - 1)
    g.lo = 1
    g.hi = 0
    // the rest of a chunked evaluation stays dirty
    if (hi < hiAll) g.mark(hi + 1, Math.max(hiDirty, hi + 1))
    g.computing = true
    let cmin = -1
    let cmax = -1
    try {
      for (let r = lo; r <= hi; r++) {
        this.evaluations++
        const val = this.memberValue(g, r)
        const cell = cells.peekRaw(r, col)
        if (!cell || cell.formula === undefined) continue
        if (!sameValue(cell.value, val)) {
          const k = r * MAX_COLS + col
          if (this.vc) this.noteValue(ss, k)
          cells.noteWrite(k)
          if (cmin < 0) cmin = r
          cmax = r
        }
        cell.value = val
      }
    } catch (e) {
      if (e !== GROUP_SPILLS) throw e
      g.computing = false
      this.groupSpilled(g)
      return
    } finally {
      g.computing = false
    }
    if (cmin >= 0) {
      if (this.rangeCache.size) this.invalidate(ss.id, cmin, col, cmax, col)
      this.pushRect(ss, cmin, col, cmax, col)
    }
  }

  /**
   * WorkbookEngine: before a sort permutes rows [top, top + n) x [c1, c2], the translation of moved
   * formulas: a group member landing inside its group's rows gets the member text rendered from the
   * template (no tokenizing), so the group survives the sort; anything else is translated as usual.
   */
  sortTranslator(sheetId: string, top: number, c1: number, c2: number, perm: Int32Array): ((formula: string, fromRow: number, toRow: number, col: number) => string) | null {
    const ss = this.states.get(sheetId)
    if (!ss || !ss.groupsByCol.size || this.building) return null
    const bottom = top + perm.length - 1
    const byCol = new Map<number, FGroup[]>()
    for (const list of ss.groupsByCol.values()) {
      for (const g of list) {
        const col = g.col
        if (col < c1 || col > c2 || g.row2 < top || g.row1 > bottom) continue
        let l = byCol.get(col)
        if (!l) byCol.set(col, (l = []))
        l.push(g)
      }
    }
    if (!byCol.size) return null
    const translate = FormulaEngine.prototype.translateFormula
    return (f, from, to, col) => {
      const l = byCol.get(col)
      if (l) {
        for (const g of l) {
          if (from < g.row1 || from > g.row2 || to < g.row1 || to > g.row2) continue
          const t = this.memberRenderer(g)?.(to)
          if (t != null) return t
        }
      }
      return translate.call(this, f, { row: from, col }, { row: to, col })
    }
  }

  /** Groups marked dirty since the last recalculation round started (all join it). */
  private dirtyGroups = new Set<FGroup>()

  /** Cells [r1..r2] x [c1..c2] changed value: mark the group members reading them dirty. */
  private pushRect(ss: SheetState, r1: number, c1: number, r2: number, c2: number): void {
    if (!this.groupSet.size) return
    ss.ranges.queryRect(r1, c1, r2, c2, (rg) => {
      for (const d of rg.deps as Set<unknown>) {
        if (!(d instanceof FGroup) || d.removed) continue
        this.dirtyGroups.add(d)
        const rows = (d.ss as SheetState).sheet.rows
        for (const ref of d.refs) {
          if ((ref.rg as unknown) !== rg) continue
          if (ref.rel1 && ref.rel2) d.mark(r1 - ref.d2, r2 - ref.d1)
          else if (ref.rel1) {
            if (rows.pos(ref.d2) >= r1) d.mark(d.row1, r2 - ref.d1)
          } else if (ref.rel2) {
            if (rows.pos(ref.d1) <= r2) d.mark(r1 - ref.d2, d.row2)
          } else d.markAll()
        }
      }
    })
  }

  /**
   * Whether a chained group's members read any cell of the rectangle through their references to
   * the group's own column (relative rows: member r reads rows r + d1 .. r + d2).
   */
  private chainReadsRect(g: FGroup, r1: number, c1: number, r2: number, c2: number): boolean {
    const cols = (g.ss as SheetState).sheet.cols
    const col = g.col
    const g1 = g.row1
    const g2 = g.row2
    for (const ref of g.refs) {
      if (ref.target || !ref.rel1 || !ref.rel2) continue
      const a = cols.pos(ref.c1)
      const b = cols.pos(ref.c2)
      if (a > col || b < col || b < c1 || a > c2) continue
      if (g1 + ref.d1 <= r2 && g2 + ref.d2 >= r1) return true
    }
    return false
  }

  /**
   * For a cut/paste of the rectangle on sheet `ts` (or of a destination it overwrites): the member
   * rows [lo, hi] (logical, inside the group) that may have a reference wholly INSIDE it, the only
   * references whose text a move rewrites (adjustFormulaText: a reference inside the moved block
   * moves with it; a cell inside the destination becomes #REF!; a range only partly inside keeps
   * its text). Relative rows: member r reads rows r + d1 .. r + d2; a mixed reference spans from
   * its fixed row to r + d. Joined over the references into one interval (a superset); a reference
   * whose line left the sheet counts for every member. Null: none.
   */
  private membersReferencingInside(g: FGroup, ts: SheetState, r1: number, c1: number, r2: number, c2: number): [number, number] | null {
    const host = g.ss as SheetState
    const g1 = g.row1
    const g2 = g.row2
    const rows = ts.sheet.rows
    const cols = ts.sheet.cols
    let lo = g2 + 1
    let hi = g1 - 1
    for (const ref of g.refs) {
      if ((ref.target ?? host) !== ts) continue
      let x = g1
      let y = g2
      const a = cols.pos(ref.c1)
      const b = cols.pos(ref.c2)
      if (a >= 0 && b >= 0 && (Math.min(a, b) < c1 || Math.max(a, b) > c2)) continue
      if (a >= 0 && b >= 0) {
        if (ref.rel1 && ref.rel2) {
          // r + min(d) >= r1 and r + max(d) <= r2
          x = r1 - Math.min(ref.d1, ref.d2)
          y = r2 - Math.max(ref.d1, ref.d2)
        } else if (!ref.rel1 && !ref.rel2) {
          const p = rows.pos(ref.d1)
          const q = rows.pos(ref.d2)
          if (p >= 0 && q >= 0 && (Math.min(p, q) < r1 || Math.max(p, q) > r2)) continue
        } else {
          // inside iff the fixed row and the member's row r + d both are
          const f = rows.pos(ref.rel1 ? ref.d2 : ref.d1)
          const d = ref.rel1 ? ref.d1 : ref.d2
          if (f >= 0 && (f < r1 || f > r2)) continue
          if (f >= 0) {
            x = r1 - d
            y = r2 - d
          }
        }
      }
      if (x < g1) x = g1
      if (y > g2) y = g2
      if (x > y) continue
      if (x < lo) lo = x
      if (y > hi) hi = y
    }
    return lo <= hi ? [lo, hi] : null
  }

  /** The group holding the formula cell at (row, col), if any. */
  private groupAt(ss: SheetState, row: number, col: number): FGroup | undefined {
    const list = ss.groupsByCol.get(ss.sheet.cols.id(col))
    if (!list) return undefined
    for (const g of list) if (row >= g.row1 && row <= g.row2) return g
    return undefined
  }

  /**
   * Take members [a, b] (logical rows) out of a group, keeping the rest as up to two groups.
   * `make` turns the removed members into FNodes (from their current text) when set.
   */
  private splitGroup(g: FGroup, a: number, b: number, make: boolean): FNode[] {
    this.groupSplits++
    const ss = g.ss as SheetState
    const rows = ss.sheet.rows
    const r1 = g.row1
    const r2 = g.row2
    a = Math.max(a, r1)
    b = Math.min(b, r2)
    const made: FNode[] = []
    if (a > b) return made
    const dirtyLo = g.lo
    const dirtyHi = g.hi
    const texts: [number, Cell][] = []
    if (make) {
      const col = g.col
      // Only cells that still hold the member's text become nodes. A cell written since the engine
      // last saw it (a cut / paste asks formulaCellsReferencing mid-transaction, after the move
      // wrote the cells) is in the change set: cellChanged creates and calculates its node. A node
      // made here from that foreign text would look unchanged there and never be calculated.
      const render = this.memberRenderer(g)
      for (let r = a; r <= b; r++) {
        const cell = ss.sheet.cells.get(r * MAX_COLS + col)
        if (!cell || cell.formula === undefined || cell.arrayRange) continue
        if (cell.formula === (render?.(r) ?? this.renderMember(g, r))) texts.push([r, cell])
      }
    }
    this.unlinkGroup(g)
    g.removed = true
    const keep = (x: number, y: number): void => {
      if (x > y) return
      const h = new FGroup(ss, g.cid, rows.id(x), rows.id(y), g.template, g.kernel, g.refs.map((r) => ({ ...r, rg: null })), g.pieces)
      h.selfDown = g.selfDown
      if (dirtyLo <= dirtyHi) h.mark(Math.max(x, dirtyLo), Math.min(y, dirtyHi))
      this.linkGroup(h)
      if (h.dirty) this.dirtyGroups.add(h)
    }
    keep(r1, a - 1)
    keep(b + 1, r2)
    for (const [r, cell] of texts) {
      const n = this.createNode(ss, r, g.col, cell)
      made.push(n)
    }
    return made
  }

  /** Turn every member of a group into an FNode. */
  private dissolve(g: FGroup): FNode[] {
    return this.splitGroup(g, g.row1, g.row2, true)
  }

  /** Dissolve every group on a sheet (operations groups do not describe). */
  private dissolveSheet(ss: SheetState, seeds?: Set<FNode>): void {
    for (const list of [...ss.groupsByCol.values()]) for (const g of [...list]) for (const n of this.dissolve(g)) seeds?.add(n)
  }

  /**
   * Before a band step is applied to the graph: members of groups the step makes irregular (their
   * line or a target left, or the band falls between a member and its target, or a run is cut by
   * inserted lines) become FNodes AS THEY WERE BEFORE THE STEP, so the ordinary step logic
   * (parking, #REF! rewrites with undo records) handles them; the rest stay grouped.
   */
  private groupsBeforeStep(ss: SheetState, step: BandStep): void {
    if (!ss.groupsByCol.size) return
    const sheet = ss.sheet
    const rowsAxis = step.rows
    const at = step.at
    const k = step.count
    const n = rowsAxis ? MAX_ROWS : MAX_COLS
    const order = rowsAxis ? sheet.rows : sheet.cols
    const gone = new Set<number>()
    const goneList = step.insert ? step.end : step.ids
    for (let i = 0; i < goneList.length; i++) gone.add(goneList[i])
    /** Line id at a position BEFORE the step. */
    const idBefore = (p: number): number => {
      if (p < 0 || p >= n) return -1
      if (p < at) return order.id(p)
      if (step.insert) return p + k < n ? order.id(p + k) : step.end[p + k - n]
      if (p < at + k) return step.ids[p - at]
      return order.id(p - k)
    }
    const prePos = (id: number) => posBefore(step, id, order.pos(id))
    const rp = rowsAxis ? prePos : undefined
    const cp = rowsAxis ? undefined : prePos
    for (const list of [...ss.groupsByCol.values()]) {
      for (const g of [...list]) {
        // positions before the step: members, then which become irregular
        const topPre = rowsAxis ? prePos(g.top) : sheet.rows.pos(g.top)
        const botPre = rowsAxis ? prePos(g.bot) : sheet.rows.pos(g.bot)
        const colPre = rowsAxis ? sheet.cols.pos(g.cid) : prePos(g.cid)
        if (topPre < 0 || botPre < 0 || colPre < 0) continue // (cannot happen: removed lines keep pre positions)
        const bad: [number, number][] = []
        let whole = false
        if (!rowsAxis) {
          // columns: the group's column or a referenced column left -> all; else nothing moves
          if (gone.has(g.cid)) whole = true
          for (const ref of g.refs) if (!ref.target && (gone.has(ref.c1) || gone.has(ref.c2))) whole = true
        } else {
          for (const ref of g.refs) {
            if (!ref.target && ((!ref.rel1 && gone.has(ref.d1)) || (!ref.rel2 && gone.has(ref.d2)))) whole = true
          }
          if (!whole) {
            const lo = topPre
            const hi = botPre
            const add = (x: number, y: number) => {
              x = Math.max(x, lo)
              y = Math.min(y, hi)
              if (x <= y) bad.push([x, y])
            }
            // members on removed lines
            if (!step.insert) add(at, at + k - 1)
            // members whose relative target is removed or on the other side of the cut
            const cut = step.insert ? at : at + k
            for (const ref of g.refs) {
              for (const d of [ref.rel1 ? ref.d1 : 0, ref.rel2 ? ref.d2 : 0]) {
                if (d < 0) add(cut, cut - d - 1)
                else if (d > 0) add(at - d, at - 1)
              }
            }
            // a run cut by inserted lines splits (handled after: members stay, the group splits)
          }
        }
        if (whole) {
          bad.length = 0
          bad.push([topPre, botPre])
        }
        if (!bad.length && !(step.insert && rowsAxis && topPre < at && botPre >= at)) continue
        // materialize the irregular members with their pre-step text and ids
        // (bad intervals clipped to the group, sorted and merged)
        const merged: [number, number][] = []
        for (const [x, y] of bad.map(([x, y]): [number, number] => [Math.max(x, topPre), Math.min(y, botPre)]).filter(([x, y]) => x <= y).sort((p, q) => p[0] - q[0])) {
          const last = merged[merged.length - 1]
          if (last && x <= last[1] + 1) last[1] = Math.max(last[1], y)
          else merged.push([x, y])
        }
        const made: [number, string, number[]][] = []
        for (const [x, y] of merged) {
          for (let m = x; m <= y; m++) {
            const text = this.renderMember(g, m, rp, cp)
            made.push([m, text, this.memberPos(g, m, rp, cp)])
          }
        }
        // the remaining members, in post-step rows, as contiguous runs
        const post = (m: number) => (!rowsAxis ? m : m < at ? m : step.insert ? m + k : m - k)
        this.unlinkGroup(g)
        g.removed = true
        let runA = -1
        let runB = -1
        const flushRun = () => {
          if (runA < 0) return
          const h = new FGroup(ss, g.cid, sheet.rows.id(runA), sheet.rows.id(runB), g.template, g.kernel, g.refs.map((r) => ({ ...r, rg: null })), g.pieces)
          h.selfDown = g.selfDown
          this.linkGroup(h)
          if (g.dirty) h.markAll()
          runA = runB = -1
        }
        // the good members are the gaps between the merged bad intervals; post() is monotonic and
        // shifts every member at or after `at` by the same amount, so a gap maps to at most two
        // contiguous post-step pieces (split at `at`). A piece continues the current run when it
        // starts right after it (no bad member between them).
        const piece = (x: number, y: number) => {
          const a = post(x)
          const b = post(y)
          if (runA >= 0 && a === runB + 1) runB = b
          else {
            flushRun()
            runA = a
            runB = b
          }
        }
        let from = topPre
        for (let i = 0; i <= merged.length; i++) {
          const to = i < merged.length ? merged[i][0] - 1 : botPre
          if (from <= to) {
            if (rowsAxis && from < at && to >= at) {
              piece(from, at - 1)
              piece(at, to)
            } else piece(from, to)
          }
          if (i < merged.length) {
            flushRun()
            from = merged[i][1] + 1
          }
        }
        flushRun()
        this.groupSplits++
        for (const [m, text, pos] of made) this.nodeBefore(ss, step, m, colPre, text, pos, idBefore)
      }
    }
  }

  /**
   * Dissolve a group (no nodes) ahead of a band step it cannot follow; its members' stored text is
   * carried across the step by the step log (the forward rewrite is recorded for an exact undo), and
   * a full rebuild re-reads them.
   */
  private dissolveForStep(g: FGroup, step: BandStep): void {
    const host = g.ss as SheetState
    const X = this.states.get(step.sheetId)
    if (X && step.dir === 1) {
      const order = step.rows ? X.sheet.rows : X.sheet.cols
      const prePos = (id: number) => posBefore(step, id, order.pos(id))
      const rp = step.rows ? prePos : undefined
      const cp = step.rows ? undefined : prePos
      const onHost = X === host
      const hostRows = onHost && step.rows
      const hostCols = onHost && !step.rows
      const top = hostRows ? prePos(g.top) : g.row1
      const bot = hostRows ? prePos(g.bot) : g.row2
      const cid = g.cid
      if (!(hostCols && prePos(cid) < 0)) {
        for (let m = top; m <= bot && top >= 0; m++) {
          // the member's host cell before the step (its line may have left: it keeps its text)
          const rid = hostRows ? this.idBeforeStep(step, X, m) : host.sheet.rows.id(m)
          if (rid < 0) continue
          const pre = this.renderMember(g, m, rp, cp, step.sheetId)
          const pk = physKey(rid, cid)
          const post = stepText(step, pre, host.id, pk, this.workbook)
          if (post !== pre) step.records!.set(host.id + ':' + pk, [pre, post])
        }
      }
    }
    this.unlinkGroup(g)
    g.removed = true
    this.stepFallback = true
  }

  /** Line id at logical position p of the step's axis BEFORE the step. */
  private idBeforeStep(step: BandStep, X: SheetState, p: number): number {
    const order = step.rows ? X.sheet.rows : X.sheet.cols
    const n = step.rows ? MAX_ROWS : MAX_COLS
    const at = step.at
    const k = step.count
    if (p < 0 || p >= n) return -1
    if (p < at) return order.id(p)
    if (step.insert) return p + k < n ? order.id(p + k) : step.end[p + k - n]
    if (p < at + k) return step.ids[p - at]
    return order.id(p - k)
  }

  /**
   * An FNode for a group member as it was before `step`: its pre-step text, stamped at the token
   * before the step, references on the lines they named then (the step logic takes it from there).
   */
  private nodeBefore(ss: SheetState, step: BandStep, m: number, colPre: number, text: string, pos: number[], idBefore: (p: number) => number): void {
    const sheet = ss.sheet
    const rowsAxis = step.rows
    const rid = rowsAxis ? idBefore(m) : sheet.rows.id(m)
    const cid = rowsAxis ? sheet.cols.id(colPre) : idBefore(colPre)
    if (rid < 0 || cid < 0) return
    const shape = scanShape(text, true)
    const t = shape && shapeTemplate(text, shape)
    if (!shape || !t) return
    const n = new FNode(ss, rid, cid, text)
    n.srcTok = step.tok - 1
    n.astTok = -1
    // references to other sheets: a text-only node (its text follows through the step log)
    const cross = shape.refs.some((r) => r.sheet !== undefined)
    n.template = cross ? null : t
    n.kernel = cross ? null : kernelOf(t)
    const ids: number[] = new Array(shape.refs.length * 4)
    const tss: SheetState[] = new Array(shape.refs.length)
    const rowId = (p: number) => (rowsAxis ? idBefore(p) : sheet.rows.id(p))
    const colId = (p: number) => (rowsAxis ? sheet.cols.id(p) : idBefore(p))
    for (let i = 0; i < shape.refs.length; i++) {
      const r = shape.refs[i]
      const ts = r.sheet !== undefined ? this.states.get(this.sheetIdByName(r.sheet) ?? '') : ss
      if (!ts) return
      tss[i] = ts
      const tr = (p: number) => (ts === ss ? rowId(p) : ts.sheet.rows.id(p))
      const tc = (p: number) => (ts === ss ? colId(p) : ts.sheet.cols.id(p))
      ids[4 * i] = tr(r.r1)
      ids[4 * i + 1] = tc(r.c1)
      ids[4 * i + 2] = tr(r.r2)
      ids[4 * i + 3] = tc(r.c2)
    }
    n.ids = cross ? null : ids
    void pos
    // precedents on those ids
    const plan = depPlan(t)
    if (plan) {
      for (const i of plan.refs) {
        const id1 = ids[4 * i]
        const id2 = ids[4 * i + 2]
        const c1 = ids[4 * i + 1]
        const c2 = ids[4 * i + 3]
        if (id1 < 0 || id2 < 0 || c1 < 0 || c2 < 0) continue
        const ts = tss[i]
        if (id1 === id2 && c1 === c2) {
          const pk = physKey(id1, c1)
          this.linkCell(ts, pk, n)
          ;(n.cellDeps ??= []).push(ts, pk)
        } else (n.groups ??= []).push(ts, ts.ranges.add(false, false, id1, c1, id2, c2, n))
      }
      n.volatile = plan.volatile
      n.errRef = plan.errRef
    }
    ss.nodes.set(n.pk, n)
    this.flag(n)
    n.dirty = false
    this.stepSeeds.add(n)
  }

  /** Drop and re-collect a node's precedents (names / tables changed). Returns the node to seed. */
  private recollect(n: FNode, rects: Rect[]): FNode {
    if (n.removed || n.parked || n.key < 0) return n
    const cell = n.ss.sheet.cells.get(n.key)
    if (!cell || cell.formula === undefined) return n
    const ss = n.ss
    const row = n.row
    const col = n.col
    // Its spill goes with it and may not come back: whoever reads those cells is calculated again.
    const box = n.spill ?? n.cycSpill
    if (box) rects.push({ ss, r1: row, c1: col, r2: box.r2, c2: box.c2 })
    this.removeNode(n)
    return this.createNode(ss, row, col, cell)
  }


  /** Rebuild sheet states, names, tables and the dependency graph from the workbook (no recalc). */
  private buildGraph(trust = false): { nodes: FNode[]; spillAnchors: (SheetState | number)[]; missing: FNode[] } {
    const steps = this.buildGraphSteps(trust)
    for (;;) {
      const r = steps.next()
      if (r.done) return r.value
    }
  }

  /**
   * buildGraph as resumable steps: yields every few thousand cells / formulas with its progress
   * (rebuildAsync runs it in slices). Returns the nodes and the recorded spill anchors.
   */
  private *buildGraphSteps(trust = false): Generator<BuildProgress, { nodes: FNode[]; spillAnchors: (SheetState | number)[]; missing: FNode[] }> {
    const wb = this.workbook
    this.lastRead = undefined
    this.prevRead = undefined
    this.reread = []
    this.syncTok()
    // The old nodes keep rendering formula text until every cell has been read (see formulaText).
    const old = this.textStates ?? this.states
    this.states = new Map()
    this.textStates = old
    this.priorOwner.clear()
    this.rangeCache.clear()
    this.spillers.clear()
    this.positionalNodes.clear()
    this.threeDNodes.clear()
    this.errRefNodes.clear()
    this.tableUsers.clear()
    this.nameUsers.clear()
    this.arrayNodes.clear()
    this.stepSeeds.clear()
    this.stepStarts = []
    this.stepFallback = false
    // (what a step queued before it fell back to this rebuild: those nodes are gone)
    this.lateSeeds = []
    this.lateRects = []
    this.volatile.clear()
    this.onlineNodes.clear()
    this.textRefNodes.clear()
    this.blocked.clear()
    this.circular.clear()
    this.circSpills.clear()
    this.cycSpills.clear()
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
    /** Trusted load: spilled cells to hand to their anchors ([sheet, key, anchor key, ...]). */
    const adopt: (SheetState | number)[] = []
    let total = 0
    for (const sheet of wb.sheets) total += sheet.cells.size
    let scanned = 0
    for (const sheet of wb.sheets) {
      const ss = new SheetState(sheet)
      this.states.set(sheet.id, ss)
      this.sheetByName.set(sheet.name.toLowerCase(), sheet.id)
      this.sheetSig.set(sheet.id, this.signature(sheet))
      let stale: number[] | null = null
      for (const [k, cell] of sheet.cells) {
        if ((++scanned & 255) === 0) yield { phase: 'scan', done: scanned, total }
        if (cell.formula !== undefined) {
          fSheets.push(ss)
          fKeys.push(k)
          fCells.push(cell)
        } else if (cell.spillParent !== undefined) {
          anchorKeys.push(ss, key(cell.spillParent.row, cell.spillParent.col))
          if (trust) adopt.push(ss, k, key(cell.spillParent.row, cell.spillParent.col))
          else {
            // who owned the cell before the rebuild: that spill keeps it in a conflict (rule 4)
            const kr = Math.floor(k / MAX_COLS)
            let po = this.priorOwner.get(ss.id)
            if (!po) this.priorOwner.set(ss.id, (po = new Map()))
            po.set(ss.pk(kr, k - kr * MAX_COLS), ss.pk(cell.spillParent.row, cell.spillParent.col))
            if (this.vc) this.noteValue(ss, k)
            if (cell.styleId) {
              cell.value = null
              delete cell.spillParent
              sheet.cells.noteWrite(k)
            } else (stale ??= []).push(k)
          }
        }
      }
      if (stale) for (const k of stale) sheet.cells.delete(k)
      for (const k of sheet.cells.keys()) {
        if ((++scanned & 255) === 0) yield { phase: 'scan', done: Math.min(scanned, total), total }
        const r = Math.floor(k / MAX_COLS)
        ss.added(r, k - r * MAX_COLS)
      }
    }
    // every formula cell has been read (its text is current): the new nodes take over
    this.textStates = null
    // the old graph's groups are gone: a dirty one left queued would start the next round and
    // reach (and recalculate) old FNodes through its old SheetState
    for (const g of this.groupSet) g.removed = true
    this.groupSet.clear()
    this.dirtyGroups.clear()
    this.buildLinks()
    this.buildNames()
    this.buildTables()
    // Hinted groups (importer: shared formulas): their members get no FNode of their own.
    const hinted = this.takeHints()
    // Deterministic node order (sheet, row, col) whatever order the cell store iterates in.
    const order = canonicalOrder(fSheets, fKeys)
    // Filled-down runs become groups before any node exists (no per-cell parse, node or deps).
    this.plannedGroups = []
    const grouped = yield* this.planGroups(fSheets, fKeys, fCells, order)
    const all: FNode[] = []
    const missing: FNode[] = []
    /** CSE array members (no node): [sheet, key, ...]. */
    const members: (SheetState | number)[] = []
    for (let j = 0; j < fKeys.length; j++) {
      if ((j & 255) === 255) yield { phase: 'graph', done: j, total: fKeys.length }
      const i = order ? order[j] : j
      const k = fKeys[i]
      const cell = fCells[i]
      const r = Math.floor(k / MAX_COLS)
      const c = k - r * MAX_COLS
      if (cell.arrayRange) fSheets[i].hasCse = true
      if (isArrayMember(cell, r, c)) {
        members.push(fSheets[i], k)
        continue
      }
      if (hinted && hinted.get(fSheets[i])?.has(k)) continue // a member of a hinted group
      if (grouped.size && grouped.has(i)) continue // a member of a planned group
      const n = this.createNode(fSheets[i], r, c, cell)
      all.push(n)
      if (trust) {
        // trusted load: what the file lacks (or cannot carry) is recalculated
        const v = cell.value
        if (v === null || v === undefined || (isErr(v) && v.code === '#SPILL!')) missing.push(n)
      }
    }
    if (members.length) this.syncArrayMembers(members)
    if (adopt.length) this.adoptSpills(adopt)
    for (const g of this.plannedGroups) this.linkGroup(g)
    this.plannedGroups = []
    if (hinted) {
      for (const g of this.hintedGroups) this.linkGroup(g)
      // the scan stamped the members' placeholder text as current: every formula text is re-read
      // (rendered) on its next read
      this.textEpoch++
      this.tok = this.knownTok = this.token()
    }
    this.hintedGroups = []
    // [sheet, anchor key, ...] as recorded on the spill cells (stale after a band shift)
    return { nodes: all, spillAnchors: anchorKeys, missing }
  }

  /**
   * rebuild() in slices of at most `budgetMs` (default 8 ms) so the UI stays responsive while a
   * large workbook's graph is built; `onProgress` reports each slice. Until it resolves, cells show
   * their stored values and edits are queued (applied, then recalculated, when the build is done).
   * A later rebuild() / rebuildAsync() cancels it. Also available as `whenReady`.
   */
  rebuildAsync(opts: { trustCachedValues?: boolean; budgetMs?: number; onProgress?: (p: BuildProgress) => void } = {}): Promise<void> {
    const hint = this.consumeLoadHints()
    const trust = !!(opts.trustCachedValues ?? hint?.trustCachedValues)
    opts = { ...opts, onProgress: opts.onProgress ?? hint?.onProgress }
    // edits queued by a superseded or cancelled build: replayed after this one
    const job: BuildJob = { cancelled: false, queued: this.takeQueued(), trust }
    this.building = job
    const budget = opts.budgetMs ?? 8
    const self = this
    const steps = (function* (): Generator<BuildProgress, void> {
      const g = yield* self.buildGraphSteps(trust)
      yield* self.finishRebuildSteps(g.nodes, trust, g.missing)
    })()
    this.whenReady = new Promise<void>((resolve, reject) => {
      const slice = () => {
        if (job.cancelled) return resolve()
        this.workbook.beforeMutation()
        const t0 = performance.now()
        try {
          let r = steps.next()
          let last: BuildProgress | null = null
          while (!r.done) {
            last = r.value
            if (performance.now() - t0 >= budget) break
            r = steps.next()
          }
          if (!r.done) {
            if (last) opts.onProgress?.(last)
            schedule(slice)
            return
          }
          this.building = null
          try {
            this.replay(job.queued, trust)
          } finally {
            this.flushValues()
          }
          opts.onProgress?.({ phase: 'done', done: 1, total: 1 })
          resolve()
        } catch (e) {
          if (this.building === job) this.building = null
          reject(e)
        }
      }
      schedule(slice)
    })
    return this.whenReady
  }

  /**
   * Stop a cooperative rebuild in progress (no-op otherwise): `whenReady` resolves without the
   * graph being finished. For a workbook being discarded (an open that was cancelled).
   */
  cancelBuild(): void {
    if (this.building) {
      this.building.cancelled = true
      this.cancelledJob = this.building
      this.building = null
    }
  }

  /** After cancelBuild: build the graph synchronously and apply the edits queued meanwhile. */
  private revive(): void {
    const job = this.cancelledJob
    if (!job) return
    this.cancelledJob = null
    const g = this.buildGraph(job.trust)
    this.finishRebuild(g.nodes, job.trust, g.missing)
    if (job.trust) this.replay(job.queued, job.trust, true)
  }

  /** Changes that arrived during an asynchronous rebuild, applied once it finished. */
  private replay(queued: ChangeSet[], trust: boolean, rebuilt = false): void {
    if (!queued.length) return
    if (!rebuilt && queued.some((cs) => cs.structural.length || cs.sheetList || cs.names || cs.sheetProps.size)) {
      // the structure moved under the build: rebuild again (synchronously), then redo the edits
      const g = this.buildGraph(trust)
      this.finishRebuild(g.nodes, trust, g.missing)
    }
    const seeds = new Set<FNode>()
    const rects: Rect[] = []
    for (const cs of queued) {
      for (const [sheetId, keys] of cs.cells) {
        const ss = this.states.get(sheetId)
        if (!ss) continue
        for (const k of keys) {
          this.cellChanged(ss, k, seeds, rects)
          // a formula edited before its node was built already has its new text: recalculate it
          const r = Math.floor(k / MAX_COLS)
          const n = ss.nodeAt(r, k - r * MAX_COLS)
          if (n) seeds.add(n)
        }
      }
    }
    if (seeds.size || rects.length) this.recalcFrom([...seeds], rects)
  }

  /**
   * CSE array members ([sheet, key, ...]) hold their anchor's formula. Their own stored text was
   * carried across band steps without records (no node), so after a rebuild it is set to the
   * anchor's (formulaText renders members the same way from then on).
   */
  private syncArrayMembers(members: (SheetState | number)[]): void {
    for (let i = 0; i < members.length; i += 2) {
      const ss = members[i] as SheetState
      const k = members[i + 1] as number
      const sheet = ss.sheet
      const cell = sheet.cells.peekRaw(Math.floor(k / MAX_COLS), k % MAX_COLS)
      const ar = cell?.arrayRange
      if (!cell || !ar) continue
      const r1 = Math.min(ar.start.row, ar.end.row)
      const c1 = Math.min(ar.start.col, ar.end.col)
      const an = ss.nodes.get(physKey(sheet.rows.id(r1), sheet.cols.id(c1)))
      if (an === undefined || !sameRange(an.arrayRange, ar)) continue
      const t = sheet.cells.peek(r1 * MAX_COLS + c1)?.formula
      if (t === undefined || cell.formula === t) continue
      this.suppressText++
      try {
        cell.formula = t
        sheet.cells.noteWrite(k)
      } finally {
        this.suppressText--
      }
    }
  }

  /** Trusted load: give cached spilled cells to their anchors (orphans are dropped). */
  private adoptSpills(adopt: (SheetState | number)[]): void {
    for (let i = 0; i < adopt.length; i += 3) {
      const ss = adopt[i] as SheetState
      const k = adopt[i + 1] as number
      const ak = adopt[i + 2] as number
      const ar = Math.floor(ak / MAX_COLS)
      const a = ss.nodeAt(ar, ak - ar * MAX_COLS)
      const r = Math.floor(k / MAX_COLS)
      const c = k - r * MAX_COLS
      if (!a || r < a.row || c < a.col) {
        const x = ss.sheet.cells.get(k)!
        if (this.vc) this.noteValue(ss, k)
        if (x.styleId) {
          x.value = null
          delete x.spillParent
          ss.sheet.cells.noteWrite(k)
        } else {
          ss.sheet.cells.delete(k)
          ss.removed(r, c)
        }
        continue
      }
      ss.spillOwner.set(ss.pk(r, c), a)
      const sp = (a.anchorObj ??= { row: a.row, col: a.col })
      const x = ss.sheet.cells.get(k)
      if (x && x.spillParent !== sp) x.spillParent = sp
      this.spillers.add(a)
      if (a.arrayRange) continue
      if (!a.spill) a.spill = { r2: r, c2: c }
      else {
        if (r > a.spill.r2) a.spill.r2 = r
        if (c > a.spill.c2) a.spill.c2 = c
      }
    }
    // legacy array formulas own their whole range (as writeArray leaves them)
    for (const ss of this.states.values()) {
      for (const n of ss.nodes.values()) {
        const rg = n.arrayRange
        if (!rg) continue
        const r1 = Math.min(rg.start.row, rg.end.row)
        const c1 = Math.min(rg.start.col, rg.end.col)
        if (r1 === n.row && c1 === n.col) {
          n.spill = { r2: Math.max(rg.start.row, rg.end.row), c2: Math.max(rg.start.col, rg.end.col) }
          this.spillers.add(n)
        }
      }
    }
  }

  onChange(cs: ChangeSet): void {
    this.syncTok()
    const bands = cs.structural.filter(isBand)
    const pending = this.building ?? this.cancelledJob
    if (pending) {
      // the build re-reads everything when it replays this; formula text still needs the steps
      if (bands.length) this.takeSteps(cs, bands, false)
      this.knownTok = this.tok
      this.fixUnsure()
      this.applied.clear()
      pending.queued.push(cs)
      if (pending === this.building) return
      // a cancelled build and the workbook is still being edited: make the graph valid again
      try {
        this.revive()
      } finally {
        this.flushValues()
      }
      return
    }
    try {
      this.onChangeInner(cs, bands)
    } finally {
      this.applied.clear()
      this.flushValues()
    }
  }

  private onChangeInner(cs: ChangeSet, bands: BandChange[]): void {
    // order changes without a band (compacted ids) are not text changes
    if (!bands.length) this.knownTok = this.tok
    if (bands.length) {
      this.takeSteps(cs, bands, true)
      this.knownTok = this.tok
      this.fixUnsure()
      if (cs.sheetList || cs.structural.length !== bands.length) {
        this.bandFallbacks++
        this.rebuildInner()
      } else this.finishSteps(cs, bands)
      return
    }
    const seeds = new Set<FNode>()
    const rects: Rect[] = []
    const moves = cs.structural.length > 0 && cs.structural.every((c) => c.kind === 'moveRange')
    if (cs.sheetList || cs.names || (cs.structural.length && !(moves && this.moveCandidates(cs, seeds, rects)))) {
      this.rebuildNow()
      return
    }
    for (const id of cs.sheetProps) {
      const ss = this.states.get(id)
      if (!ss) {
        this.rebuildNow()
        return
      }
      const sig = this.signature(ss.sheet)
      const prev = this.sheetSig.get(id)
      if (sig !== prev) {
        if (prev && prev.split('\u0001')[0] === sig.split('\u0001')[0] && prev.split('\u0001')[1] === sig.split('\u0001')[1]) {
          // only merges changed: re-check spills on this sheet
          this.sheetSig.set(id, sig)
          for (const n of ss.nodes.values()) if (n.spill || n.blockedArea) seeds.add(n)
        } else if (prev && prev.split('\u0001')[0] === sig.split('\u0001')[0]) {
          // tables changed: only formulas that name a table (or a name that may now be one) can change
          this.sheetSig.set(id, sig)
          this.buildTables()
          for (const n of new Set([...this.tableUsers, ...this.nameUsers])) seeds.add(this.recollect(n, rects))
          for (const n of ss.nodes.values()) if (n.spill || n.blockedArea) seeds.add(n)
        } else {
          this.rebuildNow()
          return
        }
      }
    }
    // group members a cut / paste's query took out of their group without a node (see reread)
    if (this.reread.length) {
      const reread = this.reread
      this.reread = []
      for (const { ss, rid, cid } of reread) {
        if (this.states.get(ss.id) !== ss) continue
        const r = ss.sheet.rows.pos(rid)
        const c = ss.sheet.cols.pos(cid)
        if (r >= 0 && c >= 0) this.cellChanged(ss, r * MAX_COLS + c, seeds, rects)
      }
    }
    this.rollingBack = !!cs.rolledBack
    for (const [sheetId, keys] of cs.cells) {
      const ss = this.states.get(sheetId)
      if (!ss) {
        this.rollingBack = false
        this.rebuildNow()
        return
      }
      if (ss.groupsByCol.size && !(keys instanceof BlockKeySet) && keys.size >= 64) this.presplit(ss, keys)
      if (keys instanceof BlockKeySet) {
        this.blockChanged(ss, keys.block, seeds, rects)
        for (const k of keys.extraKeys) this.cellChanged(ss, k, seeds, rects)
      } else for (const k of keys) this.cellChanged(ss, k, seeds, rects)
    }
    this.rollingBack = false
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
    if (this.groupsOn && seeds.size) this.mergeNew(seeds)
  }

  /**
   * Re-merge (formula groups): new formula nodes of this change (a fill, a paste, an undo) that
   * form a run of one group signature of at least groupMin rows, or that join a group of the same
   * signature next to them, become (part of) one group. Every node is calculated at this point and
   * a group member renders the same text, so nothing observable changes.
   */
  private mergeNew(seeds: Set<FNode>): void {
    const byCol = new Map<SheetState, Map<number, number[]>>()
    for (const n of seeds) {
      if (n.removed || n.parked || n.template === null || n.dirty) continue
      const row = n.row
      if (row < 0) continue
      let m = byCol.get(n.ss)
      if (!m) byCol.set(n.ss, (m = new Map()))
      let l = m.get(n.cid)
      if (!l) m.set(n.cid, (l = []))
      l.push(row)
    }
    const min = engineFlags.groupMin
    for (const [ss, m] of byCol) {
      for (const [cid, rows] of m) {
        const col = ss.sheet.cols.pos(cid)
        if (col < 0) continue
        const list = ss.groupsByCol.get(cid)
        if (rows.length < min && !list?.length) continue
        rows.sort((a, b) => a - b)
        let a = rows[0]
        for (let i = 1; i <= rows.length; i++) {
          if (i < rows.length && rows[i] === rows[i - 1] + 1) continue
          const b = rows[i - 1]
          if (b - a + 1 >= min || list?.some((g) => g.row2 === a - 1 || g.row1 === b + 1)) this.mergeAround(ss, col, a, b)
          if (i < rows.length) a = rows[i]
        }
      }
    }
  }

  /**
   * Many edited cells inside groups (an undo of a fill, a clear): take each contiguous run of
   * members whose text changed out of its group once, instead of one split per cell (cellChanged
   * then sees ordinary cells). Members whose text is unchanged stay (as in cellChanged).
   */
  private presplit(ss: SheetState, keys: Iterable<number>): void {
    const byCol = new Map<number, number[]>()
    for (const k of keys) {
      const r = Math.floor(k / MAX_COLS)
      const c = k - r * MAX_COLS
      if (!ss.groupsByCol.has(ss.sheet.cols.id(c))) continue
      let l = byCol.get(c)
      if (!l) byCol.set(c, (l = []))
      l.push(r)
    }
    for (const [c, rows] of byCol) {
      if (rows.length < 64) continue
      rows.sort((x, y) => x - y)
      let a = -1
      let b = -2
      let ga: FGroup | undefined
      const flush = () => {
        if (ga && a <= b && !ga.removed) this.splitGroup(ga, a, b, false)
        a = -1
        b = -2
        ga = undefined
      }
      for (const r of rows) {
        const g = this.groupAt(ss, r, c)
        const cell = g ? ss.sheet.cells.peekRaw(r, c) : undefined
        const changed = g !== undefined && !(cell && cell.formula === this.renderMember(g, r) && !cell.arrayRange)
        if (changed && g === ga && r === b + 1) {
          b = r
          continue
        }
        flush()
        if (changed) {
          ga = g
          a = b = r
        }
      }
      flush()
    }
  }

  /** Signature of the formula at a row: a mergeable node or a clean group member (null: neither). */
  private mergeSig(ss: SheetState, row: number, col: number): { sig: string; g: FGroup | null; n: FNode | null; text: string } | null {
    const g = ss.groupsByCol.size ? this.groupAt(ss, row, col) : undefined
    if (g) {
      if (g.dirty || g.removed) return null
      const text = this.renderMember(g, row)
      const sig = this.textSignature(text, row, col, ss)
      return sig === null ? null : { sig, g, n: null, text }
    }
    const n = ss.nodeAt(row, col)
    if (!n || !this.mergeableNode(n)) return null
    // (a node created at the current token holds the cell's text)
    let text = n.srcTok === this.tok ? n.srcText : undefined
    if (text === undefined) {
      const cell = ss.sheet.cells.peek(row * MAX_COLS + col)
      if (!cell || cell.formula === undefined || cell.arrayRange) return null
      text = cell.formula
    }
    const sig = this.textSignature(text, row, col, ss)
    return sig === null ? null : { sig, g: null, n, text }
  }

  private mergeableNode(n: FNode): boolean {
    return !(n.dirty || n.removed || n.parked || n.spill || n.blockedArea || n.circular || n.circSpill || n.cycSpill || n.arrayRange || n.template === null)
  }

  /** Merge the runs of one signature through rows [a, b] (extended over neighbours) into groups. */
  private mergeAround(ss: SheetState, col: number, a: number, b: number): void {
    const min = engineFlags.groupMin
    const memo = new Map<number, ReturnType<FormulaEngine['mergeSig']>>()
    let atRun: (row: number) => ReturnType<FormulaEngine['mergeSig']>
    const at = (row: number) => {
      if (row < 0 || row >= MAX_ROWS) return null
      let m = memo.get(row)
      if (m === undefined) memo.set(row, (m = this.mergeSig(ss, row, col)))
      return m
    }
    let r = a
    while (r <= b) {
      const first = at(r)
      if (!first) {
        r++
        continue
      }
      const sig = first.sig
      // nodes after the first: a member of the would-be group exactly when its text is the
      // member text rendered from the group (cellChanged's rule), much cheaper than a signature
      const probe = this.groupFromText(ss, col, r, r, first.text)
      const render = probe ? this.memberRenderer(probe) : null
      if (render) {
        const plain = at
        const fast = (row: number) => {
          if (row < 0 || row >= MAX_ROWS || memo.has(row)) return plain(row)
          if (!(ss.groupsByCol.size && this.groupAt(ss, row, col))) {
            const n = ss.nodeAt(row, col)
            if (n && n.srcTok === this.tok && this.mergeableNode(n) && n.srcText === render(row)) {
              const m = { sig, g: null, n, text: n.srcText }
              memo.set(row, m)
              return m
            }
          }
          return plain(row)
        }
        void fast
        atRun = fast
      } else atRun = at
      const groups: FGroup[] = []
      const nodes: FNode[] = []
      const take = (m: NonNullable<ReturnType<FormulaEngine['mergeSig']>>, row: number): number => {
        if (m.g) {
          if (!groups.includes(m.g)) groups.push(m.g)
          return m.g.row2
        }
        nodes.push(m.n!)
        return row
      }
      let s = first.g ? first.g.row1 : r
      let e = take(first, r)
      // forwards: this segment and every neighbour of the same signature below it
      for (;;) {
        const down = atRun(e + 1)
        if (!down || down.sig !== sig) break
        e = take(down, e + 1)
      }
      // backwards over neighbours above it
      for (;;) {
        const up = atRun(s - 1)
        if (!up || up.sig !== sig) break
        if (up.g) {
          if (!groups.includes(up.g)) groups.push(up.g)
          s = up.g.row1
        } else {
          nodes.push(up.n!)
          s--
        }
      }
      if (e - s + 1 >= min && (nodes.length || groups.length > 1)) this.mergeRun(ss, col, s, e, groups, nodes, at(s)!.text)
      r = Math.max(e + 1, r + 1)
    }
  }

  private mergeRun(ss: SheetState, col: number, s: number, e: number, groups: FGroup[], nodes: FNode[], text: string): void {
    const g = this.groupFromText(ss, col, s, e, text)
    if (!g) return
    for (const h of groups) {
      this.unlinkGroup(h)
      h.removed = true
    }
    for (const n of nodes) this.removeNode(n)
    this.linkGroup(g)
    this.groupMerges++
  }
  /** Runs merged into groups after a change (diagnostics / tests). */
  groupMerges = 0

  recalculate(full = false): void {
    this.workbook.beforeMutation()
    try {
      if (this.cancelledJob) {
        this.revive()
        if (!full) return
      }
      this.calcTables = true
      this.recalculateInner(full)
    } finally {
      this.calcTables = false
      this.flushValues()
    }
  }

  private recalculateInner(full: boolean): void {
    if (full) {
      const all: FNode[] = []
      for (const ss of this.states.values()) for (const n of ss.nodes.values()) all.push(n)
      this.pendingSeeds.clear()
      this.pendingRects = []
      const starts: Vertex[] = all
      for (const g of this.groupSet) {
        g.markAll()
        starts.push(g)
      }
      this.recalcFrom(starts, [])
      return
    }
    const seeds = [...this.pendingSeeds].filter((n) => !n.removed && !n.parked)
    // "automatic except for data tables": they are what is left to calculate
    if (this.workbook.props.calcMode === 'autoNoTable') for (const n of this.arrayNodes) if (isTableFormula(n.srcText)) seeds.push(n)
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
      parseFormula(readLinks([], f, () => false).formula)
      return null
    } catch (e) {
      if (e instanceof FormulaSyntaxError) return `${e.message} (at character ${e.position + 1})`
      return String(e)
    }
  }

  // =========================================================================
  // Extra public API (UI / Claude tools)
  // =========================================================================

  /**
   * Subscribe to computed-value changes. After each recalculation batch (an edit, undo/redo, a
   * rebuild, F9) the callback gets sheetId -> logical cell keys (`cellKey(row, col)`) of every cell
   * whose computed value or spill state changed: formula results, spilled cells written, created
   * or removed (removed cells are no longer in `sheet.cells`). Cells the user edited directly are
   * in the ChangeSet, not here. Returns the unsubscribe function.
   */
  onValuesChanged(cb: (changed: Map<string, Set<number>>) => void): () => void {
    this.vcListeners.add(cb)
    this.vc ??= new Map()
    return () => {
      this.vcListeners.delete(cb)
      if (!this.vcListeners.size) this.vc = null
    }
  }

  private noteValue(ss: SheetState, k: number): void {
    const m = this.vc!
    let set = m.get(ss.id)
    if (!set) m.set(ss.id, (set = new Set()))
    set.add(k)
  }

  /** Deliver the collected batch (called at the end of every public entry point). */
  private flushValues(): void {
    const m = this.vc
    if (!m || !m.size) return
    this.vc = new Map()
    for (const cb of [...this.vcListeners]) {
      try {
        cb(m)
      } catch (e) {
        console.error('values-changed listener failed', e)
      }
    }
  }

  /** Cells currently flagged as part of a circular reference. */
  getCircularReferences(): CellRef[] {
    return [...this.circular].filter((n) => !n.removed).map((n) => ({ sheetId: n.ss.id, row: n.row, col: n.col }))
  }

  /**
   * Formulas on a structural cycle of the current graph, including edges through the cells they
   * currently spill into (a superset of getCircularReferences: also cycles no evaluation has hit).
   * Diagnostic; does not change any value.
   */
  findCycles(): CellRef[] {
    const all: FNode[] = []
    for (const ss of this.states.values()) for (const n of ss.nodes.values()) all.push(n)
    const dirty = all.map((n) => n.dirty)
    this.pass++
    const order = this.tarjan(all)
    all.forEach((n, i) => (n.dirty = dirty[i]))
    const out: CellRef[] = []
    for (const e of order) {
      const members = Array.isArray(e) ? e : e instanceof FNode && e.tSelf === this.pass ? [e] : []
      for (const v of members) if (v instanceof FNode) out.push({ sheetId: v.ss.id, row: v.row, col: v.col })
    }
    return out
  }

  /** Direct precedents of a formula cell (for trace-precedents arrows). */
  getPrecedents(sheetId: string, row: number, col: number): PrecedentRef[] {
    // (cells of other workbooks are nowhere to go to)
    return this.precedentsOf(sheetId, row, col).filter((p) => this.workbook.getSheet(p.sheetId))
  }
  private precedentsOf(sheetId: string, row: number, col: number): PrecedentRef[] {
    const host = this.states.get(sheetId)
    const n = host?.nodeAt(row, col)
    if (!n) {
      const fg = host && this.groupAt(host, row, col)
      return fg ? this.memberPrecedents(fg, row) : []
    }
    const out: PrecedentRef[] = []
    const seen = new Set<string>()
    const cd = n.cellDeps ?? []
    for (let i = 0; i < cd.length; i += 2) {
      const ss = cd[i] as SheetState
      const k = cd[i + 1] as number
      const id = `${ss.id}:${k}`
      if (seen.has(id)) continue
      seen.add(id)
      const r = ss.sheet.rows.pos(physRow(k))
      const c = ss.sheet.cols.pos(physCol(k))
      if (r < 0 || c < 0) continue
      out.push({ sheetId: ss.id, range: { start: { row: r, col: c }, end: { row: r, col: c } } })
    }
    const gs = n.groups ?? []
    for (let i = 0; i < gs.length; i += 2) {
      const ss = gs[i] as SheetState
      const g = gs[i + 1] as RangeGroup<FNode>
      const id = `${ss.id}:${g.key}`
      if (seen.has(id) || g.r1 < 0) continue
      seen.add(id)
      out.push({ sheetId: ss.id, range: { start: { row: g.r1, col: g.c1 }, end: { row: g.r2, col: g.c2 } } })
    }
    return out
  }

  /** Precedents of one member of a formula group (it has no node of its own). */
  private memberPrecedents(g: FGroup, row: number): PrecedentRef[] {
    const host = g.ss as SheetState
    const out: PrecedentRef[] = []
    const seen = new Set<string>()
    for (const ref of g.refs) {
      const ts = (ref.target ?? host) as SheetState
      const r1 = ref.rel1 ? row + ref.d1 : ts.sheet.rows.pos(ref.d1)
      const r2 = ref.rel2 ? row + ref.d2 : ts.sheet.rows.pos(ref.d2)
      const c1 = ts.sheet.cols.pos(ref.c1)
      const c2 = ts.sheet.cols.pos(ref.c2)
      if (Math.min(r1, r2, c1, c2) < 0 || Math.max(r1, r2) >= MAX_ROWS) continue
      const range = { start: { row: Math.min(r1, r2), col: Math.min(c1, c2) }, end: { row: Math.max(r1, r2), col: Math.max(c1, c2) } }
      const id = `${ts.id}:${range.start.row},${range.start.col},${range.end.row},${range.end.col}`
      if (!seen.has(id)) out.push({ sheetId: ts.id, range })
      seen.add(id)
    }
    return out
  }

  /** Rows of the members of `g` that read the cell (row, col) of `ts`, added to `out`. */
  private memberReaders(g: FGroup, ts: SheetState, row: number, col: number, out: Set<number>): void {
    const host = g.ss as SheetState
    if (g.removed) return
    for (const ref of g.refs) {
      if ((ref.target ?? host) !== ts) continue
      const a = ts.sheet.cols.pos(ref.c1)
      const b = ts.sheet.cols.pos(ref.c2)
      if (a < 0 || b < 0 || col < Math.min(a, b) || col > Math.max(a, b)) continue
      let lo = g.row1
      let hi = g.row2
      if (ref.rel1 && ref.rel2) {
        lo = Math.max(lo, row - Math.max(ref.d1, ref.d2))
        hi = Math.min(hi, row - Math.min(ref.d1, ref.d2))
      } else if (!ref.rel1 && !ref.rel2) {
        const p = ts.sheet.rows.pos(ref.d1)
        const q = ts.sheet.rows.pos(ref.d2)
        if (p < 0 || q < 0 || row < Math.min(p, q) || row > Math.max(p, q)) continue
      } else {
        // from a fixed row to the member's own row + d
        const f = ts.sheet.rows.pos(ref.rel1 ? ref.d2 : ref.d1)
        const d = ref.rel1 ? ref.d1 : ref.d2
        if (f < 0) continue
        if (row > f) lo = Math.max(lo, row - d)
        else if (row < f) hi = Math.min(hi, row - d)
      }
      for (let r = lo; r <= hi; r++) out.add(r)
    }
  }

  /**
   * Every formula cell whose references may intersect `range` on `sheetId` (logical keys per sheet;
   * for a formula group, the members with a reference inside it, see membersReferencingInside):
   * a superset of the formulas whose text a cut/paste of that range rewrites. Null when unknown.
   */
  formulaCellsReferencing(sheetId: string, range: RangeAddress): { sheetId: string; keys: number[] }[] | null {
    const ss = this.states.get(sheetId)
    if (!ss) return null
    const r1 = Math.max(0, Math.min(range.start.row, range.end.row))
    const r2 = Math.min(MAX_ROWS - 1, Math.max(range.start.row, range.end.row))
    const c1 = Math.max(0, Math.min(range.start.col, range.end.col))
    const c2 = Math.min(MAX_COLS - 1, Math.max(range.start.col, range.end.col))
    const found = new Set<FNode>()
    const hits: Vertex[] = []
    this.dependentsOfRect({ ss, r1, c1, r2, c2 }, hits)
    // a group reading the range: the members with a reference inside it become ordinary formulas
    // (their text will be rewritten); the members before and after them stay grouped (a member
    // whose ranges only overlap the range keeps its text and recalculates through the cell edits)
    const loose: [string, number][] = []
    const splitReaders = (g: FGroup): void => {
      if (g.removed) return
      const m = this.membersReferencingInside(g, ss, r1, c1, r2, c2)
      if (!m) return
      for (const n of this.splitGroup(g, m[0], m[1], true)) found.add(n)
      // members whose cell no longer holds their text got no node: a redo / undo rewrote it (not a
      // cell edit) or the move wrote the cell. Report the cell so its new text is read.
      const hs = g.ss as SheetState
      const col = g.col
      for (let r = m[0]; r <= m[1]; r++) {
        if (hs.nodeAt(r, col)) continue
        const cell = hs.sheet.cells.get(r * MAX_COLS + col)
        if (!cell || cell.formula === undefined) continue
        loose.push([hs.id, r * MAX_COLS + col])
        this.reread.push({ ss: hs, rid: hs.sheet.rows.id(r), cid: g.cid })
      }
    }
    for (const v of hits) {
      if (v instanceof FNode) found.add(v)
      else if (v instanceof RangeGroup) {
        for (const n of [...v.deps] as unknown[]) {
          if (n instanceof FGroup) splitReaders(n)
          else found.add(n as FNode)
        }
      }
    }
    // a chained group's reads of its own column between members are not registered (linkGroup
    // keeps only the part above the group): members reading the range must be rewritten too
    if (ss.groupsByCol.size) {
      for (const list of [...ss.groupsByCol.values()]) {
        for (const g of [...list]) {
          if (g.removed || !g.selfDown || !this.chainReadsRect(g, r1, c1, r2, c2)) continue
          splitReaders(g)
        }
      }
    }
    // groups inside the range (moved formulas) are read by the caller from the cells
    for (const n of this.textRefNodes) {
      if (n.arrayRange) return null // member cells hold the text too: let the caller scan
      found.add(n)
    }
    const bySheet = new Map<string, number[]>()
    for (const n of found) {
      if (n.removed || n.parked) continue
      let keys = bySheet.get(n.ss.id)
      if (!keys) bySheet.set(n.ss.id, (keys = []))
      keys.push(n.key)
    }
    for (const [id, key] of loose) {
      let keys = bySheet.get(id)
      if (!keys) bySheet.set(id, (keys = []))
      keys.push(key)
    }
    return [...bySheet].map(([id, keys]) => ({ sheetId: id, keys }))
  }

  /**
   * Formulas that read any cell of `range`, as ranges (a run of grouped formulas is one range).
   * `through`: also the members that only read them over the group's own column (running totals).
   */
  getRangeDependents(sheetId: string, range: RangeAddress, through = false): PrecedentRef[] {
    const ss = this.states.get(sheetId)
    if (!ss) return []
    const r1 = range.start.row, r2 = range.end.row, c1 = range.start.col, c2 = range.end.col
    const hits: Vertex[] = []
    this.dependentsOfRect({ ss, r1, c1, r2, c2 }, hits)
    const set = new Set<FNode | FGroup>()
    for (const v of hits) {
      if (v instanceof RangeGroup) for (const n of [...v.deps] as unknown[]) set.add(n as FNode | FGroup)
      else set.add(v)
    }
    for (const list of ss.groupsByCol.values()) for (const g of list) if (g.selfDown && this.chainReadsRect(g, r1, c1, r2, c2)) set.add(g)
    const out: PrecedentRef[] = []
    for (const n of set) {
      if (n.removed) continue
      if (n instanceof FNode) {
        out.push({ sheetId: n.ss.id, range: { start: { row: n.row, col: n.col }, end: { row: n.row, col: n.col } } })
        continue
      }
      const host = n.ss as SheetState
      const g1 = n.row1, g2 = n.row2
      for (const ref of n.refs) {
        if ((ref.target ?? host) !== ss) continue
        const a = ss.sheet.cols.pos(ref.c1), b = ss.sheet.cols.pos(ref.c2)
        if (a < 0 || b < 0 || Math.max(a, b) < c1 || Math.min(a, b) > c2) continue
        let lo = g1, hi = g2
        if (ref.rel1 && ref.rel2) {
          lo = Math.max(lo, r1 - Math.max(ref.d1, ref.d2))
          hi = Math.min(hi, r2 - Math.min(ref.d1, ref.d2))
        } else if (!ref.rel1 && !ref.rel2) {
          const p = ss.sheet.rows.pos(ref.d1), q = ss.sheet.rows.pos(ref.d2)
          if (p < 0 || q < 0 || Math.max(p, q) < r1 || Math.min(p, q) > r2) continue
        } else {
          const f = ss.sheet.rows.pos(ref.rel1 ? ref.d2 : ref.d1), d = ref.rel1 ? ref.d1 : ref.d2
          if (f < 0) continue
          if (r1 > f) lo = Math.max(lo, r1 - d)
          else if (r2 < f) hi = Math.min(hi, r2 - d)
        }
        if (lo > hi) continue
        if (through && n.selfDown && ref.rel1 && ref.rel2 && Math.max(ref.d1, ref.d2) === -1 && host === ss && a <= n.col && b >= n.col) hi = g2
        out.push({ sheetId: host.id, range: { start: { row: lo, col: n.col }, end: { row: hi, col: n.col } } })
      }
    }
    return out
  }

  /** What the formulas in `range` read, as ranges (a run of grouped formulas is taken together). */
  getRangePrecedents(sheetId: string, range: RangeAddress): PrecedentRef[] {
    const ss = this.states.get(sheetId)
    if (!ss) return []
    const out: PrecedentRef[] = []
    const used = ss.sheet.usedRange()
    if (!used) return out
    const top = Math.max(range.start.row, used.start.row), bottom = Math.min(range.end.row, used.end.row)
    for (let col = Math.max(range.start.col, used.start.col); col <= Math.min(range.end.col, used.end.col); col++) {
      const groups = (ss.groupsByCol.get(ss.sheet.cols.id(col)) ?? []).filter((g) => !g.removed && g.row1 <= bottom && g.row2 >= top).sort((a, b) => a.row1 - b.row1)
      for (const g of groups) {
        const lo = Math.max(top, g.row1), hi = Math.min(bottom, g.row2)
        for (const ref of g.refs) {
          const ts = (ref.target ?? ss) as SheetState
          const a = ts.sheet.cols.pos(ref.c1), b = ts.sheet.cols.pos(ref.c2)
          const f1 = ref.rel1 ? 0 : ts.sheet.rows.pos(ref.d1), f2 = ref.rel2 ? 0 : ts.sheet.rows.pos(ref.d2)
          if (Math.min(a, b, f1, f2) < 0) continue
          const ends = [ref.rel1 ? lo + ref.d1 : f1, ref.rel1 ? hi + ref.d1 : f1, ref.rel2 ? lo + ref.d2 : f2, ref.rel2 ? hi + ref.d2 : f2]
          out.push({ sheetId: ts.id, range: { start: { row: Math.max(0, Math.min(...ends)), col: Math.min(a, b) }, end: { row: Math.min(MAX_ROWS - 1, Math.max(...ends)), col: Math.max(a, b) } } })
        }
      }
      let gi = 0
      ss.sheet.cells.forEachInColumn(col, (row, cell) => {
        if (cell.formula === undefined) return
        while (gi < groups.length && groups[gi].row2 < row) gi++
        if (gi < groups.length && row >= groups[gi].row1) return
        out.push(...this.getPrecedents(sheetId, row, col))
      }, top, bottom)
    }
    return out
  }

  /** Formula cells that directly depend on a cell (for trace-dependents arrows). */
  getDependents(sheetId: string, row: number, col: number): CellRef[] {
    const ss = this.states.get(sheetId)
    if (!ss) return []
    const set = new Set<Vertex>()
    const e = ss.cellDeps.get(ss.pk(row, col))
    if (e instanceof FNode) set.add(e)
    else e?.forEach((n) => set.add(n))
    ss.ranges.queryCell(row, col, (g) => g.deps.forEach((n) => set.add(n)))
    // chained groups do not register reads of their own column (see linkGroup)
    for (const g of ss.groupsByCol.get(ss.sheet.cols.id(col)) ?? []) if (g.selfDown) set.add(g)
    const out: CellRef[] = []
    for (const n of set) {
      if (n instanceof FNode) out.push({ sheetId: n.ss.id, row: n.row, col: n.col })
      else if (n instanceof FGroup) {
        const rows = new Set<number>()
        this.memberReaders(n, ss, row, col, rows)
        for (const r of rows) out.push({ sheetId: n.ss.id, row: r, col: n.col })
      }
    }
    return out
  }

  /** The spill range anchored at a cell, if it currently spills. */
  getSpillRange(sheetId: string, row: number, col: number): RangeAddress | null {
    const n = this.states.get(sheetId)?.nodeAt(row, col)
    if (!n?.spill) return null
    return { start: { row, col }, end: { row: n.spill.r2, col: n.spill.c2 } }
  }

  /** Whether a formula's spill is blocked (#SPILL!), and the area it wants. */
  getBlockedSpill(sheetId: string, row: number, col: number): RangeAddress | null {
    const n = this.states.get(sheetId)?.nodeAt(row, col)
    if (!n?.blockedArea) return null
    return { start: { row, col }, end: { row: n.blockedArea.r2, col: n.blockedArea.c2 } }
  }

  // ----- for trials with other inputs (whatif.ts) -----

  private calcTables = false
  /** Calculation is "automatic except for data tables" and nobody asked for them (F9). */
  get keepsTables(): boolean {
    return this.workbook.props.calcMode === 'autoNoTable' && !this.calcTables
  }

  /** Formulas that change without an edit (RAND, NOW) or read cells the graph does not know (OFFSET). */
  volatileCells(): CellRef[] {
    return [...this.volatile].filter((n) => !n.removed && !n.parked && n.key >= 0).map((n) => ({ sheetId: n.ss.id, row: n.row, col: n.col }))
  }

  /** The areas filled by array formulas and spills. */
  arrayBoxes(): { sheetId: string; range: RangeAddress }[] {
    const out: { sheetId: string; range: RangeAddress }[] = []
    const add = (n: FNode, end: CellAddress | null) => {
      if (n.key >= 0 && end) out.push({ sheetId: n.ss.id, range: { start: { row: n.row, col: n.col }, end } })
    }
    for (const n of this.arrayNodes) add(n, n.arrayRange!.end)
    for (const n of this.spillers) if (!n.arrayRange) add(n, n.spill && { row: n.spill.r2, col: n.spill.c2 })
    return out
  }

  /** lookupName without noting the use of another workbook for the formula being calculated. */
  lookupNameQuietly(name: string, sheetId: string): { ast: Node | null; external?: boolean } | undefined {
    const u = name.toUpperCase()
    return this.nameMap.get(`${sheetId}|${u}`) ?? this.nameMap.get(sheetId.startsWith('ext') ? `${sheetId.split('_')[0]}|${u}` : `|${u}`)
  }

  /** Syntax error message for a formula cell that failed to parse. */
  getParseError(sheetId: string, row: number, col: number): string | null {
    return this.states.get(sheetId)?.nodeAt(row, col)?.parseError ?? null
  }

  /** Number of formula cells tracked. */
  get formulaCount(): number {
    let n = 0
    for (const ss of this.states.values()) n += ss.nodes.size
    for (const g of this.groupSet) n += g.size
    return n
  }

  // =========================================================================
  // EngineHost
  // =========================================================================

  readCell(sheetId: string, row: number, col: number): Scalar {
    let ss = this.lastRead
    if (ss === undefined || ss.sheet.id !== sheetId) {
      // two recent sheets (a lookup reads its own sheet and the table's in turn)
      const prev = this.prevRead
      if (prev !== undefined && prev.sheet.id === sheetId) ss = prev
      else {
        ss = this.states.get(sheetId)
        if (ss === undefined) return ERR.REF
      }
      this.prevRead = this.lastRead
      this.lastRead = ss
    }
    const k = row * MAX_COLS + col
    const t = this.tracked
    if (t !== null && t.ss === ss && row >= this.trackedRow && col >= this.trackedCol && (row !== this.trackedRow || col !== this.trackedCol)) {
      const dc = col - this.trackedCol
      const dr = row - this.trackedRow
      const m = (this.trackedReads ??= new Map()).get(dc)
      if (m === undefined || dr < m) this.trackedReads.set(dc, dr)
    }
    const cells = ss.sheet.cells
    // typed slots answer without allocating; peek never turns a typed cell into an object
    const fv = cells.fastValue(row, col)
    if (fv !== OBJ_SLOT) return fv
    const cell = cells.peekRaw(row, col)
    if (cell === undefined) return null
    if (cell.formula !== undefined) {
      const rid = ss.sheet.rows.id(row)
      const cid = ss.sheet.cols.id(col)
      const n = ss.nodes.getRC(rid, cid)
      if (n !== undefined) {
        if (n.dirty) {
          this.ensure(n)
          return cells.peekRaw(row, col)?.value ?? null
        }
      } else {
        const o = ss.spillOwner.getRC(rid, cid)
        if (o !== undefined && o.dirty) {
          this.ensure(o, true)
          return cells.peekRaw(row, col)?.value ?? null
        }
        if (ss.groupsByCol.size) {
          const g = this.groupAt(ss, row, col)
          if (g !== undefined && !g.computing) {
            if (g.dirty && row >= g.lo && (g.selfDown || row <= g.hi)) {
              this.evalOnDemand(g, row)
              return cells.peekRaw(row, col)?.value ?? null
            }
            if (g.tPass === this.pass && this.pass === this.calcPass && g.ordPass !== this.pass) {
              this.pullMember(g, row)
              return cells.peekRaw(row, col)?.value ?? null
            }
          }
        }
      }
      return cell.value
    }
    if (cell.spillParent !== undefined) {
      const o = ss.spillOwner.getRC(ss.sheet.rows.id(row), ss.sheet.cols.id(col))
      if (o !== undefined && o.dirty) {
        this.ensure(o, true)
        return cells.peekRaw(row, col)?.value ?? null
      }
    }
    return cell.value
  }

  sheetIdByName(name: string): string | undefined {
    return this.sheetByName.get(name.toLowerCase())
  }

  sheetIdsBetween(a: string, b: string): string[] | undefined {
    const link = /^\[(\d+)\](.*)$/s.exec(a)
    if (link) {
      const all = this.workbook.links[Number(link[1]) - 1]?.sheets ?? []
      const at = [link[2], b].map((name) => all.findIndex((s) => sameName(s.name, name)))
      if (at.includes(-1)) return undefined
      return all.slice(Math.min(...at), Math.max(...at) + 1).flatMap((s) => this.sheetByName.get(`${link[0].slice(0, link[0].length - link[2].length)}${s.name}`.toLowerCase()) ?? [])
    }
    const ia = this.workbook.sheets.findIndex((s) => s.name.toLowerCase() === a.toLowerCase())
    const ib = this.workbook.sheets.findIndex((s) => s.name.toLowerCase() === b.toLowerCase())
    if (ia < 0 || ib < 0) return undefined
    const lo = Math.min(ia, ib)
    const hi = Math.max(ia, ib)
    return this.workbook.sheets.slice(lo, hi + 1).map((s) => s.id)
  }

  bounds(sheetId: string): { maxRow: number; maxCol: number } {
    this.trackedExtent = true
    const ss = this.states.get(sheetId)
    return ss ? { maxRow: ss.scanRow, maxCol: ss.scanCol } : { maxRow: -1, maxCol: -1 }
  }

  openEnd(area: Area): { r2: number; c2: number } {
    this.trackedExtent = true
    const ss = this.states.get(area.sheetId)
    if (!ss) return { r2: area.r1, c2: area.c1 }
    const openR = area.r2 === MAX_ROWS - 1
    const openC = area.c2 === MAX_COLS - 1
    const r2 = openR ? Math.max(area.r1, ss.lastRow(area.c1, openC ? Math.max(area.c1, Math.min(area.c2, ss.scanCol)) : area.c2)) : area.r2
    const c2 = openC ? Math.max(area.c1, ss.lastCol(area.r1, r2)) : area.c2
    return { r2, c2 }
  }

  lookupName(name: string, sheetId: string): { ast: Node | null } | undefined {
    const u = name.toUpperCase()
    const hit = this.nameMap.get(`${sheetId}|${u}`) ?? this.nameMap.get(sheetId.startsWith('ext') ? `${sheetId.split('_')[0]}|${u}` : `|${u}`)
    if (hit?.external) this.usedExternal = true
    return hit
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
    const n = ss.nodeAt(row, col)
    if (!n) return ss.groupsByCol.size && this.groupAt(ss, row, col) ? { sheetId, r1: row, c1: col, r2: row, c2: col } : ERR.REF
    if (n.dirty) this.ensure(n)
    if (n.spill) return { sheetId, r1: row, c1: col, r2: n.spill.r2, c2: n.spill.c2 }
    if (n.blockedArea) return ERR.REF
    return { sheetId, r1: row, c1: col, r2: row, c2: col }
  }

  getFormula(sheetId: string, row: number, col: number): string | undefined {
    return this.states.get(sheetId)?.sheet.cells.peek(key(row, col))?.formula
  }

  formulaHidden(sheetId: string, row: number, col: number): boolean {
    const sheet = this.workbook.getSheet(sheetId)
    return !!sheet && isFormulaHidden(this.workbook, sheet, row, col)
  }

  isRowHidden(sheetId: string, row: number): boolean {
    return this.states.get(sheetId)?.sheet.hiddenRows.has(row) ?? false
  }

  /** Used length of a 1-D area (cells beyond the sheet's used range are blank). */
  private usedLength(area: Area): number {
    const b = this.bounds(area.sheetId)
    return Math.max(0, area.c1 === area.c2 ? Math.min(area.r2, b.maxRow) - area.r1 + 1 : Math.min(area.c2, b.maxCol) - area.c1 + 1)
  }

  exactMatch(area: Area, target: Scalar, last: boolean): number {
    return this.rangeCache.exactFind(area, this.usedLength(area), target, last)
  }

  lookupValues(area: Area, len: number): Scalar[] {
    this.trackedExtent = true
    return this.rangeCache.values(area, len)
  }

  criteriaCandidates(area: Area, rows: number, cols: number, k: CritKey): ArrayLike<number> {
    this.trackedExtent = true
    return this.rangeCache.candidates(area, rows, cols, k)
  }

  /** Groups being evaluated on demand (a reader needs a dirty member), innermost last. */
  private demandGroups: FGroup[] = []
  /** Groups a cycle through a computed reference ran through while evaluated on demand. */
  private demandCycles = new Set<FGroup>()

  /**
   * A reader needs dirty member `row` now (out of topological order). Only that member is
   * evaluated, as a single formula would be (a chain: the members above it too); it stays in the
   * dirty interval and is recalculated in order later (same inputs, same value). The member's
   * frame is not on the compute stack, so a cycle through a computed reference detected meanwhile
   * dissolves the group: its members re-run as single formulas (exact single-formula semantics).
   */
  private evalOnDemand(g: FGroup, row: number): void {
    this.demandGroups.push(g)
    try {
      if (g.selfDown) this.evalGroup(g)
      else this.evalMember(g, row)
    } finally {
      this.demandGroups.pop()
    }
    if (this.demandCycles.size && this.demandCycles.delete(g)) this.groupSpilled(g)
  }

  /**
   * A member read ahead of its group's turn in this recalculation (a dynamic reader, OFFSET /
   * INDIRECT, ordered before the group: no static edge). The group was reached by the change, but
   * its dirty rows are only known once its precedents have written their values, so a clean
   * member may still be stale. Compute it now, pulling its precedents (as reading a dirty FNode
   * does): one member, or a chain from its top (members read the ones above). Its turn in the
   * topological order still runs its dirty rows.
   */
  private pullMember(g: FGroup, row: number): void {
    let from = row
    if (g.selfDown) {
      from = g.pullPass === this.pass ? Math.max(g.row1, g.pullTo + 1) : g.row1
      if (row < from) return
      g.pullPass = this.pass
      g.pullTo = row
    }
    this.demandGroups.push(g)
    try {
      for (let r = from; r <= row && !g.removed; r++) this.evalMember(g, r)
    } finally {
      this.demandGroups.pop()
    }
    if (this.demandCycles.size && this.demandCycles.delete(g)) this.groupSpilled(g)
  }

  /** Evaluate one member of a group (its dirty interval is left as it is). */
  private evalMember(g: FGroup, row: number): void {
    const ss = g.ss as SheetState
    const prevT = this.tracked
    const prevR = this.trackedReads
    this.tracked = null
    this.trackedReads = null
    g.computing = true
    let val: CellValue
    try {
      this.evaluations++
      val = this.memberValue(g, row)
    } catch (e) {
      if (e !== GROUP_SPILLS) throw e
      g.computing = false
      this.groupSpilled(g)
      return
    } finally {
      g.computing = false
      this.tracked = prevT
      this.trackedReads = prevR
    }
    const col = g.col
    const cell = ss.sheet.cells.peekRaw(row, col)
    if (!cell || cell.formula === undefined || sameValue(cell.value, val)) return
    const k = row * MAX_COLS + col
    if (this.vc) this.noteValue(ss, k)
    ss.sheet.cells.noteWrite(k)
    cell.value = val
    if (this.rangeCache.size) this.invalidate(ss.id, row, col, row, col)
    this.pushRect(ss, row, col, row, col)
  }

  /** Set while a group is evaluated in topological order: every precedent cell is calculated. */
  private cleanReads = false

  gridValues(area: Area, rows: number, cols: number): Scalar[] | null {
    return this.cleanReads ? this.rangeCache.grid(area, rows, cols) : null
  }

  memoResult(areas: Area[], k: string, compute: () => number | ErrorValue): number | ErrorValue {
    return this.rangeCache.memo(areas, k, compute)
  }

  /** Drop cached range indexes / results overlapping a rectangle. */
  private invalidate(sheetId: string, r1: number, c1: number, r2: number, c2: number): void {
    this.rangeCache.invalidate(sheetId, r1, c1, r2, c2)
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
    // only what formulas can see of a table: styles, filters and totals settings do not matter here
    const tables = sheet.props.tables.map((t) => [t.name, t.range, t.headerRow, t.totalsRow, t.columns.map((c) => c.name)])
    return `${sheet.name}\u0001${JSON.stringify(tables)}\u0001${JSON.stringify(sheet.props.merges)}`
  }

  /** The values kept of other workbooks become sheets that references resolve to; they have no formulas. */
  private buildLinks(): void {
    this.workbook.links.forEach((l, i) => {
      if (l.other) return
      for (const [j, s] of l.sheets.entries()) {
        if (!s.cells || s.missing) continue
        const id = `ext${i + 1}_${j}`
        const ss = new SheetState(shadowSheet(s.cells, id, `[${i + 1}]${s.name}`, s.asked))
        for (const k of ss.sheet.cells.keys()) {
          const r = Math.floor(k / MAX_COLS)
          ss.added(r, k - r * MAX_COLS)
        }
        this.states.set(id, ss)
        this.sheetByName.set(ss.sheet.name.toLowerCase(), id)
      }
      this.sheetByName.set(`[${i + 1}]`, `ext${i + 1}`)
    })
  }

  /** Does a formula refer to another workbook whose values were never read? Its own last value is all there is. */
  unreadLinks(formula: string): boolean {
    if (!isExternalFormula(formula)) return false
    const refs = linkRefs(formula)
    if (!refs.length) return true
    return refs.some(({ link, sheets }) => {
      const l = this.workbook.links[link - 1]
      if (!isBookLink(l)) return true
      if (!sheets) return !l.names.length
      return sheets.split(':').some((name) => { const s = l.sheets.find((x) => sameName(x.name, name)); return !s?.cells })
    })
  }

  private buildNames(): void {
    this.nameMap.clear()
    this.ownSheetNames = false
    for (const def of this.workbook.names) {
      let ast: Node | null = null
      try {
        const f = def.formula.startsWith('=') ? def.formula.slice(1) : def.formula
        ast = parseFormula(f)
      } catch {
        ast = null
      }
      if (ast) walk(ast, (x) => { if (x.type === 'ref' && x.ref.kind !== 'error' && x.ref.sheet === undefined) this.ownSheetNames = true })
      this.nameMap.set(`${def.scopeSheetId ?? ''}|${def.name.toUpperCase()}`, { def, ast, external: this.unreadLinks(def.formula) })
    }
    this.workbook.links.forEach((l, i) => {
      if (l.other) return
      for (const n of l.names) {
        const at = n.sheet === undefined ? -1 : l.sheets.findIndex((s) => sameName(s.name, n.sheet!))
        const formula = nameFormula(n.refersTo ?? '#REF!', i + 1)
        const hit = { def: { name: n.name, formula } as DefinedName, ast: tryParse(formula).ast ?? null, external: this.unreadLinks(formula) }
        const u = n.name.toUpperCase()
        if (n.sheet === undefined || !this.nameMap.has(`ext${i + 1}|${u}`)) this.nameMap.set(`ext${i + 1}|${u}`, hit)
        if (at >= 0) this.nameMap.set(`ext${i + 1}_${at}|${u}`, hit)
      }
    })
  }

  private buildTables(): void {
    this.tableMap.clear()
    for (const sheet of this.workbook.sheets) {
      for (const t of sheet.props.tables) this.tableMap.set(t.name.toUpperCase(), { sheetId: sheet.id, table: t })
    }
  }

  private createNode(ss: SheetState, row: number, col: number, cell: Cell): FNode {
    const sheet = ss.sheet
    const n = new FNode(ss, sheet.rows.id(row), sheet.cols.id(col), cell.formula!)
    n.srcTok = this.tok
    n.astTok = this.tok
    n.external = this.unreadLinks(n.formula)
    if (cell.arrayRange) n.arrayRange = cell.arrayRange
    // Fast path: one parse and one dependency walk per formula shape.
    const shape = scanShape(n.formula)
    const t = shape && shapeTemplate(n.formula, shape)
    const plan = t ? depPlan(t) : null
    // a range written end-first (G1:F16) is not rendered back from ids (that would normalise it):
    // the text follows the step log, as text-only formulas do
    const reversed = shape !== null && shape.refs.some((r, i) => r.kind !== 'cell' && reversedRange(n.formula, shape.spans[2 * i], shape.spans[2 * i + 1]))
    if (reversed) n.reversedText = true
    if (t && shape && !reversed) {
      // references on line ids, in source order (renders the text and re-derives the AST later)
      const refs = shape.refs
      const ids: number[] = new Array(refs.length * 4)
      const rows = sheet.rows
      const cols = sheet.cols
      for (let i = 0; i < refs.length; i++) {
        const r = refs[i]
        ids[4 * i] = rows.id(r.r1)
        ids[4 * i + 1] = cols.id(r.c1)
        ids[4 * i + 2] = rows.id(r.r2)
        ids[4 * i + 3] = cols.id(r.c2)
      }
      n.ids = ids
      n.template = t
    }
    if (t && plan) {
      n.kernel = reversed ? null : kernelOf(t)
      if (n.kernel === null) n.ast = instantiateShape(t, shape!)
      n.volatile = plan.volatile
      n.dynamicRef = plan.dynamicRef
      n.usesHidden = plan.usesHidden
      n.online = plan.online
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
    ss.nodes.set(n.pk, n)
    this.flag(n)
    return n
  }

  /** Add a node to the engine-wide sets its flags call for. */
  private flag(n: FNode): void {
    if (n.volatile) this.volatile.add(n)
    if (n.online) this.onlineNodes.add(n)
    if (n.positional || n.parseError !== null || n.arrayRange || n.reversedText) this.textRefNodes.add(n)
    if (n.positional || n.dynamicRef) this.positionalNodes.add(n)
    if (n.errRef) this.errRefNodes.add(n)
    if (n.usesTable) this.tableUsers.add(n)
    if (n.usesName) this.nameUsers.add(n)
    if (n.arrayRange) this.arrayNodes.add(n)
  }

  private removeNode(n: FNode): void {
    if (n.sums) {
      for (const c of n.sums.values()) this.rangeCache.removeSum(n.ss.id, c)
      n.sums = null
    }
    if (n.spill) this.clearSpill(n)
    const cd = n.cellDeps
    if (cd) {
      for (let i = 0; i < cd.length; i += 2) {
        const ss = cd[i] as SheetState
        const k = cd[i + 1] as number
        const e = ss.cellDeps.get(k)
        if (e === n) {
          ss.cellDeps.delete(k)
          ss.depColDec(k)
        }
        else if (e instanceof Set) {
          e.delete(n)
          if (!e.size) {
            ss.cellDeps.delete(k)
            ss.depColDec(k)
          }
        }
      }
    }
    const gs = n.groups
    if (gs) for (let i = 0; i < gs.length; i += 2) (gs[i] as SheetState).ranges.remove(gs[i + 1] as RangeGroup<FNode>, n)
    if (n.ss.nodes.get(n.pk) === n) n.ss.nodes.delete(n.pk)
    this.volatile.delete(n)
    this.onlineNodes.delete(n)
    this.textRefNodes.delete(n)
    this.blocked.delete(n)
    this.circular.delete(n)
    this.pendingSeeds.delete(n)
    this.circSpills.delete(n)
    this.cycSpills.delete(n)
    this.spillers.delete(n)
    this.positionalNodes.delete(n)
    this.threeDNodes.delete(n)
    this.errRefNodes.delete(n)
    this.tableUsers.delete(n)
    this.nameUsers.delete(n)
    this.arrayNodes.delete(n)
    this.stepSeeds.delete(n)
    n.removed = true
    n.dirty = false
  }

  /** Register `n` as a dependent of the cell with physKey `pk` on `ss`. */
  private linkCell(ss: SheetState, pk: number, n: FNode): void {
    const c = ss.sheet.cols.pos(physCol(pk))
    if (c > ss.depMaxCol) ss.depMaxCol = c
    const e = ss.cellDeps.get(pk)
    if (e === undefined) {
      ss.cellDeps.set(pk, n)
      ss.depColInc(pk)
    }
    else if (e instanceof Set) e.add(n)
    else if (e !== n) ss.cellDeps.set(pk, new Set([e, n]))
  }

  /** Register a rectangle (logical coordinates on `ss`) as a precedent of `n`. */
  private linkRect(n: FNode, ss: SheetState, r1: number, c1: number, r2: number, c2: number): void {
    const rows = ss.sheet.rows
    const cols = ss.sheet.cols
    if (r1 === r2 && c1 === c2) {
      const pk = physKey(rows.id(r1), cols.id(c1))
      this.linkCell(ss, pk, n)
      ;(n.cellDeps ??= []).push(ss, pk)
      return
    }
    // whole columns / rows keep fixed numbers; other endpoints follow their lines
    const fr = r1 === 0 && r2 === MAX_ROWS - 1
    const fc = c1 === 0 && c2 === MAX_COLS - 1
    const g = ss.ranges.add(fr, fc, fr ? r1 : rows.id(r1), fc ? c1 : cols.id(c1), fr ? r2 : rows.id(r2), fc ? c2 : cols.id(c2), n)
    ;(n.groups ??= []).push(ss, g)
  }

  /** addAreaDep for an unqualified reference on the formula's own sheet (no Area allocation). */
  private addRefDep(n: FNode, ss: SheetState, r: RefInfo): void {
    this.linkRect(n, ss, r.r1, r.c1, r.r2, r.c2)
  }

  private addAreaDep(n: FNode, a: Area): void {
    const ss = this.states.get(a.sheetId)
    if (!ss) return
    this.linkRect(n, ss, a.r1, a.c1, a.r2, a.c2)
  }


  /**
   * Precedents of "@range": the one cell in the formula's row or column. Without this, `=@A:A` in column A's
   * neighbour would recalculate with every cell of the column, and a total above its own column be circular.
   * False: not a plain range of the formula's own sheet, take everything it mentions.
   */
  private collectIntersected(n: FNode, node: Node, sheetId: string, depth: number): boolean {
    let a: Area | null = null
    if (node.type === 'ref') {
      const r = node.ref
      if (r.kind === 'error' || r.sheet2 !== undefined || r.trim) return false
      const id = r.sheet === undefined ? sheetId : this.sheetIdByName(r.sheet)
      if (id) a = { sheetId: id, r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 }
    } else if (node.type === 'struct') {
      n.usesTable = true
      const x = resolveStructured(node.spec, this, n.ss.id, n.row, n.col)
      if (!isErr(x)) a = x
    } else if (node.type === 'name' && depth <= 20) {
      const id = node.sheet !== undefined ? this.sheetIdByName(node.sheet) : sheetId
      const ast = id === undefined ? null : this.lookupName(node.name, id)?.ast
      if (ast?.type !== 'ref') return false
      n.usesName = true
      return this.collectIntersected(n, ast, sheetId, depth + 1)
    }
    if (!a) return false
    if (a.sheetId !== n.ss.id) {
      // rows of two sheets move apart when only one of them is edited
      n.positional = true
      return false
    }
    if (a.r1 === a.r2 && a.c1 === a.c2) this.addAreaDep(n, a)
    else if (a.c1 === a.c2) {
      if (n.row >= a.r1 && n.row <= a.r2) this.addAreaDep(n, { ...a, r1: n.row, r2: n.row })
    } else if (a.r1 === a.r2 && n.col >= a.c1 && n.col <= a.c2) this.addAreaDep(n, { ...a, c1: n.col, c2: n.col })
    return true
  }

  /** SUMIF(A1:A9,x,B1) reads B1:B9. Excel recalculates such formulas with every edit, and so do we. */
  private beyond(n: FNode): void {
    n.volatile = true
    n.dynamicRef = true
  }

  private readsBeyondThird(n: FNode, args: Node[], sheetId: string): boolean {
    const a = this.plainArea(n, args[0], sheetId, 0)
    const b = this.plainArea(n, args[2], sheetId, 0)
    return !a || !b || a.r2 - a.r1 > b.r2 - b.r1 || a.c2 - a.c1 > b.c2 - b.c1
  }

  private plainArea(n: FNode, node: Node, sheetId: string, depth: number): Area | null {
    if (node.type === 'ref') {
      const r = node.ref
      if (r.kind === 'error' || r.sheet2 !== undefined) return null
      const id = r.sheet === undefined ? sheetId : this.sheetIdByName(r.sheet)
      return id ? { sheetId: id, r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 } : null
    }
    if (node.type === 'struct') {
      const a = resolveStructured(node.spec, this, n.ss.id, n.row, n.col)
      return isErr(a) ? null : a
    }
    if (node.type !== 'name' || depth > 20) return null
    const id = node.sheet !== undefined ? this.sheetIdByName(node.sheet) : sheetId
    const ast = id === undefined ? null : this.lookupName(node.name, id)?.ast
    return ast ? this.plainArea(n, ast, sheetId, depth + 1) : null
  }

  /**
   * The formula being calculated reads past the reference it was given. Sizes can part after it was
   * registered (a row inserted on one of two sheets), so this is noticed when it happens.
   */
  readsBeyond(sheetId: string, row: number, col: number): void {
    const n = this.computeStack[this.computeStack.length - 1]
    if (n && n.row === row && n.col === col && n.ss.id === sheetId) {
      if (n.volatile && n.dynamicRef) return
      this.beyond(n)
      this.flag(n)
    } else if (this.groupSet.size) {
      const ss = this.states.get(sheetId)
      if (ss && this.groupAt(ss, row, col)) throw GROUP_SPILLS // members of a group cannot do this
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
        if (ids && r.sheet2 !== undefined) {
          // 3D references never follow one sheet's band edits (Excel adjusts them only for edits
          // covering every sheet in the span): fixed positions on each sheet
          this.threeDNodes.add(n)
          for (const id of ids) {
            const ss = this.states.get(id)
            if (!ss) continue
            const g = ss.ranges.add(true, true, r.r1, r.c1, r.r2, r.c2, n)
            ;(n.groups ??= []).push(ss, g)
          }
        } else if (ids) for (const id of ids) this.addAreaDep(n, { sheetId: id, r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 })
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
          // a data table reads the row above and the column left of its results
          if (def.name === 'TABLE' && n.arrayRange && n.row > 0 && n.col > 0) {
            const b = n.arrayRange
            this.addAreaDep(n, { sheetId: n.ss.id, r1: n.row - 1, c1: n.col - 1, r2: n.row - 1, c2: b.end.col })
            this.addAreaDep(n, { sheetId: n.ss.id, r1: n.row, c1: n.col - 1, r2: b.end.row, c2: n.col - 1 })
          }
          if (def.volatile) n.volatile = true
          if (DYNAMIC_REF.has(def.name)) n.dynamicRef = true
          if (def.usesHidden) n.usesHidden = true
          if (RESIZES.has(def.name) && node.args.length > 2 && this.readsBeyondThird(n, node.args, sheetId)) this.beyond(n)
          if (def.online) n.online = true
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
        if (node.op === '@' && this.collectIntersected(n, node.arg, sheetId, depth)) return
        this.collectDeps(n, node.arg, sheetId, depth)
        return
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

  /**
   * A large block of cells changed at once (sort: Workbook.permuteRows marks it as a BlockKeySet):
   * one pass over the block instead of a cellChanged per key. Formula nodes whose text changed are
   * re-created, spills and blocked anchors re-checked, and everything reading the block recalculates.
   */
  private blockChanged(ss: SheetState, b: { top: number; c1: number; rows: number; cols: number }, seeds: Set<FNode>, rects: Rect[]): void {
    const r1 = b.top
    const r2 = b.top + b.rows - 1
    const c1 = b.c1
    const c2 = b.c1 + b.cols - 1
    const cells = ss.sheet.cells
    // Rows of a group still holding its member text (a sort moved members inside the group's rows,
    // see sortTranslator) stay grouped and recalculate; other rows leave the group.
    for (const list of [...ss.groupsByCol.values()]) {
      for (const g of [...list]) {
        const gc = g.col
        if (gc < c1 || gc > c2 || g.row2 < r1 || g.row1 > r2) continue
        const a = Math.max(g.row1, r1)
        const b = Math.min(g.row2, r2)
        const render = this.memberRenderer(g)
        const bad: number[] = []
        for (let r = a; r <= b; r++) {
          const c = cells.peekRaw(r, gc)
          if (!render || !c || c.formula === undefined || c.arrayRange || c.formula !== render(r)) bad.push(r)
        }
        if (bad.length > (b - a + 1) / 2) {
          this.splitGroup(g, a, b, false)
          continue
        }
        g.mark(a, b)
        this.dirtyGroups.add(g)
        for (const row of bad) {
          const h = this.groupAt(ss, row, gc)
          if (h) this.splitGroup(h, row, row, false)
        }
      }
    }
    const old: FNode[] = []
    for (const n of ss.nodes.values()) {
      const r = n.row
      if (r < r1 || r > r2) continue
      const c = n.col
      if (c >= c1 && c <= c2) old.push(n)
    }
    for (const n of old) {
      const row = n.row
      const col = n.col
      const cell = cells.peekRaw(row, col)
      if (cell && cell.formula === n.srcText && !isArrayMember(cell, row, col) && sameRange(n.arrayRange, cell.arrayRange)) continue
      if (n.spill) rects.push({ ss, r1: row, c1: col, r2: n.spill.r2, c2: n.spill.c2 })
      this.removeNode(n)
    }
    if (ss.spillOwner.size) {
      const rows = ss.sheet.rows
      const colsO = ss.sheet.cols
      for (const [pk, o] of ss.spillOwner) {
        const r = rows.pos(physRow(pk))
        if (r < r1 || r > r2) continue
        const c = colsO.pos(physCol(pk))
        if (c < c1 || c > c2) continue
        const x = cells.peekRaw(r, c)
        if (!x || x.spillParent === undefined) {
          ss.spillOwner.delete(pk)
          if (!o.removed && !o.parked) seeds.add(o)
        }
      }
    }
    for (const bl of this.blocked) {
      if (bl.ss === ss && bl.blockedArea && !(bl.blockedArea.r2 < r1 || bl.row > r2 || bl.blockedArea.c2 < c1 || bl.col > c2)) seeds.add(bl)
    }
    for (let c = c1; c <= c2; c++) {
      // rows of groups kept above are skipped
      const kept = (ss.groupsByCol.get(ss.sheet.cols.id(c)) ?? []).filter((g) => !(g.row2 < r1 || g.row1 > r2)).map((g) => [g.row1, g.row2])
      kept.sort((x, y) => x[0] - y[0])
      let from = r1
      for (const [ga, gb] of [...kept, [r2 + 1, r2 + 1]]) {
        const to = Math.min(r2, ga - 1)
        if (from <= to) {
          cells.forEachInColumn(
            c,
            (row, cell) => {
              if (cell.formula === undefined || isArrayMember(cell, row, c) || ss.nodeAt(row, c)) return
              seeds.add(this.createNode(ss, row, c, cells.get(row * MAX_COLS + c)!))
            },
            from,
            to
          )
        }
        from = Math.max(from, gb + 1)
      }
    }
    ss.blockMoved(r1, r2, c1, c2)
    this.invalidate(ss.id, r1, c1, r2, c2)
    rects.push({ ss, r1, c1, r2, c2 })
  }

  private cellChanged(ss: SheetState, k: number, seeds: Set<FNode>, rects: Rect[]): void {
    const row = Math.floor(k / MAX_COLS)
    const col = k - row * MAX_COLS
    // (peek: a typed value cell is not turned into an object; formula cells are objects anyway)
    const cell = ss.sheet.cells.peek(k)
    const pk = ss.pk(row, col)
    if (ss.groupsByCol.size) {
      const g = this.groupAt(ss, row, col)
      if (g !== undefined) {
        const cell0 = ss.sheet.cells.peekRaw(row, col)
        // a member whose text is unchanged (a style edit, a member a sort moved inside its group) stays
        if (!(cell0 && cell0.formula === this.renderMember(g, row) && !cell0.arrayRange)) this.splitGroup(g, row, row, false)
        else {
          g.mark(row, row)
          this.dirtyGroups.add(g)
          return
        }
      }
    }
    const formula = cell?.formula
    if (cell?.arrayRange) ss.hasCse = true
    const member = cell ? isArrayMember(cell, row, col) : false
    const old = ss.nodes.get(pk)
    if (old) {
      if (formula !== undefined && !member && old.srcText === formula && sameRange(old.arrayRange, cell!.arrayRange)) {
        // e.g. style-only edit; value preserved by the model. A rollback restores the cell data
        // without its value (the engine never saw the edit it undoes): calculate it again.
        // So does a cut over a formula of the same text (cells moved by one onto their like).
        if (this.rollingBack || cell!.value === null) seeds.add(old)
        return
      }
      // (cycSpill: the formulas zeroed on a cycle through where it would spill are free now)
      const box = old.spill ?? old.cycSpill
      if (box) rects.push({ ss, r1: row, c1: col, r2: box.r2, c2: box.c2 })
      this.removeNode(old)
    }
    const owner = ss.spillOwner.get(pk)
    if (owner && owner !== old && (!cell || cell.spillParent === undefined)) {
      ss.spillOwner.delete(pk)
      if (!owner.removed) seeds.add(owner)
    }
    for (const b of this.blocked) {
      if (b.ss === ss && b.blockedArea && row >= b.row && row <= b.blockedArea.r2 && col >= b.col && col <= b.blockedArea.c2) seeds.add(b)
    }
    if (formula !== undefined && !member) seeds.add(this.createNode(ss, row, col, cell!))
    else if (member && this.rollingBack) {
      // a restored member: its anchor writes its value
      const ar = cell!.arrayRange!
      const a = ss.nodes.get(ss.pk(Math.min(ar.start.row, ar.end.row), Math.min(ar.start.col, ar.end.col)))
      if (a && !a.removed) seeds.add(a)
    }
    if (cell) ss.added(row, col)
    else ss.removed(row, col)
    this.invalidate(ss.id, row, col, row, col)
    rects.push({ ss, r1: row, c1: col, r2: row, c2: col })
  }

  // =========================================================================
  // Recalculation
  // =========================================================================

  private recalcFrom(seeds: Vertex[], rects: Rect[]): void {
    const it = this.recalcSteps(seeds, rects, false)
    while (!it.next().done);
  }

  /**
   * recalcFrom as resumable steps: with `sliced` it yields every few dozen evaluations and inside
   * large groups (chunks of GROUP_CHUNK members), for the final calculation of a cooperative build.
   */
  /** The values of a spill (null: too large to compare: treated as changed). */
  private spillValues(n: FNode): CellValue[] | null {
    const sp = n.spill
    if (!sp || (sp.r2 - n.row + 1) * (sp.c2 - n.col + 1) > 4096) return null
    const out: CellValue[] = []
    const cells = n.ss.sheet.cells
    for (let r = n.row; r <= sp.r2; r++) for (let c = n.col; c <= sp.c2; c++) out.push(cells.valueAt(r, c))
    return out
  }

  /** Recalculations started (FNode.dynGen). */
  private calcGen = 1

  private *recalcSteps(seeds: Vertex[], rects: Rect[], sliced: boolean): Generator<BuildProgress, void> {
    this.calcGen++
    let curSeeds: Vertex[] = seeds
    let work = 0
    // anchors unblocked by spills released while applying the change (e.g. a deleted formula)
    if (this.lateSeeds.length) {
      for (const v of this.lateSeeds) curSeeds.push(v)
      this.lateSeeds = []
    }
    // Volatile formulas are recalculated every time, but their dependents only when their result
    // changes (Excel / v1): those the change does not reach run after the round (volQueue).
    let volQueue: FNode[] = [...this.volatile]
    let curRects = rects
    for (let round = 0; round < 25; round++) {
      this.calcPass = ++this.pass
      const starts: Vertex[] = []
      for (const s of curSeeds) if (!(s instanceof FNode) || !(s.removed || s.parked)) starts.push(s)
      for (const r of curRects) {
        this.dependentsOfRect(r, starts)
        if (this.groupSet.size) this.pushRect(r.ss, r.r1, r.c1, r.r2, r.c2)
      }
      if (this.dirtyGroups.size) {
        for (const g of this.dirtyGroups) if (g.dirty && !g.removed) starts.push(g)
        this.dirtyGroups.clear()
      }
      if (!starts.length && !volQueue.length) return
      const order = !starts.length ? [] : sliced ? yield* this.tarjanSteps(starts, true) : this.tarjan(starts)
      if (sliced) yield { phase: 'calc', done: 0, total: order.length }
      this.lateRects = []
      this.lateSeeds = []
      // volatile formulas this round does not reach: recalculated before its ordered evaluation
      // (everything the change dirties is marked, so a cycle through them is found as before),
      // their unreached readers in the next round only when the result changed
      for (const v of volQueue) {
        if (v.removed || v.parked || v.tPass === this.pass) continue
        if (sliced && (++work & 3) === 0) yield { phase: 'calc', done: 0, total: volQueue.length }
        const before = this.cellValue(v)
        const sp = v.spill
        const r2 = sp ? sp.r2 : v.row
        const c2 = sp ? sp.c2 : v.col
        const blocked = v.blockedArea
        const circ = v.circular
        const spilled = sp ? this.spillValues(v) : null
        v.dirty = true
        this.compute(v)
        const now = v.spill
        let changed = !sameValue(before, this.cellValue(v)) || (sp === null) !== (now === null) || blocked !== v.blockedArea || circ !== v.circular
        if (!changed && sp && now) changed = sp.r2 !== now.r2 || sp.c2 !== now.c2 || !sameValues(spilled, this.spillValues(v))
        if (changed) this.lateRects.push({ ss: v.ss, r1: v.row, c1: v.col, r2: Math.max(r2, now ? now.r2 : v.row), c2: Math.max(c2, now ? now.c2 : v.col) })
      }

      for (let i = order.length - 1; i >= 0; i--) {
        const e = order[i]
        if (sliced && (++work & 3) === 0) yield { phase: 'calc', done: order.length - i, total: order.length }
        if (e instanceof FNode) {
          if (e.tSelf === this.pass) this.evalCycle([e])
          else if (e.dirty) {
            this.orderedNode = e
            this.compute(e)
          }
        } else if (e instanceof FGroup) {
          e.ordPass = this.pass
          while (e.dirty && !e.removed) {
            // (interpreted members are ~100x slower than vector ones: smaller chunks)
            this.evalGroup(e, true, sliced ? (e.vk === null || e.kernel === null ? GROUP_CHUNK >> 4 : GROUP_CHUNK) : Infinity)
            if (sliced && e.dirty) yield { phase: 'calc', done: order.length - i, total: order.length }
          }
        } else if (Array.isArray(e)) {
          const grouped = e.filter((v): v is FGroup => v instanceof FGroup)
          if (grouped.length) {
            // a cycle through a group: its members become ordinary formulas and run again
            for (const g of grouped) if (!g.removed) for (const m of this.dissolve(g)) this.lateSeeds.push(m)
            for (const v of e) if (v instanceof FNode && !v.removed) this.lateSeeds.push(v)
            continue
          }
          const nodes = e.filter((v): v is FNode => v instanceof FNode)
          if (nodes.length) this.evalCycle(nodes)
        }
      }
      volQueue = []
      curSeeds = this.lateSeeds
      // Formulas reading through computed references may have read cells this round changed
      // afterwards (spills, displaced or zeroed anchors): they read again in the next round.
      if (this.lateSeeds.length || this.lateRects.length) for (const v of this.volatile) if (v.dynamicRef) volQueue.push(v)
      curRects = this.lateRects
      // next round: late spill rects and displaced / unblocked anchors (returns when none)
    }
  }

  /** Push vertices that depend on any cell of the rect. */
  private dependentsOfRect(r: Rect, out: Vertex[]): void {
    const ss = r.ss
    const area = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1)
    const rows = ss.sheet.rows
    const cols = ss.sheet.cols
    // only columns somebody references cell by cell
    let live: number[] | null = null
    if (area > 64 && r.c2 - r.c1 < 64) {
      live = []
      for (let col = r.c1; col <= r.c2; col++) {
        const cid = cols.id(col)
        const e = ss.depCols.get(cid)
        if (!e) continue
        if (e.rows) {
          // few keys: visit them directly
          for (const rid of e.rows) {
            const row = rows.pos(rid)
            if (row < r.r1 || row > r.r2) continue
            const d = ss.cellDeps.getRC(rid, cid)
            if (d instanceof FNode) out.push(d)
            else if (d) for (const n of d) out.push(n)
          }
        } else live.push(col)
      }
    }
    const liveArea = live ? live.length * (r.r2 - r.r1 + 1) : area
    if (live && !live.length) {
      // nothing
    } else if (liveArea <= ss.cellDeps.size) {
      for (let row = r.r1; row <= r.r2; row++) {
        const rid = rows.id(row)
        if (live) {
          for (const col of live) {
            const e = ss.cellDeps.getRC(rid, cols.id(col))
            if (e instanceof FNode) out.push(e)
            else if (e) for (const n of e) out.push(n)
          }
          continue
        }
        for (let col = r.c1; col <= r.c2; col++) {
          const e = ss.cellDeps.getRC(rid, cols.id(col))
          if (e instanceof FNode) out.push(e)
          else if (e) for (const n of e) out.push(n)
        }
      }
    } else {
      for (const [k, e] of ss.cellDeps) {
        const row = rows.pos(physRow(k))
        const col = cols.pos(physCol(k))
        if (row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) {
          if (e instanceof FNode) out.push(e)
          else for (const n of e) out.push(n)
        }
      }
    }
    ss.ranges.queryRect(r.r1, r.c1, r.r2, r.c2, (g) => out.push(g))
  }

  private neighbors(v: Vertex): Vertex[] {
    if (v instanceof FGroup) {
      const out: Vertex[] = []
      if (!v.removed) this.dependentsOfRect({ ss: v.ss as SheetState, r1: v.row1, c1: v.col, r2: v.row2, c2: v.col }, out)
      return out
    }
    if (!(v instanceof FNode)) return [...v.deps]
    const out: Vertex[] = []
    const ss = v.ss
    const e = ss.cellDeps.getRC(v.rid, v.cid)
    if (e instanceof FNode) out.push(e)
    else if (e) for (const n of e) out.push(n)
    const row = v.row
    const col = v.col
    if (row < 0 || col < 0) return out
    ss.ranges.queryCellInto(row, col, out)
    if (v.spill) this.dependentsOfRect({ ss, r1: row, c1: col, r2: v.spill.r2, c2: v.spill.c2 }, out)
    else if (v.cycSpill) this.dependentsOfRect({ ss, r1: row, c1: col, r2: v.cycSpill.r2, c2: v.cycSpill.c2 }, out)
    return out
  }

  /**
   * Like neighbors, but a vertex with at most one neighbour returns it bare (or null) instead of
   * allocating an array: the common case in long chains.
   */
  private neighborsLite(v: Vertex): Vertex | Vertex[] | null {
    if (v instanceof FGroup) {
      const out = this.neighbors(v)
      return out.length === 1 ? out[0] : out.length ? out : null
    }
    if (!(v instanceof FNode)) return v.deps.size === 1 ? v.deps.values().next().value! : v.deps.size ? [...v.deps] : null
    const ss = v.ss
    if (!v.spill && !v.cycSpill && !ss.ranges.mayContain(v.row, v.col)) {
      const e = ss.cellDeps.getRC(v.rid, v.cid)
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
    const it = this.tarjanSteps(starts, false)
    let r = it.next()
    while (!r.done) r = it.next()
    return r.value
  }

  /** tarjan as resumable steps: with `sliced` it yields every 256 visited vertices (cooperative builds). */
  private *tarjanSteps(starts: Vertex[], sliced: boolean): Generator<BuildProgress, (Vertex | Vertex[])[]> {
    const pass = this.pass
    let index = 0
    const stack: Vertex[] = []
    const out: (Vertex | Vertex[])[] = []
    const fv: Vertex[] = []
    /** Each frame's neighbours: an array, a single vertex, or null. */
    const fnb: (Vertex | Vertex[] | null)[] = []
    const fi: number[] = []
    let depth = 0
    const cache = this.rangeCache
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
      if (sliced && (index & 255) === 0) yield { phase: 'calc', done: 0, total: index }
      while (depth) {
        const d = depth - 1
        const v = fv[d]
        const nb = fnb[d]
        if (nb !== null && fi[d] < (Array.isArray(nb) ? nb.length : 1)) {
          const w = Array.isArray(nb) ? nb[fi[d]++] : (fi[d]++, nb)
          if (w instanceof FNode ? w.removed || w.parked : w instanceof FGroup && w.removed) continue
          if (w === v) {
            w.tSelf = pass
            continue
          }
          if (w.tPass !== pass) {
            visit(w)
            if (sliced && (index & 255) === 0) yield { phase: 'calc', done: 0, total: index }
          } else if (w.tOn && w.tIdx < v.tLow) v.tLow = w.tIdx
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

  private ensure(n: FNode, viaSpill = false): void {
    if (n.iterMember) return
    if (n.computing) {
      this.circularHit = true
      n.circular = true
      this.circular.add(n)
      // a cycle through a computed reference (OFFSET / INDIRECT) the static graph does not see:
      // every formula on it, from n up to the reader (n itself when it reads only itself), is
      // circular (0), as in Excel, for the rest of this recalculation (a later recompute of a
      // member in another detection window must not undo it: history-independent)
      const st = this.computeStack
      const from = st.lastIndexOf(n)
      // (through a spill it stays a known limitation, as in v1: see Engine semantics)
      let spilled = viaSpill
      for (let i = from + 1; i < st.length && !spilled; i++) if (this.computeVia[i]) spilled = true
      // through a member of a group evaluated on demand (its frame is not on the stack): the
      // group becomes single formulas, which re-run and find the cycle with every frame
      if (this.demandGroups.length) {
        for (const g of this.demandGroups) this.demandCycles.add(g)
        return
      }
      if (!spilled && !this.workbook.props.iterativeCalc?.enabled && from >= 0) {
        for (let i = from; i < st.length; i++) {
          this.dynCycle.add(st[i])
          st[i].dynGen = this.calcGen
          st[i].circular = true
          this.circular.add(st[i])
        }
      }
      return
    }
    if (this.evalDepth > 2000) return // pathological on-demand depth: keep the stale value
    this.evalDepth++
    this.nextVia = viaSpill
    try {
      this.compute(n)
    } finally {
      this.evalDepth--
    }
  }

  /** Reference positions for kernel evaluation, reused per compute depth. */
  private posScratch: number[][] = []

  private compute(n: FNode): void {
    if (n.computing || n.removed || n.parked) return
    // called straight from the topological loop: every precedent is calculated
    const ordered = this.orderedNode === n
    this.orderedNode = null
    n.computing = true
    if (n.cycSpill !== null) {
      n.cycSpill = null
      this.cycSpills.delete(n)
    }
    if (n.circular && !n.iterMember) {
      n.circular = false
      this.circular.delete(n)
    }
    this.evaluations++
    let result: Scalar | Matrix
    const row = n.row
    const col = n.col
    const prevT = this.tracked
    const prevR = this.trackedReads
    const prevRow = this.trackedRow
    const prevCol = this.trackedCol
    const prevE = this.trackedExtent
    this.trackedExtent = false
    const prevX = this.usedExternal
    this.usedExternal = n.external
    const prevA = this.asked
    const prevM = this.missing
    this.asked = null
    this.missing = 0
    this.tracked = n
    this.trackedRow = row
    this.trackedCol = col
    this.trackedReads = null
    this.computeStack.push(n)
    this.computeVia.push(this.nextVia)
    this.nextVia = false
    try {
      let v: Scalar | typeof FALLBACK = FALLBACK
      if (n.external) v = ERR.REF
      else if (n.kernel !== null) {
        // (compute is re-entrant through on-demand reads: one scratch array per depth)
        const depth = this.computeStack.length
        const scratch = (this.posScratch[depth] ??= [])
        const kenv: KEnv = { host: this, sheetId: n.ss.id, pos: this.refPositions(n, scratch) }
        if (ordered) kenv.sum = (r1, c1, r2, c2, st) => this.bulkSum(n.ss, r1, c1, r2, c2, st, n)
        v = n.kernel(kenv)
      }
      if (v !== FALLBACK) result = v
      else {
        const ast = this.freshAst(n)
        const ctx = new Ctx(this, n.ss.id, row, col)
        result = ast ? finalizeResult(evalNode(ast, ctx), ctx) : ERR.NAME
      }
    } catch (e) {
      if (isErr(e)) result = e
      else {
        if (!(e instanceof RangeError)) console.error('formula evaluation failed', n.formula, e)
        result = ERR.CALC
      }
    }
    // Values in other workbooks are only known to Excel: keep the last one, #REF! if there is none.
    if (this.usedExternal) result = n.ss.sheet.getCell(row, col)?.value ?? ERR.REF
    this.usedExternal = prevX
    const waits = (this.asked !== null || n.online) && this.settleOnline(n)
    this.asked = prevA
    this.missing = prevM
    if (waits) result = waits
    this.computeStack.pop()
    this.computeVia.pop()
    const reads = this.trackedReads as Map<number, number> | null // (set by readCell during evaluation)
    const extent = this.trackedExtent
    // (a nested evaluation consulting an extent counts for its reader too: conservative)
    this.trackedExtent = prevE || extent
    this.tracked = prevT
    this.trackedReads = prevR
    this.trackedRow = prevRow
    this.trackedCol = prevCol
    n.computing = false
    n.dirty = false
    if (waits === true) return
    if ((reads !== null || n.groups !== null) && result instanceof Matrix && !n.arrayRange && (result.rows > 1 || result.cols > 1)) {
      // The result would spill onto a cell this evaluation read, or into one of its own open-ended
      // precedent ranges (whose extent its spill would change): a circular reference (Excel: 0).
      const mr = result.rows - 1
      const mc = result.cols - 1
      let circ = false
      if (reads !== null) {
        for (const [dc, dr] of reads) {
          if (dc <= mc && dr <= mr) {
            circ = true
            break
          }
        }
      }
      // Only when the evaluation consulted an extent: INDEX(E:G,4) never looks at E:G's end, so its
      // spill into E2 is decided by the cells it read (E4:G4), as for explicit ranges (rule 5).
      if (!circ && n.groups !== null && extent) circ = this.spillsIntoOpenPrecedent(n, row, col, row + mr, col + mc)
      if (circ) {
        result = 0
        n.circular = true
        this.circular.add(n)
        const r2 = n.row + mr
        const c2 = n.col + mc
        if (!n.circSpill || n.circSpill.r2 !== r2 || n.circSpill.c2 !== c2) {
          n.circSpill = { r2, c2 }
          this.circSpills.add(n)
          // formulas reading the intended area depend on this one: re-run them (mutual cycles)
          this.lateRects.push({ ss: n.ss, r1: n.row, c1: n.col, r2, c2 })
        }
      } else this.clearCircSpill(n)
    } else this.clearCircSpill(n)
    if ((this.dynCycle.size && this.dynCycle.delete(n)) || n.dynGen === this.calcGen) {
      result = 0
      n.circular = true
      this.circular.add(n)
    }
    // Only actual spills create dependencies: an anchor that does not spill (circular, blocked)
    // contributes no cells, so a result covering its intended area is not circular through it.
    this.write(n, result)
  }

  /**
   * Engine semantics 2: an open-ended range (A:A, 1:1, A2:A1048576) ends at the last used cell in
   * its own columns / rows, spilled values included, so a spill landing inside one of the
   * formula's own open-ended precedents would feed its own size: a real circular reference
   * (explicit ranges are decided by the cells actually read, rule 5).
   */
  private spillsIntoOpenPrecedent(n: FNode, r1: number, c1: number, r2: number, c2: number): boolean {
    const gs = n.groups!
    for (let i = 0; i < gs.length; i += 2) {
      if (gs[i] !== n.ss) continue
      const rg = gs[i + 1] as RangeGroup<FNode>
      const a1 = rg.r1
      if (a1 < 0) continue
      const a2 = rg.r2
      const b1 = rg.c1
      const b2 = rg.c2
      if (a2 < MAX_ROWS - 1 && b2 < MAX_COLS - 1) continue // explicit
      const x1 = Math.max(a1, r1)
      const x2 = Math.min(a2, r2)
      const y1 = Math.max(b1, c1)
      const y2 = Math.min(b2, c2)
      if (x1 > x2 || y1 > y2) continue
      // (the anchor itself only: a direct self-reference, handled as a static cycle)
      if (x1 === x2 && y1 === y2 && x1 === r1 && y1 === c1) continue
      return true
    }
    return false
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
    // Recompute every member inside this detection window, including members a dynamic reader
    // (OFFSET / INDIRECT) already evaluated on demand: detection must not depend on that order.
    let early = false
    for (const n of nodes) {
      if (!n.dirty) early = true
      n.dirty = true
    }
    const lateRects0 = this.lateRects.length
    for (const n of nodes) if (n.dirty) this.compute(n)
    if (!this.circularHit) {
      // A member spills now (e.g. an anchor zeroed earlier on a cycle through its spill, which
      // spills again for this window): the members read its spill only from here on, so they run
      // once more. The cycle is then decided by the cells actually read, as for every spill, and
      // the stored state does not depend on which member ran first (incremental == rebuild).
      let spills = false
      for (const n of nodes) if (n.spill && !n.arrayRange) spills = true
      if (spills) {
        for (const n of nodes) n.dirty = true
        for (const n of nodes) if (n.dirty) this.compute(n)
      }
    }
    const zero: FNode[] | null = this.circularHit ? nodes : null
    if (zero) {
      let boxes: FNode[] | null = null
      for (const n of zero) {
        // Rule 8: the cycle runs through this anchor's actual spill. Zeroed, it no longer spills,
        // so its would-be box stays a graph edge (cycSpill): its readers stay on the cycle, and a
        // later recalculation of either side evaluates them together again (instead of the anchor
        // alone, which would spill and re-create the cycle on every round).
        const sp = n.spill
        if (sp && !n.arrayRange) {
          ;(boxes ??= []).push(n)
          n.cycSpill = { r2: sp.r2, c2: sp.c2 }
          this.cycSpills.add(n)
        }
        this.write(n, 0)
        n.circular = true
        this.circular.add(n)
      }
      // the transient spills of this window are gone: their growth is not a change to propagate
      if (boxes && this.lateRects.length > lateRects0) {
        const kept = this.lateRects.slice(0, lateRects0)
        for (let i = lateRects0; i < this.lateRects.length; i++) {
          const r = this.lateRects[i]
          let inside = false
          for (const b of boxes) {
            const box = b.cycSpill!
            if (r.ss === b.ss && r.r1 >= b.row && r.c1 >= b.col && r.r2 <= box.r2 && r.c2 <= box.c2) inside = true
          }
          if (!inside) kept.push(r)
        }
        this.lateRects = kept
      }
      // Readers that saw the members before they were zeroed (computed on demand by a dynamic
      // reference, out of order) read them again: volatile readers and already computed dependents.
      if (early) for (const v of this.volatile) this.lateSeeds.push(v)
      const members = new Set<Vertex>(nodes)
      for (const n of zero) {
        for (const w of this.neighbors(n)) {
          if (w instanceof FNode) {
            if (!members.has(w) && !w.dirty && !w.removed) this.lateSeeds.push(w)
          } else if (w instanceof RangeGroup && !members.has(w)) {
            for (const d of w.deps) if (d instanceof FNode && !nodes.includes(d) && !d.dirty && !d.removed) this.lateSeeds.push(d)
          }
        }
      }
    }
    this.circularHit = saved
  }

  private clearCircSpill(n: FNode): void {
    if (n.circSpill) {
      n.circSpill = null
      this.circSpills.delete(n)
    }
  }

  /** Whether the rectangle (on sheet ss) contains one of c's static precedents. */
  private coversPrecedent(ss: SheetState, r1: number, c1: number, r2: number, c2: number, c: FNode): boolean {
    const cd = c.cellDeps
    if (cd) {
      for (let i = 0; i < cd.length; i += 2) {
        if (cd[i] !== ss) continue
        const k = cd[i + 1] as number
        const r = ss.sheet.rows.pos(physRow(k))
        const col = ss.sheet.cols.pos(physCol(k))
        if (r >= r1 && r <= r2 && col >= c1 && col <= c2) return true
      }
    }
    const gs = c.groups
    if (gs) {
      for (let i = 0; i < gs.length; i += 2) {
        if (gs[i] !== ss) continue
        const g = gs[i + 1] as RangeGroup<FNode>
        if (g.intersects(r1, c1, r2, c2)) return true
      }
    }
    return false
  }

  // ----- answers from the web (core/online) -----------------------------------

  /** A function asks for something on the web. */
  answer(key: OnlineKey): OnlineAnswer | undefined {
    const a = this.workbook.online.answers.get(key)
    if (this.computeStack.length || this.asked) {
      ;(this.asked ??= new Set()).add(key)
      this.missing = Math.max(this.missing, !a ? 2 : 'blocked' in a ? 1 : 0)
    }
    return a
  }

  /**
   * A formula that reads the web was evaluated. While an answer is missing it keeps the value it
   * had for the same addresses (true: leave the cell alone), else it shows that it waits, or that
   * the user has not allowed it.
   */
  private settleOnline(n: FNode): boolean | ErrorValue {
    const keys = this.asked ? [...this.asked].sort().join('\n') : ''
    const before = this.askedBy.get(n)
    this.askedBy.set(n, keys)
    if (this.asked) this.onlineNodes.add(n)
    if (!this.missing) return false
    if (this.missing === 2) this.workbook.online.want([...this.asked!].filter((k) => !this.workbook.online.answers.has(k)))
    const v = this.cellValue(n)
    const waited = isErr(v) && (v.code === '#BUSY!' || v.code === '#BLOCKED!' || v.code === '#GETTING_DATA')
    if (v !== null && !waited && (before === undefined || before === keys)) return true
    return this.missing === 2 ? ERR.BUSY : ERR.BLOCKED
  }

  /** The cells that read addresses, also those whose value came with the file and was not calculated. */
  onlineCells(): { keys: OnlineKey[]; value: CellValue }[] {
    const out: { keys: OnlineKey[]; value: CellValue }[] = []
    for (const n of this.onlineNodes) {
      if (n.removed || n.parked || n.row < 0) continue
      if (!this.askedBy.has(n)) {
        this.asked = new Set()
        try {
          const ast = this.freshAst(n)
          const ctx = new Ctx(this, n.ss.id, n.row, n.col)
          if (ast) finalizeResult(evalNode(ast, ctx), ctx)
        } catch { /* what it asked for before it failed counts */ }
        this.askedBy.set(n, [...this.asked].sort().join('\n'))
        this.asked = null
        this.missing = 0
      }
      const keys = this.askedBy.get(n)!
      if (keys) out.push({ keys: keys.split('\n'), value: this.cellValue(n) })
    }
    return out
  }

  /** Calculate the formulas that asked for these, and what depends on them. */
  recalculateAsking(keys: ReadonlySet<OnlineKey>): void {
    if (this.building) {
      void this.whenReady.then(() => this.recalculateAsking(keys))
      return
    }
    const seeds = [...this.onlineNodes].filter((n) => !n.removed && !n.parked && this.askedBy.get(n)?.split('\n').some((k) => keys.has(k)))
    if (!seeds.length) return
    this.workbook.beforeMutation()
    try {
      this.recalcFrom(seeds, [])
    } finally {
      this.flushValues()
    }
  }

  private cellValue(n: FNode): CellValue {
    return n.key < 0 ? null : n.ss.sheet.cells.peekRaw(n.row, n.col)?.value ?? null
  }

  // =========================================================================
  // Writing results / spills
  // =========================================================================

  private write(n: FNode, result: Scalar | Matrix): void {
    const row = n.row
    const col = n.col
    if (row < 0 || col < 0) return
    const cell = n.ss.sheet.cells.peekRaw(row, col)
    if (!cell || cell.formula === undefined) return
    if (this.rangeCache.size) {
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
    const v = result === null ? 0 : result
    if (!sameValue(cell.value, v)) {
      if (this.vc) this.noteValue(n.ss, n.key)
      n.ss.sheet.cells.noteWrite(n.key)
      if (this.groupSet.size) this.pushRect(n.ss, row, col, row, col)
    }
    cell.value = v
  }

  private writeSpill(n: FNode, cell: Cell, m: Matrix): void {
    const ar = n.row
    const ac = n.col
    const ss = n.ss
    const sheet = ss.sheet
    const cells = sheet.cells
    const r2 = ar + m.rows - 1
    const c2 = ac + m.cols - 1
    let blocked = r2 >= MAX_ROWS || c2 >= MAX_COLS
    /** Later spills (in sheet order) occupying the area: this one takes their cells. */
    let losers: Set<FNode> | null = null
    if (!blocked) {
      outer: for (let r = ar; r <= r2; r++) {
        for (let c = ac; c <= c2; c++) {
          if (r === ar && c === ac) continue
          const x = cells.peekRaw(r, c)
          if (x === undefined) continue
          if (x.spillParent !== undefined && x.formula === undefined) {
            const o = ss.spillOwner.get(ss.pk(r, c))
            if (o !== undefined && o !== n && !o.removed) {
              // Two spills want the same cells: the existing spill keeps them (Excel); in a full
              // rebuild without prior spills the anchor first in sheet order wins.
              const prior = this.orderRule ? this.priorOwner.get(ss.id)?.get(ss.pk(r, c)) : undefined
              const keep = prior !== undefined ? prior !== n.pk : o.row < ar || (o.row === ar && o.col < ac)
              if (!this.orderRule || keep) {
                blocked = true
                break outer
              }
              ;(losers ??= new Set()).add(o)
            }
          } else if (x.formula !== undefined || (x.value !== null && x.value !== '')) {
            blocked = true
            break outer
          }
        }
      }
      if (!blocked) {
        for (const mg of sheet.props.merges) {
          if (!(mg.end.row < ar || mg.start.row > r2 || mg.end.col < ac || mg.start.col > c2)) {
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
      if (!sameValue(cell.value, ERR.SPILL)) {
        if (this.vc) this.noteValue(ss, n.key)
        cells.noteWrite(n.key)
        // (group members reading the anchor are dirtied only by value writes: pushRect)
        if (this.groupSet.size) this.pushRect(ss, ar, ac, ar, ac)
      }
      cell.value = ERR.SPILL
      return
    }
    if (n.blockedArea) {
      n.blockedArea = null
      this.blocked.delete(n)
    }
    if (losers) for (const o of losers) this.displace(o)
    const old = n.spill
    if (old) {
      for (let r = ar; r <= old.r2; r++) {
        for (let c = ac; c <= old.c2; c++) {
          if (r <= r2 && c <= c2) continue
          this.release(n, r * MAX_COLS + c)
        }
      }
    }
    const anchor = (n.anchorObj ??= { row: ar, col: ac })
    anchor.row = ar
    anchor.col = ac
    // Cells it had before that the change emptied (an edit of their style writes them without a value).
    // A volatile formula calculated first may have made their readers read them empty: once more, then.
    let refilled: Rect | null = null
    const covered = (r: number, c: number): boolean => old !== null && this.volatile.size > 0 && r <= old.r2 && c <= old.c2
    const cols = m.cols
    for (let r = ar; r <= r2; r++) {
      for (let c = ac; c <= c2; c++) {
        const v = m.data[(r - ar) * cols + (c - ac)]
        const val = v === null ? 0 : v
        if (r === ar && c === ac) {
          if (!sameValue(cell.value, val)) {
            if (this.vc) this.noteValue(ss, n.key)
            cells.noteWrite(n.key)
          }
          cell.value = val
          continue
        }
        const k = r * MAX_COLS + c
        const x = cells.get(k)
        if (x === undefined) {
          if (covered(r, c)) refilled = around(refilled, ss, r, c)
          cells.set(k, { value: val, spillParent: anchor })
          ss.added(r, c)
          if (this.vc) this.noteValue(ss, k)
        } else {
          if (x.spillParent === undefined && covered(r, c)) refilled = around(refilled, ss, r, c)
          if (!sameValue(x.value, val) || x.spillParent === undefined) {
            if (this.vc) this.noteValue(ss, k)
            cells.noteWrite(k)
          }
          x.value = val
          x.spillParent = anchor
        }
        ss.spillOwner.set(ss.pk(r, c), n)
      }
    }
    n.spill = { r2, c2 }
    this.spillers.add(n)
    // (the released part of a shrinking spill changed too)
    if (this.groupSet.size) this.pushRect(ss, ar, ac, old ? Math.max(r2, old.r2) : r2, old ? Math.max(c2, old.c2) : c2)
    this.invalidate(ss.id, ar, ac, r2, c2)
    // dependents of newly covered cells were not ordered after this node: recalc them in a late round
    const prevR2 = old ? old.r2 : ar
    const prevC2 = old ? old.c2 : ac
    if (refilled) this.lateRects.push(refilled)
    if (r2 > prevR2) this.lateRects.push({ ss, r1: prevR2 + 1, c1: ac, r2, c2 })
    if (c2 > prevC2) this.lateRects.push({ ss, r1: ar, c1: prevC2 + 1, r2: Math.min(r2, prevR2), c2 })
  }

  /**
   * A spill that lost its cells to an earlier anchor: it becomes #SPILL! (blocked over its
   * current extent) and it and its dependents are recalculated in the next round.
   */
  private displace(o: FNode): void {
    const sp = o.spill
    if (!sp) return
    const ss = o.ss
    this.clearSpill(o)
    o.blockedArea = { r2: sp.r2, c2: sp.c2 }
    this.blocked.add(o)
    const cell = ss.sheet.cells.get(o.key)
    if (cell && cell.formula !== undefined) {
      if (this.vc) this.noteValue(ss, o.key)
      ss.sheet.cells.noteWrite(o.key)
      cell.value = ERR.SPILL
    }
    this.lateSeeds.push(o)
    this.lateRects.push({ ss, r1: o.row, c1: o.col, r2: sp.r2, c2: sp.c2 })
  }

  private release(n: FNode, k: number): void {
    const ss = n.ss
    const kr = Math.floor(k / MAX_COLS)
    const pk = ss.pk(kr, k - kr * MAX_COLS)
    if (ss.spillOwner.get(pk) === n) ss.spillOwner.delete(pk)
    else return
    const x = ss.sheet.cells.get(k)
    if (x && x.formula === undefined && x.spillParent !== undefined) {
      if (this.vc) this.noteValue(ss, k)
      if (x.styleId) {
        x.value = null
        delete x.spillParent
        ss.sheet.cells.noteWrite(k)
      } else {
        ss.sheet.cells.delete(k)
        const r0 = Math.floor(k / MAX_COLS)
        ss.removed(r0, k - r0 * MAX_COLS)
      }
    }
    // an anchor blocked over this cell may be able to spill now
    if (this.blocked.size) {
      const r = Math.floor(k / MAX_COLS)
      const c = k - r * MAX_COLS
      for (const b of this.blocked) {
        if (b !== n && b.ss === ss && b.blockedArea && r >= b.row && r <= b.blockedArea.r2 && c >= b.col && c <= b.blockedArea.c2) this.lateSeeds.push(b)
      }
    }
  }

  private clearSpill(n: FNode): void {
    const sp = n.spill
    if (!sp) return
    this.invalidate(n.ss.id, n.row, n.col, sp.r2, sp.c2)
    // the released cells become blank: group members reading them are dirtied only through pushRect
    if (this.groupSet.size) this.pushRect(n.ss, n.row, n.col, sp.r2, sp.c2)
    for (let r = n.row; r <= sp.r2; r++) {
      for (let c = n.col; c <= sp.c2; c++) {
        if (r === n.row && c === n.col) continue
        this.release(n, r * MAX_COLS + c)
      }
    }
    n.spill = null
    if (!n.arrayRange) this.spillers.delete(n)
  }

  /** Legacy (CSE) array formula: fill exactly the arrayRange. */
  private writeArray(n: FNode, cell: Cell, result: Scalar | Matrix): void {
    const ar = n.row
    const ac = n.col
    const rg = n.arrayRange!
    const r1 = Math.min(rg.start.row, rg.end.row)
    const r2 = Math.max(rg.start.row, rg.end.row)
    const c1 = Math.min(rg.start.col, rg.end.col)
    const c2 = Math.max(rg.start.col, rg.end.col)
    const m = result instanceof Matrix ? result : new Matrix(1, 1, [result])
    const ss = n.ss
    const cells = ss.sheet.cells
    const anchor = (n.anchorObj ??= { row: ar, col: ac })
    anchor.row = ar
    anchor.col = ac
    const old = n.spill
    // Cells it had before that the change emptied (an edit of their style writes them without a value).
    // A volatile formula calculated first may have made their readers read them empty: once more, then.
    let refilled: Rect | null = null
    const covered = (r: number, c: number): boolean => old !== null && this.volatile.size > 0 && r <= old.r2 && c <= old.c2
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const i = r - r1
        const j = c - c1
        const rr = m.rows === 1 ? 0 : i
        const cc = m.cols === 1 ? 0 : j
        const v = rr < m.rows && cc < m.cols ? m.data[rr * m.cols + cc] : ERR.NA
        const val = v === null ? 0 : v
        if (r === ar && c === ac) {
          if (!sameValue(cell.value, val)) {
            if (this.vc) this.noteValue(ss, n.key)
            cells.noteWrite(n.key)
          }
          cell.value = val
          continue
        }
        const k = r * MAX_COLS + c
        const x = cells.get(k)
        if (x === undefined) {
          if (covered(r, c)) refilled = around(refilled, ss, r, c)
          cells.set(k, { value: val, spillParent: anchor })
          ss.added(r, c)
          if (this.vc) this.noteValue(ss, k)
        } else {
          // a formula of its own in the box that is no longer a member of this array (written over
          // one member, seed 134): it keeps its own value, as a rebuild computes it
          if (x.formula !== undefined && !sameArrayRange(x.arrayRange, rg)) continue
          if ((x.formula === undefined ? x.spillParent === undefined : x.value === null) && covered(r, c)) refilled = around(refilled, ss, r, c)
          if (!sameValue(x.value, val) || x.spillParent === undefined) {
            if (this.vc) this.noteValue(ss, k)
            cells.noteWrite(k)
          }
          x.value = val
          if (x.formula === undefined) x.spillParent = anchor
        }
        ss.spillOwner.set(ss.pk(r, c), n)
      }
    }
    if (r1 === ar && c1 === ac) n.spill = { r2, c2 }
    this.spillers.add(n)
    // group members reading the array's cells (anchor included) are not graph dependents: mark them
    if (this.groupSet.size) this.pushRect(ss, r1, c1, r2, c2)
    this.invalidate(ss.id, r1, c1, r2, c2)
    // As writeSpill: readers of member cells the array did not cover before (the first evaluation
    // after a rebuild, or a box that grew) were not ordered after this node; recalc them in a late
    // round. Without this a rebuild could leave e.g. =ISBLANK(A9) over a member at its pre-write
    // value (long diff tier seeds 102704, 104901: incremental state != rebuild).
    const prevR2 = old ? old.r2 : ar
    const prevC2 = old ? old.c2 : ac
    if (refilled) this.lateRects.push(refilled)
    if (r2 > prevR2) this.lateRects.push({ ss, r1: prevR2 + 1, c1, r2, c2 })
    if (c2 > prevC2) this.lateRects.push({ ss, r1, c1: prevC2 + 1, r2: Math.min(r2, prevR2), c2 })
  }
}

/** `b` grown to hold a cell. */
const around = (b: Rect | null, ss: SheetState, r: number, c: number): Rect =>
  b ? { ss, r1: Math.min(b.r1, r), c1: Math.min(b.c1, c), r2: Math.max(b.r2, r), c2: Math.max(b.c2, c) } : { ss, r1: r, c1: c, r2: r, c2: c }

/** Same array box (either corner order). */
function sameArrayRange(a: RangeAddress | undefined, b: RangeAddress): boolean {
  if (!a) return false
  return (
    Math.min(a.start.row, a.end.row) === Math.min(b.start.row, b.end.row) &&
    Math.max(a.start.row, a.end.row) === Math.max(b.start.row, b.end.row) &&
    Math.min(a.start.col, a.end.col) === Math.min(b.start.col, b.end.col) &&
    Math.max(a.start.col, a.end.col) === Math.max(b.start.col, b.end.col)
  )
}

/** Indexes sorting (sheet run, key) ascending, or null when already in that order. */
function canonicalOrder(sheets: SheetState[], keys: number[]): Int32Array | null {
  let sorted = true
  for (let i = 1; i < keys.length; i++) {
    if (sheets[i] === sheets[i - 1] && keys[i] < keys[i - 1]) {
      sorted = false
      break
    }
  }
  if (sorted) return null
  const order = new Int32Array(keys.length)
  let start = 0
  for (let i = 0; i <= keys.length; i++) {
    if (i < keys.length && (i === 0 || sheets[i] === sheets[i - 1])) continue
    const seg: number[] = []
    for (let j = start; j < i; j++) seg.push(j)
    seg.sort((a, b) => keys[a] - keys[b])
    for (let j = 0; j < seg.length; j++) order[start + j] = seg[j]
    start = i
  }
  return order
}

/** Progress of a graph build: scanning cells, then creating formula nodes. */
export interface BuildProgress {
  phase: 'scan' | 'graph' | 'calc' | 'done'
  done: number
  total: number
}

interface BuildJob {
  cancelled: boolean
  queued: ChangeSet[]
  trust: boolean
}

/** Run soon, after pending input (macrotask; no 4 ms timer clamping where avoidable). */
function schedule(fn: () => void): void {
  const g = globalThis as { setImmediate?: (f: () => void) => void; MessageChannel?: typeof MessageChannel }
  if (g.setImmediate) g.setImmediate(fn)
  else if (g.MessageChannel) {
    const ch = new g.MessageChannel()
    const port = ch.port1 as unknown as { onmessage: (() => void) | null; close(): void }
    port.onmessage = () => {
      port.close()
      fn()
    }
    ch.port2.postMessage(null)
  } else setTimeout(fn, 0)
}

function sameValues(a: CellValue[] | null, b: CellValue[] | null): boolean {
  if (a === null || b === null || a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) if (!sameValue(a[i], b[i])) return false
  return true
}

function sameValue(a: CellValue, b: CellValue): boolean {
  return a === b || (isError(a) && isError(b) && sameError(a, b))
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

/** The reference text formula[s, e) is written the way formatRefInfo renders it (A1, $B$2, C3:D4). */
/** Whether the range reference text formula[s, e) names its end first (B1:A1, A2:A1, B:A, 2:1). */
function reversedRange(formula: string, s: number, e: number): boolean {
  const bang = formula.lastIndexOf('!', e)
  if (bang >= s) s = bang + 1
  const colon = formula.indexOf(':', s)
  if (colon < 0 || colon >= e) return false
  const part = (a: number, b: number): [number, number] => {
    let col = 0
    let row = 0
    for (let i = a; i < b; i++) {
      const c = formula.charCodeAt(i) | 32
      if (c >= 97 && c <= 122) col = col * 26 + (c - 96)
      else if (c >= 48 && c <= 57) row = row * 10 + (c - 48)
    }
    return [col, row]
  }
  const [c1, r1] = part(s, colon)
  const [c2, r2] = part(colon + 1, e)
  return (c1 > 0 && c2 > 0 && c1 > c2) || (r1 > 0 && r2 > 0 && r1 > r2)
}

function canonicalRef(formula: string, s: number, e: number): boolean {
  let digitStart = true
  for (let i = s; i < e; i++) {
    const c = formula.charCodeAt(i)
    if (c >= 97 && c <= 122) return false // lowercase letters
    if (c >= 48 && c <= 57) {
      if (digitStart && c === 48) return false // a leading zero in a row number
      digitStart = false
    } else digitStart = true
  }
  return true
}


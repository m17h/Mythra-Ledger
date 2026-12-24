import { MAX_COLS, MAX_ROWS, cellKey, keyToAddress, type CellAddress, type RangeAddress } from './address'
import { plainHeight } from './rowHeight'
import { Order } from './order'
import { errorFromText, errorText, type Cell, type CellValue, type Comment, type Hyperlink, type SheetProps } from './types'

export { Order, IdSpaceError } from './order'

export function defaultSheetProps(name: string): SheetProps {
  return {
    name,
    showGridlines: true,
    showHeaders: true,
    zoom: 1,
    defaultRowHeight: 20,
    defaultColWidth: 64,
    merges: [],
    conditionalFormats: [],
    dataValidations: [],
    tables: [],
    charts: [],
    images: [],
    rowGroups: [],
    colGroups: []
  }
}

// ---------------------------------------------------------------------------
// Physical keys
// ---------------------------------------------------------------------------

/**
 * Multiplier of physical cell keys: `physKey(rowId, colId) = rowId * PHYS_COLS + colId`.
 * Column ids stay below PHYS_COLS (2^22) and row ids below 2^31, so keys are exact doubles.
 */
export const PHYS_COLS = 4_194_304
/** Row ids live in Int32Arrays: they stay below 2^31 - 1. */
export const ROW_ID_CAP = 0x7fffffff
/** A fresh row / column order with its id capacity (rows: signed 32-bit; columns: the physKey radix). */
export const newRowOrder = (): Order => new Order(MAX_ROWS, ROW_ID_CAP)
export const newColOrder = (): Order => new Order(MAX_COLS, PHYS_COLS)
export const physKey = (rowId: number, colId: number): number => rowId * PHYS_COLS + colId

const MAX_KEY = MAX_ROWS * MAX_COLS
const CHUNK_BITS = 12
const CHUNK = 1 << CHUNK_BITS
const CHUNK_MASK = CHUNK - 1

// Value tags of BlockSnapshot / loadColumn (0 = no cell).
export const SNAP_NUM = 2
export const SNAP_STR = 3
export const SNAP_TRUE = 4
export const SNAP_FALSE = 5
/** No value (a style-only cell, or a formula whose cached result is empty). */
export const SNAP_NULL = 6
export const SNAP_ERR = 7
/** flags: the value is shown by a dynamic-array spill (not user data). */
export const SNAP_SPILLED = 1
/** flags: a legacy (CSE) array formula; its range is in `arrays`. */
export const SNAP_ARRAY = 2

/** Typed cells of one 4096-row band (see CellMap.snapshotBlock). */
export interface BlockSnapshot {
  block: number
  /** blockRevision(block) when the snapshot was taken. */
  revision: number
  keys: Int32Array
  tags: Uint8Array
  nums: Float64Array
  strings: string[]
  styles: Uint32Array
  formulas: (string | undefined)[]
  flags: Uint8Array
  /** Cell index -> range of a CSE array formula. */
  arrays: Map<number, RangeAddress>
}

/**
 * Source of formula text owned by the engine (see Workbook.setFormulaProvider). The store keeps
 * each formula cell's last text with the provider revision it was produced at, and asks again
 * when the revision moved: `text` gets the cell's LOGICAL cellKey.
 */
export interface FormulaProvider {
  revision(sheet: Sheet): number
  /** `raw` / `stamp`: the text the cell holds now and the revision it was stamped at (-1: never). */
  text(sheet: Sheet, key: number, raw?: string, stamp?: number): string | undefined
  textMany?(sheet: Sheet, keys: Iterable<number>, raws?: (string | undefined)[], stamps?: number[]): Map<number, string>
}

/** Interned strings of one sheet's typed cells (ids are stored in Chunk.nums). */
export class StringTable {
  readonly list: string[] = []
  private readonly ids = new Map<string, number>()
  /** @internal Replace the contents (CellMap.compactStrings renumbers ids densely). */
  reset(list: string[]): void {
    this.list.length = 0
    this.ids.clear()
    for (let i = 0; i < list.length; i++) {
      this.list.push(list[i])
      this.ids.set(list[i], i)
    }
  }
  id(s: string): number {
    let id = this.ids.get(s)
    if (id === undefined) {
      id = this.list.length
      this.list.push(s)
      this.ids.set(s, id)
    }
    return id
  }
}

/** Slot kinds of a Chunk (`tags`). 0 = empty. */
export const T_EMPTY = 0
/** A Cell object in `objs` (formulas, spills, errors, arrays — or a value cell handed out by `get`). */
export const T_OBJ = 1
/** Returned by CellMap.fastValue for a slot holding a Cell object. */
export const OBJ_SLOT: unique symbol = Symbol('obj')
export const T_NUM = 2
/** `nums[j]` is an id in the sheet's StringTable. */
export const T_STR = 3
export const T_TRUE = 4
export const T_FALSE = 5
/** value null (a style-only cell). */
export const T_NULL = 6
/** All slot kinds in one object (for modules that copy them into local constants). */
export const SLOT_KINDS = { T_EMPTY, T_OBJ, T_NUM, T_STR, T_TRUE, T_FALSE, T_NULL } as const

/** A cell that can be stored typed: only a primitive value and a style id. */
const typedKind = (cell: Cell): number => {
  if (cell.formula !== undefined || cell.spillParent !== undefined || cell.arrayRange !== undefined) return T_OBJ
  const s = cell.styleId
  if (s !== undefined && !(s >= 0 && s <= 0x7fffffff && s === Math.floor(s))) return T_OBJ
  const v = cell.value
  if (typeof v === 'number') return T_NUM
  if (typeof v === 'string') return T_STR
  if (v === true) return T_TRUE
  if (v === false) return T_FALSE
  if (v === null) return T_NULL
  return T_OBJ
}

/**
 * 4096 row-id slots of one column: a type tag per slot, typed values (numbers, booleans, string
 * ids), style ids, and Cell objects only where needed. Plain value cells cost 9-13 bytes instead
 * of an object.
 */
class Chunk {
  readonly tags = new Uint8Array(CHUNK)
  nums: Float64Array | null = null
  styles: Int32Array | null = null
  objs: (Cell | undefined)[] | null = null
  /** Formula provider revision each object slot's formula text was produced at (lazy). */
  stamps: Float64Array | null = null
  n = 0
  constructor(
    /** The table its T_STR ids index (CellMap.compactStrings / restore move live chunks to the current one). */
    public strings: StringTable,
    readonly owner: CellMap | null = null,
    readonly cid = 0,
    readonly ci = 0
  ) {}

  /** Value of slot j (without materializing a cell). */
  value(j: number): CellValue {
    switch (this.tags[j]) {
      case T_NUM:
        return this.nums![j]
      case T_STR:
        return this.strings.list[this.nums![j]]
      case T_TRUE:
        return true
      case T_FALSE:
        return false
      case T_OBJ:
        return this.objs![j]!.value
      default:
        return null
    }
  }

  styleId(j: number): number {
    const t = this.tags[j]
    if (t === T_OBJ) return this.objs![j]!.styleId ?? 0
    return t !== T_EMPTY && this.styles !== null ? this.styles[j] : 0
  }

  /** A snapshot of slot j: the stored object, or a fresh object for a typed slot. Do not mutate. */
  peek(j: number): Cell | undefined {
    const t = this.tags[j]
    if (t === T_EMPTY) return undefined
    if (t === T_OBJ) {
      const o = this.objs![j]!
      if (o.formula !== undefined && this.owner !== null && this.owner.formulaProvider !== null) this.owner.freshen(this, j, o)
      return o
    }
    const cell: Cell = { value: this.value(j) }
    const s = this.styles !== null ? this.styles[j] : 0
    if (s) cell.styleId = s
    return cell
  }

  /** The cell object at slot j, made permanent (callers may hold and mutate it). */
  cell(j: number): Cell | undefined {
    const t = this.tags[j]
    if (t === T_EMPTY) return undefined
    if (t === T_OBJ) return this.peek(j)
    const cell = this.peek(j)!
    ;(this.objs ??= new Array<Cell | undefined>(CHUNK).fill(undefined))[j] = cell
    this.tags[j] = T_OBJ
    return cell
  }

  /** Store a cell; returns true when the slot was empty. */
  set(j: number, cell: Cell): boolean {
    const fresh = this.tags[j] === T_EMPTY
    if (!fresh) this.n--
    // Writing back the object already stored here (a cell someone got from get and changed) keeps
    // it an object: holders keep its identity and their later mutations still reach the sheet.
    // (No registry of handed-out objects: a WeakSet of millions of cells makes every GC crawl.)
    const kind = this.tags[j] === T_OBJ && this.objs![j] === cell ? T_OBJ : typedKind(cell)
    if (kind === T_OBJ) {
      ;(this.objs ??= new Array<Cell | undefined>(CHUNK).fill(undefined))[j] = cell
      // Text written now is current for the provider's present revision.
      if (cell.formula !== undefined && this.owner !== null && this.owner.formulaProvider !== null) this.owner.stampNow(this, j)
    } else {
      if (this.objs !== null) this.objs[j] = undefined
      if (kind === T_NUM) (this.nums ??= new Float64Array(CHUNK))[j] = cell.value as number
      else if (kind === T_STR) (this.nums ??= new Float64Array(CHUNK))[j] = this.strings.id(cell.value as string)
      const s = cell.styleId ?? 0
      if (s || this.styles !== null) (this.styles ??= new Int32Array(CHUNK))[j] = s
    }
    this.tags[j] = kind
    this.n++
    return fresh
  }

  /**
   * Store raw slot data: a typed slot (tag T_NUM..T_NULL, `num` = number or string id, `style`) or
   * an object (tag T_OBJ, `obj`; formula text is stamped as current). Returns true when the slot
   * was empty.
   */
  setRaw(j: number, tag: number, num: number, style: number, obj: Cell | undefined): boolean {
    const fresh = this.tags[j] === T_EMPTY
    if (!fresh) this.n--
    if (tag === T_OBJ) {
      ;(this.objs ??= new Array<Cell | undefined>(CHUNK).fill(undefined))[j] = obj
      if (obj!.formula !== undefined && this.owner !== null && this.owner.formulaProvider !== null) this.owner.stampNow(this, j)
    } else {
      if (this.objs !== null) this.objs[j] = undefined
      if (tag === T_NUM || tag === T_STR) (this.nums ??= new Float64Array(CHUNK))[j] = num
      if (style || this.styles !== null) (this.styles ??= new Int32Array(CHUNK))[j] = style
    }
    this.tags[j] = tag
    this.n++
    return fresh
  }

  /** Empty slot j; returns its last contents (a snapshot for typed slots). */
  clear(j: number): Cell | undefined {
    if (this.tags[j] === T_EMPTY) return undefined
    const cell = this.peek(j)
    if (this.tags[j] === T_OBJ) this.objs![j] = undefined
    this.tags[j] = T_EMPTY
    this.n--
    return cell
  }
}

/** One column's cells, stored by row id in 4096-row chunks. */
class Column {
  chunks: (Chunk | undefined)[] = []
  n = 0
  /** Taken out by a column delete and held by its undo entry (see CellMap.compactStrings). */
  detached = false
}

/** Cells taken out of the store by a row delete (parallel arrays), kept by the undo entry. */
interface TakenRows {
  kind: 'rows'
  rids: number[]
  cids: number[]
  cells: Cell[]
}
/** Whole columns detached by a column delete, kept by the undo entry. */
interface TakenCols {
  kind: 'cols'
  cids: number[]
  cols: Column[]
}

/**
 * Cell storage. Physically, cells live in columns indexed by column id, each split into chunks of
 * 4096 row ids, so a structural edit never moves a cell: only the sheet's row/column `Order`
 * changes. This class is ALSO the compatibility view `sheet.cells`: a Map keyed by the LOGICAL
 * `cellKey(row, col)`, translated through the orders on every access.
 *
 * Tracks its bounding box incrementally (with per-row and per-column counts), so `bounds()` never
 * scans the cells: deleting an edge cell or line only narrows the box by walking empty lines.
 *
 * Iteration order is logical row-major (see entries()).
 */
export class CellMap implements Map<number, Cell> {
  readonly rows: Order
  readonly cols: Order
  /** Columns by column id. */
  private store: (Column | undefined)[] = []
  /**
   * Strings of typed cells. Replaced (never reset in place) by compactStrings: chunks of columns
   * detached into undo history keep the table they were written with, so their ids stay valid
   * without the sheet tracking them; restore re-interns them into the current table.
   */
  strings = new StringTable()
  /** Engine-owned formula text (set through Workbook.setFormulaProvider), and the sheet to pass it. */
  formulaProvider: FormulaProvider | null = null
  formulaSheet: Sheet | null = null

  /**
   * @internal Install (or remove) the formula provider. Stamps are revisions of ONE provider: when
   * it is replaced, every stamp is forgotten (-1 = never stamped), so a new provider whose revision
   * numbers happen to match an old stamp never trusts text it did not produce.
   */
  setProvider(p: FormulaProvider | null, sheet: Sheet | null): void {
    if (p !== this.formulaProvider) {
      for (const col of this.store) if (col !== undefined) for (const chunk of col.chunks) if (chunk !== undefined) chunk.stamps = null
      this.provSeen = NaN
    }
    this.formulaProvider = p
    this.formulaSheet = p ? sheet : null
  }

  /** @internal Bring the formula text of an object slot up to the provider's revision. */
  freshen(chunk: Chunk, j: number, cell: Cell): void {
    const p = this.formulaProvider!
    const rev = p.revision(this.formulaSheet!)
    const stamps = (chunk.stamps ??= new Float64Array(CHUNK).fill(-1))
    if (stamps[j] === rev) return
    const row = this.rows.pos((chunk.ci << CHUNK_BITS) + j)
    const col = this.cols.pos(chunk.cid)
    if (row < 0 || col < 0) return
    const text = p.text(this.formulaSheet!, row * MAX_COLS + col, cell.formula, stamps[j])
    if (text !== undefined) cell.formula = text
    stamps[j] = rev
  }

  /** @internal Mark an object slot's formula text as current. */
  stampNow(chunk: Chunk, j: number): void {
    ;(chunk.stamps ??= new Float64Array(CHUNK).fill(-1))[j] = this.formulaProvider!.revision(this.formulaSheet!)
  }

  /** @internal Refresh many stale formula slots with one textMany call (bulk readers). */
  private freshenBatch(slots: [Chunk, number, Cell, number][]): void {
    const p = this.formulaProvider
    if (p === null || !p.textMany || !slots.length) return
    const rev = p.revision(this.formulaSheet!)
    const stale = slots.filter(([chunk, j]) => (chunk.stamps ??= new Float64Array(CHUNK).fill(-1))[j] !== rev)
    if (!stale.length) return
    const texts = p.textMany(
      this.formulaSheet!,
      stale.map((x) => x[3]),
      stale.map((x) => x[2].formula),
      stale.map(([chunk, j]) => chunk.stamps![j])
    )
    for (const [chunk, j, cell, key] of stale) {
      const t = texts.get(key)
      if (t !== undefined) cell.formula = t
      chunk.stamps![j] = rev
    }
  }
  private n = 0
  /** Cells per row id. */
  private rowCnt = new Int32Array(0)
  // Logical bounding box. A "loose" edge is a valid limit (no cell beyond it) but may not be tight.
  private minR = 0
  private maxR = -1
  private minC = 0
  private maxC = -1
  private looseMinR = false
  private looseMaxR = false
  private looseMinC = false
  private looseMaxC = false

  constructor(rows: Order = newRowOrder(), cols: Order = newColOrder()) {
    this.rows = rows
    this.cols = cols
  }

  get size(): number {
    return this.n
  }

  get [Symbol.toStringTag](): string {
    return 'CellMap'
  }

  // ----- physical access (row id, column id) ---------------------------------

  /** Cell at physical (row id, column id). */
  getById(rid: number, cid: number): Cell | undefined {
    const col = this.store[cid]
    if (col === undefined) return undefined
    const chunk = col.chunks[rid >> CHUNK_BITS]
    return chunk === undefined ? undefined : chunk.cell(rid & CHUNK_MASK)
  }

  /** Store a cell at physical (row id, column id); both lines must be on the sheet. */
  setById(rid: number, cid: number, cell: Cell): void {
    const row = this.rows.pos(rid)
    const col = this.cols.pos(cid)
    if (row < 0 || col < 0) throw new RangeError(`setById: line ${row < 0 ? 'row ' + rid : 'col ' + cid} is not on the sheet`)
    if (this.put(rid, cid, cell)) this.grow(row, col)
  }

  deleteById(rid: number, cid: number): boolean {
    if (!this.take(rid, cid)) return false
    this.shrinkAt(this.rows.pos(rid), this.cols.pos(cid))
    return true
  }

  /** @internal Visit every cell stored as an object (formulas, spills, errors, promoted cells), any order. */
  forEachObject(fn: (cell: Cell) => void): void {
    for (const col of this.store) {
      if (col === undefined) continue
      for (const chunk of col.chunks) {
        if (chunk === undefined || chunk.objs === null) continue
        for (let j = 0; j < CHUNK; j++) if (chunk.tags[j] === T_OBJ) fn(chunk.objs[j]!)
      }
    }
  }

  /** Number of cells stored in the column with id `cid`. */
  columnSizeById(cid: number): number {
    return this.store[cid]?.n ?? 0
  }

  /** Number of cells stored in the row with id `rid`. */
  rowSizeById(rid: number): number {
    return rid < this.rowCnt.length ? this.rowCnt[rid] : 0
  }

  // ----- string table reclamation -------------------------------------------

  /** Compact the string table once it grows past this many entries. */
  private strLimit = 65_536
  /**
   * Drop strings no stored cell uses any more: overwritten text otherwise stays in the table for
   * the life of the sheet. The ids used by the sheet's columns are renumbered densely into a NEW
   * table and rewritten in place. The old table is left as it was: columns detached into undo
   * history (takeCols) still index it through their chunks, and restore re-interns them. (The
   * sheet keeps no list of detached columns: a WeakRef registry pinned every detached column,
   * with its sheet and workbook, until the end of the current macrotask, which a long synchronous
   * job or a microtask chain never reaches.) Taken ROWS are Cell objects holding the text itself,
   * so they need nothing. Amortized: runs again only after the table has at least doubled (and
   * grown by a quarter of the cell count).
   */
  compactStrings(): void {
    const table = new StringTable()
    for (const col of this.store) {
      if (col === undefined) continue
      for (const chunk of col.chunks) if (chunk !== undefined) this.reintern(chunk, table)
    }
    this.strings = table
    this.strLimit = 2 * table.list.length + Math.max(65_536, this.n >> 2)
  }

  /** Move a chunk's T_STR ids from the table it indexes to `table` (ids rewritten in place). */
  private reintern(chunk: Chunk, table: StringTable): void {
    const from = chunk.strings
    if (from === table) return
    chunk.strings = table
    const nums = chunk.nums
    if (nums === null) return
    const tags = chunk.tags
    const list = from.list
    for (let j = 0; j < CHUNK; j++) if (tags[j] === T_STR) nums[j] = table.id(list[nums[j]])
  }

  // ----- legacy (CSE) array ranges ---------------------------------------------

  /**
   * Every stored cell with an `arrayRange`, with its physical slot and the line ids of its range's
   * corners, captured when it was stored. `arrayRange` itself stays a plain logical RangeAddress
   * (what every reader sees); after each band edit and its undo / redo (Sheet.insertLines /
   * removeLines) syncArrayRanges re-derives it from these ids, so the range moves with its cells
   * and comes back exactly. Entries whose slot no longer holds the cell are dropped lazily; cells
   * put back by an undo are stored again (put / restore) and so re-registered.
   */
  private readonly arrayCells = new Map<Cell, { rid: number; cid: number; r1: number; c1: number; r2: number; c2: number }>()

  private noteArrayCell(rid: number, cid: number, cell: Cell): void {
    const ar = cell.arrayRange!
    const inRows = (r: number) => r >= 0 && r < MAX_ROWS && r === Math.floor(r)
    const inCols = (c: number) => c >= 0 && c < MAX_COLS && c === Math.floor(c)
    if (!inRows(ar.start.row) || !inRows(ar.end.row) || !inCols(ar.start.col) || !inCols(ar.end.col)) return void this.arrayCells.delete(cell)
    this.arrayCells.set(cell, {
      rid,
      cid,
      r1: this.rows.id(ar.start.row),
      c1: this.cols.id(ar.start.col),
      r2: this.rows.id(ar.end.row),
      c2: this.cols.id(ar.end.col)
    })
  }

  /** The object stored at (rid, cid), without promoting a typed slot. */
  private objAt(rid: number, cid: number): Cell | undefined {
    const chunk = this.store[cid]?.chunks[rid >> CHUNK_BITS]
    if (chunk === undefined) return undefined
    const j = rid & CHUNK_MASK
    return chunk.tags[j] === T_OBJ ? chunk.objs![j] : undefined
  }

  /**
   * @internal Re-derive the `arrayRange` of every stored CSE cell from its corner line ids (after
   * a line order change). A changed range is replaced by a new object, never mutated in place
   * (history snapshots may share the old one). A range with a corner line off the sheet (only a
   * raw band primitive can cut an array; commands refuse) is left as it is.
   */
  syncArrayRanges(): void {
    if (this.arrayCells.size === 0) return
    const rows = this.rows
    const cols = this.cols
    for (const [cell, e] of this.arrayCells) {
      const ar = cell.arrayRange
      if (ar === undefined || this.objAt(e.rid, e.cid) !== cell) {
        this.arrayCells.delete(cell)
        continue
      }
      const r1 = rows.pos(e.r1), c1 = cols.pos(e.c1), r2 = rows.pos(e.r2), c2 = cols.pos(e.c2)
      if (r1 < 0 || c1 < 0 || r2 < 0 || c2 < 0) continue
      if (ar.start.row !== r1 || ar.start.col !== c1 || ar.end.row !== r2 || ar.end.col !== c2)
        cell.arrayRange = { start: { row: r1, col: c1 }, end: { row: r2, col: c2 } }
    }
  }

  /** The distinct `arrayRange`s of the CSE cells on the sheet (logical coordinates), any order. */
  arrayRanges(): RangeAddress[] {
    const out: RangeAddress[] = []
    const seen = new Set<string>()
    for (const [cell, e] of this.arrayCells) {
      const ar = cell.arrayRange
      if (ar === undefined || this.objAt(e.rid, e.cid) !== cell) {
        this.arrayCells.delete(cell)
        continue
      }
      if (this.rows.pos(e.rid) < 0 || this.cols.pos(e.cid) < 0) continue
      const k = `${ar.start.row},${ar.start.col},${ar.end.row},${ar.end.col}`
      if (!seen.has(k)) seen.add(k), out.push(ar)
    }
    return out
  }

  /** Returns true when a new slot was filled (not a replacement). Does not touch the bounds. */
  private put(rid: number, cid: number, cell: Cell): boolean {
    let col = this.store[cid]
    if (col === undefined) {
      col = new Column()
      this.store[cid] = col
    }
    const ci = rid >> CHUNK_BITS
    let chunk = col.chunks[ci]
    if (chunk === undefined) {
      chunk = new Chunk(this.strings, this, cid, ci)
      col.chunks[ci] = chunk
    }
    if (this.strings.list.length > this.strLimit && typeof cell.value === 'string') this.compactStrings()
    const fresh = chunk.set(rid & CHUNK_MASK, cell)
    if (cell.arrayRange !== undefined) this.noteArrayCell(rid, cid, cell)
    this.touchRow(this.rows.pos(rid))
    if (fresh) {
      col.n++
      this.n++
      if (rid >= this.rowCnt.length) {
        const grown = new Int32Array(Math.max(rid + 1, Math.min(this.rows.idLimit, Math.ceil(this.rowCnt.length * 1.5) + CHUNK)))
        grown.set(this.rowCnt)
        this.rowCnt = grown
      }
      this.rowCnt[rid]++
    }
    return fresh
  }

  /** Remove and return the cell at (rid, cid). Does not touch the bounds. */
  private take(rid: number, cid: number): Cell | undefined {
    const col = this.store[cid]
    if (col === undefined) return undefined
    const ci = rid >> CHUNK_BITS
    const chunk = col.chunks[ci]
    if (chunk === undefined) return undefined
    const cell = chunk.clear(rid & CHUNK_MASK)
    if (cell === undefined) return undefined
    this.touchRow(this.rows.pos(rid))
    if (chunk.n === 0) col.chunks[ci] = undefined
    if (--col.n === 0) this.store[cid] = undefined
    this.n--
    this.rowCnt[rid]--
    return cell
  }

  // ----- Map facade (logical keys) -------------------------------------------

  get(key: number): Cell | undefined {
    if (!(key >= 0 && key < MAX_KEY)) return undefined
    const row = Math.floor(key / MAX_COLS)
    const col = this.store[this.cols.id(key - row * MAX_COLS)]
    if (col === undefined) return undefined
    const rid = this.rows.id(row)
    const chunk = col.chunks[rid >> CHUNK_BITS]
    return chunk === undefined ? undefined : chunk.cell(rid & CHUNK_MASK)
  }

  has(key: number): boolean {
    return this.slot(key) !== undefined
  }

  /** Chunk and slot index of a logical key, or undefined when that slot is empty. */
  private slot(key: number): [Chunk, number] | undefined {
    if (!(key >= 0 && key < MAX_KEY)) return undefined
    const row = Math.floor(key / MAX_COLS)
    const col = this.store[this.cols.id(key - row * MAX_COLS)]
    if (col === undefined) return undefined
    const rid = this.rows.id(row)
    const chunk = col.chunks[rid >> CHUNK_BITS]
    if (chunk === undefined) return undefined
    const j = rid & CHUNK_MASK
    return chunk.tags[j] === T_EMPTY ? undefined : [chunk, j]
  }

  /**
   * Read-only view of the cell at a logical key: the stored object for formula / spill / error
   * cells, a fresh snapshot for typed value cells. Unlike get(), it never turns a typed cell into
   * an object — use it for reads (engine, renderer, stats); never mutate the result.
   */
  peek(key: number): Cell | undefined {
    const at = this.slot(key)
    return at === undefined ? undefined : at[0].peek(at[1])
  }

  /** Value at logical (row, col) without materializing a cell (null when empty). */
  valueAt(row: number, col: number): CellValue {
    if (!(row >= 0 && row < MAX_ROWS && col >= 0 && col < MAX_COLS)) return null
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return null
    const rid = this.rows.id(row)
    const chunk = column.chunks[rid >> CHUNK_BITS]
    return chunk === undefined ? null : chunk.value(rid & CHUNK_MASK)
  }

  /**
   * @internal Engine fast path: the value at logical (row, col) when the slot is typed or empty
   * (no allocation), or OBJ_SLOT when it holds a Cell object (read it with peek).
   */
  fastValue(row: number, col: number): CellValue | typeof OBJ_SLOT {
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return null
    const rid = this.rows.id(row)
    const chunk = column.chunks[rid >> CHUNK_BITS]
    if (chunk === undefined) return null
    const j = rid & CHUNK_MASK
    return chunk.tags[j] === T_OBJ ? OBJ_SLOT : chunk.value(j)
  }

  /**
   * @internal Engine bulk read of logical rows [r1, r2] of column `col` into index (row - r1):
   * kinds[i] = 0 blank, 1 number (nums[i]), 2 anything else (others[i]: text, boolean, error, or a
   * non-number formula / spill result). Formula and spill cells report their stored value.
   */
  readColumn(col: number, r1: number, r2: number, nums: Float64Array, kinds: Uint8Array, others: CellValue[]): void {
    const n = r2 - r1 + 1
    kinds.fill(0, 0, n)
    if (col < 0 || col >= MAX_COLS) return
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return
    const rows = this.rows
    const ident = rows.isIdentity
    const chunks = column.chunks
    for (let i = 0; i < n; i++) {
      const r = r1 + i
      if (r < 0 || r >= MAX_ROWS) continue
      const rid = ident ? r : rows.id(r)
      const chunk = chunks[rid >> CHUNK_BITS]
      if (chunk === undefined) {
        if (ident) i += CHUNK - 1 - (rid & CHUNK_MASK) // skip the rest of an absent chunk
        continue
      }
      const j = rid & CHUNK_MASK
      const t = chunk.tags[j]
      if (t === T_NUM) {
        nums[i] = chunk.nums![j]
        kinds[i] = 1
      } else if (t === T_OBJ) {
        const v = chunk.objs![j]!.value
        if (typeof v === 'number') {
          nums[i] = v
          kinds[i] = 1
        } else if (v !== null) {
          others[i] = v
          kinds[i] = 2
        }
      } else if (t !== T_EMPTY && t !== T_NULL) {
        others[i] = chunk.value(j)
        kinds[i] = 2
      }
    }
  }

  /** @internal The Cell objects stored at logical rows [r1, r2] of `col` (undefined: typed / empty). */
  objectsInColumn(col: number, r1: number, r2: number, out: (Cell | undefined)[]): void {
    const column = this.store[this.cols.id(col)]
    const rows = this.rows
    for (let i = 0; i <= r2 - r1; i++) {
      out[i] = undefined
      if (column === undefined) continue
      const rid = rows.id(r1 + i)
      const chunk = column.chunks[rid >> CHUNK_BITS]
      if (chunk === undefined) continue
      const j = rid & CHUNK_MASK
      if (chunk.tags[j] === T_OBJ) out[i] = chunk.objs![j]
    }
  }

  /** @internal noteWrite for logical rows [r1, r2] (any column). */
  noteWriteRows(r1: number, r2: number): void {
    for (let b = r1 >> CHUNK_BITS; b <= r2 >> CHUNK_BITS; b++) this.touchRow(Math.max(r1, b << CHUNK_BITS))
  }

  /**
   * @internal Engine fast path: like peek(cellKey(row, col)), but never refreshes formula text
   * (the engine reads values; formula cells are always stored as stable objects).
   */
  peekRaw(row: number, col: number): Cell | undefined {
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return undefined
    const rid = this.rows.id(row)
    const chunk = column.chunks[rid >> CHUNK_BITS]
    if (chunk === undefined) return undefined
    const j = rid & CHUNK_MASK
    return chunk.tags[j] === T_OBJ ? chunk.objs![j] : chunk.peek(j)
  }

  /** `getCell(row, col)?.styleId` without materializing the cell (undefined when empty or unstyled). */
  styleIdOf(row: number, col: number): number | undefined {
    const at = this.slot(row * MAX_COLS + col)
    if (at === undefined) return undefined
    const [chunk, j] = at
    // 0 means "no own style" in both kinds of slot (an explicit default is the positive sentinel id).
    if (chunk.tags[j] === T_OBJ) return chunk.objs![j]!.styleId || undefined
    return chunk.styles !== null && chunk.styles[j] ? chunk.styles[j] : undefined
  }

  /**
   * Store a computed value into the existing cell at a logical key (formula result, spilled value),
   * keeping everything else, and record the write for blockRevision. Returns false when there is no
   * cell. Prefer this to mutating a cell object: direct mutation is not seen by blockRevision.
   */
  writeValue(key: number, value: CellValue): boolean {
    const at = this.slot(key)
    if (at === undefined) return false
    const [chunk, j] = at
    if (chunk.tags[j] === T_OBJ) chunk.objs![j]!.value = value
    else {
      const cell = chunk.peek(j)!
      cell.value = value
      chunk.set(j, cell)
    }
    this.noteWrite(key)
    return true
  }

  // ----- write revisions (incremental save) ------------------------------------

  /** Revision of each 4096-row logical band, bumped by every write in it. */
  private readonly bandRev = new Float64Array(MAX_ROWS >> CHUNK_BITS)
  private rev = 0
  /**
   * Formula text is re-rendered by the provider when its revision moves (structural edits on ANY
   * sheet, the engine's text epoch), without a write to the band. So when the provider revision
   * moved since we last looked, every band that may hold formulas gets a new revision: those whose
   * last snapshot had formulas, and those written since their last snapshot (unknown).
   */
  private provSeen = NaN
  /** Per band: 1 when its last snapshot held formula cells; valid while bandRev === fBandAt. */
  private readonly fBand = new Uint8Array(MAX_ROWS >> CHUNK_BITS)
  private readonly fBandAt = new Float64Array(MAX_ROWS >> CHUNK_BITS)

  private syncProvider(): void {
    const p = this.formulaProvider
    if (p === null) return
    const pr = p.revision(this.formulaSheet!)
    if (pr === this.provSeen) return
    this.provSeen = pr
    const rev = this.bandRev, at = this.fBandAt, has = this.fBand
    for (let b = 0; b < rev.length; b++) if (has[b] || at[b] !== rev[b]) rev[b] = ++this.rev
  }

  private touchRow(row: number): void {
    if (row >= 0) this.bandRev[row >> CHUNK_BITS] = ++this.rev
  }

  /** Record that the cell at a logical key was written outside this API (e.g. a mutated object). */
  noteWrite(key: number): void {
    if (key >= 0 && key < MAX_KEY) this.touchRow(Math.floor(key / MAX_COLS))
  }

  /**
   * Write revision of logical rows [block * 4096, block * 4096 + 4096): changes whenever a cell in
   * that band is stored, removed or written through writeValue/noteWrite, and for every band at or
   * after a structural edit's row (every band for column edits). Comparable only within one sheet.
   */
  blockRevision(block: number): number {
    this.syncProvider()
    return this.bandRev[block] ?? 0
  }

  /**
   * Typed copy of the cells in logical rows [block * 4096, block * 4096 + 4096), row-major (row,
   * then column) — for save / AutoRecover. Per cell i:
   *  - keys[i] = (row - block * 4096) * MAX_COLS + col
   *  - tags[i]: SNAP_NUM / SNAP_STR / SNAP_TRUE / SNAP_FALSE / SNAP_NULL / SNAP_ERR, describing the
   *    value (for a formula: its cached result)
   *  - nums[i]: the number, or an index into `strings` (text, error code)
   *  - styles[i]: style id (0 = none); formulas[i]: formula text (no "="), or undefined
   *  - flags[i]: SNAP_SPILLED (value shown by a dynamic-array spill) | SNAP_ARRAY (CSE array formula,
   *    range in `arrays`)
   */
  snapshotBlock(block: number): BlockSnapshot {
    const keys: number[] = []
    const tags: number[] = []
    const nums: number[] = []
    const styles: number[] = []
    const flags: number[] = []
    const formulas: (string | undefined)[] = []
    const arrays = new Map<number, RangeAddress>()
    const strings: string[] = []
    const strIndex = new Map<string, number>()
    const str = (v: string) => {
      let i = strIndex.get(v)
      if (i === undefined) strIndex.set(v, (i = strings.length)), strings.push(v)
      return i
    }
    this.syncProvider()
    const base = block << CHUNK_BITS
    const b = this.n ? this.bounds()! : null
    const r1 = b ? Math.max(base, b.start.row) : 0
    const r2 = b ? Math.min(base + CHUNK - 1, b.end.row) : -1
    if (r1 <= r2) {
      const { at, cols } = this.columnsInOrder()
      if (this.formulaProvider?.textMany) {
        const slots: [Chunk, number, Cell, number][] = []
        for (let r = r1; r <= r2; r++) {
          const rid = this.rows.id(r)
          if (!(rid < this.rowCnt.length && this.rowCnt[rid])) continue
          for (let x = 0; x < cols.length; x++) {
            const chunk = cols[x].chunks[rid >> CHUNK_BITS]
            const j = rid & CHUNK_MASK
            if (chunk === undefined || chunk.tags[j] !== T_OBJ) continue
            const cell = chunk.objs![j]!
            if (cell.formula !== undefined) slots.push([chunk, j, cell, r * MAX_COLS + at[x]])
          }
        }
        this.freshenBatch(slots)
      }
      for (let r = r1; r <= r2; r++) {
        const rid = this.rows.id(r)
        let left = rid < this.rowCnt.length ? this.rowCnt[rid] : 0
        if (!left) continue
        const ci = rid >> CHUNK_BITS
        const j = rid & CHUNK_MASK
        for (let x = 0; x < cols.length && left; x++) {
          const chunk = cols[x].chunks[ci]
          if (chunk === undefined) continue
          const t = chunk.tags[j]
          if (t === T_EMPTY) continue
          left--
          const i = keys.length
          keys.push((r - base) * MAX_COLS + at[x])
          let fl = 0
          let formula: string | undefined
          let v: CellValue
          if (t === T_OBJ) {
            const cell = chunk.peek(j)!
            v = cell.value
            formula = cell.formula
            styles.push(cell.styleId ?? 0)
            if (cell.spillParent !== undefined) fl |= SNAP_SPILLED
            if (cell.arrayRange) (fl |= SNAP_ARRAY), arrays.set(i, cell.arrayRange)
          } else {
            v = chunk.value(j)
            styles.push(chunk.styles !== null ? chunk.styles[j] : 0)
          }
          if (typeof v === 'number') tags.push(SNAP_NUM), nums.push(v)
          else if (typeof v === 'string') tags.push(SNAP_STR), nums.push(str(v))
          else if (v === true) tags.push(SNAP_TRUE), nums.push(1)
          else if (v === false) tags.push(SNAP_FALSE), nums.push(0)
          else if (v === null) tags.push(SNAP_NULL), nums.push(0)
          else tags.push(SNAP_ERR), nums.push(str(errorText(v)))
          formulas.push(formula)
          flags.push(fl)
        }
      }
    }
    if (block >= 0 && block < this.fBand.length) {
      this.fBand[block] = formulas.some((f) => f !== undefined) ? 1 : 0
      this.fBandAt[block] = this.bandRev[block]
    }
    return {
      block,
      revision: this.bandRev[block] ?? 0,
      keys: Int32Array.from(keys),
      tags: Uint8Array.from(tags),
      nums: Float64Array.from(nums),
      strings,
      styles: Uint32Array.from(styles),
      formulas,
      flags: Uint8Array.from(flags),
      arrays
    }
  }

  /**
   * Bulk-store one column of cells at logical rows rowStart, rowStart + 1, … — no undo, no events
   * (fresh workbooks / imports: like any direct Sheet write, the caller rebuilds the engine).
   * tags[i]: SNAP_* (0 = leave the slot alone); nums[i]: number value; strs[i]: text, or the error
   * code for SNAP_ERR; styles[i]: style id; formulas[i]: formula text (the value is then its cached
   * result). Existing cells at those rows are replaced.
   */
  loadColumn(
    col: number,
    rowStart: number,
    tags: Uint8Array,
    nums?: Float64Array,
    strs?: (string | undefined)[],
    styles?: Uint32Array | Int32Array,
    formulas?: (string | undefined)[]
  ): void {
    for (let i = 0; i < tags.length; i++) {
      const t = tags[i]
      if (t === 0) continue
      let value: CellValue
      if (t === SNAP_NUM) value = nums![i]
      else if (t === SNAP_STR) value = strs![i] ?? ''
      else if (t === SNAP_TRUE) value = true
      else if (t === SNAP_FALSE) value = false
      else if (t === SNAP_ERR) value = errorFromText(strs?.[i] ?? '#VALUE!')
      else value = null
      const cell: Cell = { value }
      const f = formulas?.[i]
      if (f !== undefined) cell.formula = f
      const st = styles?.[i]
      if (st) cell.styleId = st
      this.set((rowStart + i) * MAX_COLS + col, cell)
    }
  }

  set(key: number, cell: Cell): this {
    if (!(key >= 0 && key < MAX_KEY) || key !== Math.floor(key)) throw new RangeError(`Invalid cell key ${key}`)
    const row = Math.floor(key / MAX_COLS)
    const col = key - row * MAX_COLS
    if (this.put(this.rows.id(row), this.cols.id(col), cell)) this.grow(row, col)
    return this
  }

  delete(key: number): boolean {
    if (!(key >= 0 && key < MAX_KEY)) return false
    const row = Math.floor(key / MAX_COLS)
    const col = key - row * MAX_COLS
    if (!this.take(this.rows.id(row), this.cols.id(col))) return false
    this.shrinkAt(row, col)
    return true
  }

  clear(): void {
    for (let b = 0; b < this.bandRev.length; b++) this.bandRev[b] = ++this.rev
    this.store = []
    this.n = 0
    this.rowCnt = new Int32Array(0)
    this.arrayCells.clear()
    this.resetBounds()
  }

  /**
   * Visit every cell in LOGICAL row-major order (row, then column) — the order a row-by-row import
   * or fill inserts cells, and a deterministic one (callers such as the engine's rebuild are
   * sensitive to iteration order). Sparse, very wide sheets fall back to collecting and sorting.
   */
  forEach(fn: (cell: Cell, key: number, map: Map<number, Cell>) => void, thisArg?: unknown): void {
    if (this.n === 0) return
    const plan = this.plan()
    if (plan.sorted) {
      for (let x = 0; x < plan.sorted.keys.length; x++) fn.call(thisArg, plan.sorted.cells[x], plan.sorted.keys[x], this)
      return
    }
    const { at, cols, r1, r2 } = plan
    const rows = this.rows
    for (let r = r1; r <= r2; r++) {
      const rid = rows.id(r)
      const rowCnt = this.rowCnt
      let left = rid < rowCnt.length ? rowCnt[rid] : 0
      if (left === 0) continue
      const ci = rid >> CHUNK_BITS
      const j = rid & CHUNK_MASK
      const base = r * MAX_COLS
      for (let i = 0; i < cols.length; i++) {
        const chunk = cols[i].chunks[ci]
        if (chunk === undefined) continue
        const cell = chunk.peek(j)
        if (cell === undefined) continue
        fn.call(thisArg, cell, base + at[i], this)
        if (--left === 0) break
      }
    }
  }

  /** Columns holding cells, in logical order (parallel arrays). */
  private columnsInOrder(): { at: number[]; cols: Column[] } {
    const at: number[] = []
    const cols: Column[] = []
    const store = this.store
    for (let cid = 0; cid < store.length; cid++) {
      const col = store[cid]
      if (col === undefined) continue
      at.push(this.cols.pos(cid))
      cols.push(col)
    }
    if (this.cols.isIdentity) return { at, cols }
    const idx = at.map((_, i) => i).sort((a, b) => at[a] - at[b])
    return { at: idx.map((i) => at[i]), cols: idx.map((i) => cols[i]) }
  }

  /** How to walk the cells in row-major order: probe columns row by row, or (sparse + wide) sort. */
  private plan(): { at: number[]; cols: Column[]; r1: number; r2: number; sorted?: { keys: number[]; cells: Cell[] } } {
    const b = this.bounds()!
    const { at, cols } = this.columnsInOrder()
    const span = b.end.row - b.start.row + 1
    if (Math.min(span, this.n) * cols.length <= 16 * this.n + 1_000_000) return { at, cols, r1: b.start.row, r2: b.end.row }
    // Few cells spread over many rows and columns: sort them instead of probing every column per row.
    const keys: number[] = []
    const cells: Cell[] = []
    for (let i = 0; i < cols.length; i++) {
      const c = at[i]
      const chunks = cols[i].chunks
      for (let ci = 0; ci < chunks.length; ci++) {
        const chunk = chunks[ci]
        if (chunk === undefined) continue
        const base = ci << CHUNK_BITS
        for (let j = 0; j < CHUNK; j++) {
          const cell = chunk.peek(j)
          if (cell === undefined) continue
          keys.push(this.rows.pos(base + j) * MAX_COLS + c)
          cells.push(cell)
        }
      }
    }
    const idx = keys.map((_, i) => i).sort((x, y) => keys[x] - keys[y])
    return { at, cols, r1: 0, r2: -1, sorted: { keys: idx.map((i) => keys[i]), cells: idx.map((i) => cells[i]) } }
  }

  /**
   * Cells in LOGICAL row-major order (row, then column) — the order a row-by-row import or fill
   * inserts them, and a deterministic one (the engine's rebuild is sensitive to iteration order).
   */
  entries(): MapIterator<[number, Cell]> {
    return new RowMajorIterator(this, 0) as unknown as MapIterator<[number, Cell]>
  }

  keys(): MapIterator<number> {
    return new RowMajorIterator(this, 1) as unknown as MapIterator<number>
  }

  values(): MapIterator<Cell> {
    return new RowMajorIterator(this, 2) as unknown as MapIterator<Cell>
  }

  [Symbol.iterator](): MapIterator<[number, Cell]> {
    return this.entries()
  }

  /** @internal state for RowMajorIterator */
  iterState(): { at: number[]; cols: Column[]; r1: number; r2: number; sorted?: { keys: number[]; cells: Cell[] }; rows: Order; rowCnt: () => Int32Array } | null {
    if (this.n === 0) return null
    return { ...this.plan(), rows: this.rows, rowCnt: () => this.rowCnt }
  }

  // ----- column-oriented access ----------------------------------------------

  /** Number of cells in logical column `col`. */
  columnSize(col: number): number {
    return this.store[this.cols.id(col)]?.n ?? 0
  }

  /**
   * Visit the cells of logical column `col` with logical rows in [r1, r2], in ascending row order.
   * Cheap on any sheet shape: walks the chunks when rows were never reordered, else picks the
   * smaller of a row-range walk and a sort of the column's cells.
   */
  forEachInColumn(col: number, fn: (row: number, cell: Cell) => void, r1 = 0, r2 = MAX_ROWS - 1): void {
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return
    const b = this.bounds()!
    r1 = Math.max(r1, b.start.row)
    r2 = Math.min(r2, b.end.row)
    if (r2 < r1) return
    const rows = this.rows
    const chunks = column.chunks
    if (rows.isIdentity) {
      const last = Math.min(r2, chunks.length * CHUNK - 1)
      for (let ci = r1 >> CHUNK_BITS; ci <= last >> CHUNK_BITS; ci++) {
        const chunk = chunks[ci]
        if (chunk === undefined) continue
        const base = ci << CHUNK_BITS
        const j0 = Math.max(0, r1 - base)
        const j1 = Math.min(CHUNK - 1, last - base)
        for (let j = j0; j <= j1; j++) {
          const cell = chunk.peek(j)
          if (cell !== undefined) fn(base + j, cell)
        }
      }
      return
    }
    const span = r2 - r1 + 1
    if (span <= column.n * 4) {
      for (let r = r1; r <= r2; r++) {
        const rid = rows.id(r)
        const chunk = chunks[rid >> CHUNK_BITS]
        if (chunk === undefined) continue
        const cell = chunk.peek(rid & CHUNK_MASK)
        if (cell !== undefined) fn(r, cell)
      }
      return
    }
    const at: number[] = []
    const cs: Cell[] = []
    for (let ci = 0; ci < chunks.length; ci++) {
      const chunk = chunks[ci]
      if (chunk === undefined) continue
      const base = ci << CHUNK_BITS
      for (let j = 0; j < CHUNK; j++) {
        const cell = chunk.peek(j)
        if (cell === undefined) continue
        const r = rows.pos(base + j)
        if (r >= r1 && r <= r2) {
          at.push(r)
          cs.push(cell)
        }
      }
    }
    const idx = at.map((_, i) => i).sort((a, b) => at[a] - at[b])
    for (const i of idx) fn(at[i], cs[i])
  }

  /**
   * Lazily yield [row, cell] for the cells of logical column `col` in rows [r1, r2], ascending (like
   * forEachInColumn; cells are peek views). Nothing is collected up front except, on a reordered
   * sparse column, the sorted positions (not cells).
   */
  *columnCells(col: number, r1 = 0, r2 = MAX_ROWS - 1): Generator<[number, Cell]> {
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return
    const b = this.bounds()!
    r1 = Math.max(r1, b.start.row)
    r2 = Math.min(r2, b.end.row)
    if (r2 < r1) return
    const rows = this.rows
    const chunks = column.chunks
    if (rows.isIdentity) {
      const last = Math.min(r2, chunks.length * CHUNK - 1)
      for (let ci = r1 >> CHUNK_BITS; ci <= last >> CHUNK_BITS; ci++) {
        const chunk = chunks[ci]
        if (chunk === undefined) continue
        const base = ci << CHUNK_BITS
        const j1 = Math.min(CHUNK - 1, last - base)
        for (let j = Math.max(0, r1 - base); j <= j1; j++) {
          if (chunk.tags[j] === T_EMPTY) continue
          const cell = chunk.peek(j)
          if (cell !== undefined) yield [base + j, cell]
        }
      }
      return
    }
    if (r2 - r1 + 1 <= column.n * 4) {
      for (let r = r1; r <= r2; r++) {
        const rid = rows.id(r)
        const chunk = chunks[rid >> CHUNK_BITS]
        if (chunk === undefined || chunk.tags[rid & CHUNK_MASK] === T_EMPTY) continue
        const cell = chunk.peek(rid & CHUNK_MASK)
        if (cell !== undefined) yield [r, cell]
      }
      return
    }
    const at: number[] = []
    for (let ci = 0; ci < chunks.length; ci++) {
      const chunk = chunks[ci]
      if (chunk === undefined) continue
      const base = ci << CHUNK_BITS
      for (let j = 0; j < CHUNK; j++) {
        if (chunk.tags[j] === T_EMPTY) continue
        const r = rows.pos(base + j)
        if (r >= r1 && r <= r2) at.push(r)
      }
    }
    at.sort((x, y) => x - y)
    for (const r of at) {
      const rid = rows.id(r)
      const cell = chunks[rid >> CHUNK_BITS]?.peek(rid & CHUNK_MASK)
      if (cell !== undefined) yield [r, cell]
    }
  }

  /**
   * True when `pred` holds for some cell of logical column `col` in rows [r1, r2] (ascending row
   * order, stops at the first hit). O(1) for an empty column.
   */
  someInColumn(col: number, pred: (row: number, cell: Cell) => boolean, r1 = 0, r2 = MAX_ROWS - 1): boolean {
    const column = this.store[this.cols.id(col)]
    if (column === undefined) return false
    const b = this.bounds()!
    r1 = Math.max(r1, b.start.row)
    r2 = Math.min(r2, b.end.row)
    if (r2 < r1) return false
    const rows = this.rows
    const chunks = column.chunks
    if (rows.isIdentity || r2 - r1 + 1 <= column.n * 4) {
      for (let r = r1; r <= r2; r++) {
        const rid = rows.id(r)
        const chunk = chunks[rid >> CHUNK_BITS]
        if (chunk === undefined) {
          if (rows.isIdentity) r = (((rid >> CHUNK_BITS) + 1) << CHUNK_BITS) - 1
          continue
        }
        const cell = chunk.peek(rid & CHUNK_MASK)
        if (cell !== undefined && pred(r, cell)) return true
      }
      return false
    }
    let hit = false
    this.forEachInColumn(col, (r, cell) => {
      if (!hit && pred(r, cell)) hit = true
    }, r1, r2)
    return hit
  }

  /**
   * True when `pred` holds for some cell of logical row `row` in columns [c1, c2] (ascending column
   * order, stops at the first hit). O(1) for an empty row.
   */
  someInRow(row: number, pred: (col: number, cell: Cell) => boolean, c1 = 0, c2 = MAX_COLS - 1): boolean {
    if (!(row >= 0 && row < MAX_ROWS)) return false
    const rid = this.rows.id(row)
    if (this.rowSizeById(rid) === 0) return false
    const b = this.bounds()!
    c1 = Math.max(c1, b.start.col)
    c2 = Math.min(c2, b.end.col)
    const ci = rid >> CHUNK_BITS
    const j = rid & CHUNK_MASK
    for (let c = c1; c <= c2; c++) {
      const col = this.store[this.cols.id(c)]
      if (col === undefined) continue
      const chunk = col.chunks[ci]
      if (chunk === undefined) continue
      const cell = chunk.peek(j)
      if (cell !== undefined && pred(c, cell)) return true
    }
    return false
  }

  // ----- bounds ---------------------------------------------------------------

  private resetBounds(): void {
    this.minR = this.minC = 0
    this.maxR = this.maxC = -1
    this.looseMinR = this.looseMaxR = this.looseMinC = this.looseMaxC = false
  }

  /** A cell appeared at logical (row, col) (the count already includes it). */
  private grow(row: number, col: number): void {
    if (this.n === 1) {
      this.minR = this.maxR = row
      this.minC = this.maxC = col
      this.looseMinR = this.looseMaxR = this.looseMinC = this.looseMaxC = false
      return
    }
    if (row < this.minR) (this.minR = row), (this.looseMinR = false)
    if (row > this.maxR) (this.maxR = row), (this.looseMaxR = false)
    if (col < this.minC) (this.minC = col), (this.looseMinC = false)
    if (col > this.maxC) (this.maxC = col), (this.looseMaxC = false)
  }

  /** A cell at logical (row, col) went away (the count already excludes it). */
  private shrinkAt(row: number, col: number): void {
    if (this.n === 0) return this.resetBounds()
    if (row === this.minR) this.looseMinR = true
    if (row === this.maxR) this.looseMaxR = true
    if (col === this.minC) this.looseMinC = true
    if (col === this.maxC) this.looseMaxC = true
  }

  private rowCountAt(row: number): number {
    const rid = this.rows.id(row)
    return rid < this.rowCnt.length ? this.rowCnt[rid] : 0
  }

  /** Bounding box of all stored cells (empty-but-styled ones included), or null. */
  bounds(): RangeAddress | null {
    if (this.n === 0) return null
    if (this.looseMinR) {
      let r = this.minR
      while (r < MAX_ROWS - 1 && this.rowCountAt(r) === 0) r++
      this.minR = r
      this.looseMinR = false
    }
    if (this.looseMaxR) {
      let r = this.maxR
      while (r > 0 && this.rowCountAt(r) === 0) r--
      this.maxR = r
      this.looseMaxR = false
    }
    if (this.looseMinC) {
      let c = this.minC
      while (c < MAX_COLS - 1 && this.columnSize(c) === 0) c++
      this.minC = c
      this.looseMinC = false
    }
    if (this.looseMaxC) {
      let c = this.maxC
      while (c > 0 && this.columnSize(c) === 0) c--
      this.maxC = c
      this.looseMaxC = false
    }
    return { start: { row: this.minR, col: this.minC }, end: { row: this.maxR, col: this.maxC } }
  }

  /**
   * @internal Bounds bookkeeping for a structural edit along `axis`: lines [at, at + count) were
   * inserted (`insert`) or removed. `lostCells` = cells were taken out with removed / pushed-off lines.
   */
  shiftBounds(axis: 'row' | 'col', at: number, count: number, insert: boolean, lostCells: boolean): void {
    for (let b = axis === 'row' ? at >> CHUNK_BITS : 0; b < this.bandRev.length; b++) this.bandRev[b] = ++this.rev
    if (this.n === 0) return this.resetBounds()
    const rows = axis === 'row'
    let lo = rows ? this.minR : this.minC
    let hi = rows ? this.maxR : this.maxC
    let looseLo = rows ? this.looseMinR : this.looseMinC
    let looseHi = rows ? this.looseMaxR : this.looseMaxC
    const last = (rows ? MAX_ROWS : MAX_COLS) - 1
    if (insert) {
      if (lo >= at) lo += count
      if (hi >= at) hi += count
      if (hi > last) (hi = last), (looseHi = true)
      if (lo > last) (lo = 0), (looseLo = true)
    } else {
      const end = at + count
      if (lo >= end) lo -= count
      else if (lo >= at) (lo = at), (looseLo = true)
      if (hi >= end) hi -= count
      else if (hi >= at) (hi = Math.max(0, at - 1)), (looseHi = true)
    }
    if (lostCells) (looseLo = true), (looseHi = true)
    if (rows) {
      this.minR = lo
      this.maxR = hi
      this.looseMinR = looseLo
      this.looseMaxR = looseHi
      if (lostCells) this.looseMinC = this.looseMaxC = true
    } else {
      this.minC = lo
      this.maxC = hi
      this.looseMinC = looseLo
      this.looseMaxC = looseHi
      if (lostCells) this.looseMinR = this.looseMaxR = true
    }
  }

  // ----- block primitives (sort / move) ----------------------------------------

  /** @internal Cells of column id `cid` at the given row ids (undefined = empty). */
  readSlots(cid: number, rids: Int32Array): (Cell | undefined)[] {
    const out = new Array<Cell | undefined>(rids.length)
    const col = this.store[cid]
    if (col === undefined) return out.fill(undefined)
    for (let i = 0; i < rids.length; i++) {
      const rid = rids[i]
      const chunk = col.chunks[rid >> CHUNK_BITS]
      out[i] = chunk === undefined ? undefined : chunk.peek(rid & CHUNK_MASK)
    }
    return out
  }

  /**
   * @internal Raw slots of column id `cid` at row ids `rids` into scratch arrays, without creating
   * cells: tags[i] (T_EMPTY..T_NULL), nums[i] (number, or string id for T_STR), styles[i], and
   * objs[i] for T_OBJ slots (formula text brought up to date). Entries of other kinds are stale.
   */
  readRaw(cid: number, rids: Int32Array, tags: Uint8Array, nums: Float64Array, styles: Int32Array, objs: (Cell | undefined)[]): void {
    const n = rids.length
    const col = this.store[cid]
    if (col === undefined) {
      tags.fill(T_EMPTY, 0, n)
      return
    }
    // One provider revision for the whole read: formula slots already stamped at it need no refresh.
    const rev = this.formulaProvider !== null ? this.formulaProvider.revision(this.formulaSheet!) : NaN
    for (let i = 0; i < n; i++) {
      const rid = rids[i]
      const chunk = col.chunks[rid >> CHUNK_BITS]
      if (chunk === undefined) {
        tags[i] = T_EMPTY
        continue
      }
      const j = rid & CHUNK_MASK
      const t = chunk.tags[j]
      tags[i] = t
      if (t === T_EMPTY) continue
      if (t === T_OBJ) {
        const o = chunk.objs![j]!
        objs[i] = o.formula === undefined || rev !== rev || (chunk.stamps !== null && chunk.stamps[j] === rev) ? o : chunk.peek(j)
        continue
      }
      nums[i] = t === T_NUM || t === T_STR ? chunk.nums![j] : 0
      styles[i] = chunk.styles !== null ? chunk.styles[j] : 0
    }
  }

  /**
   * @internal Write raw slot data (see Chunk.setRaw; tag T_EMPTY empties the slot) at a physical
   * position on the sheet. Returns true when a cell went away. Call blockWritten afterwards.
   */
  writeRaw(rid: number, cid: number, tag: number, num: number, style: number, obj: Cell | undefined): boolean {
    if (tag === T_EMPTY) return this.take(rid, cid) !== undefined
    let col = this.store[cid]
    if (col === undefined) this.store[cid] = col = new Column()
    const ci = rid >> CHUNK_BITS
    let chunk = col.chunks[ci]
    if (chunk === undefined) col.chunks[ci] = chunk = new Chunk(this.strings, this, cid, ci)
    const fresh = chunk.setRaw(rid & CHUNK_MASK, tag, num, style, obj)
    if (tag === T_OBJ && obj!.arrayRange !== undefined) this.noteArrayCell(rid, cid, obj!)
    this.touchRow(this.rows.pos(rid))
    if (fresh) {
      col.n++
      this.n++
      if (rid >= this.rowCnt.length) {
        const grown = new Int32Array(Math.max(rid + 1, Math.min(this.rows.idLimit, Math.ceil(this.rowCnt.length * 1.5) + CHUNK)))
        grown.set(this.rowCnt)
        this.rowCnt = grown
      }
      this.rowCnt[rid]++
    }
    return false
  }

  /**
   * @internal Overwrite column id `cid` at the given row ids with `cells` (undefined = empty).
   * The lines must be on the sheet and lie within logical rows [r1, r2] (bounds bookkeeping).
   */
  writeSlots(cid: number, rids: Int32Array, cells: (Cell | undefined)[], r1: number, r2: number): void {
    let lost = false
    for (let i = 0; i < rids.length; i++) {
      const cell = cells[i]
      if (cell === undefined) {
        if (this.take(rids[i], cid)) lost = true
      } else this.put(rids[i], cid, cell)
    }
    this.blockWritten(cid, r1, r2, lost)
  }

  /** @internal Bounds bookkeeping after cells of column id `cid` were rewritten within logical rows [r1, r2]. */
  blockWritten(cid: number, r1: number, r2: number, lost: boolean): void {
    if (this.n === 0) return this.resetBounds()
    const c = this.cols.pos(cid)
    // Cells only moved within rows [r1, r2] of this column: widen the row edges to the block
    // (valid limits, tightened lazily) and make sure the column is inside the box.
    if (r1 < this.minR || this.maxR < 0) (this.minR = r1), (this.looseMinR = true)
    else if (this.minR >= r1 && this.minR <= r2) this.looseMinR = true
    if (r2 > this.maxR) (this.maxR = r2), (this.looseMaxR = true)
    else if (this.maxR >= r1 && this.maxR <= r2) this.looseMaxR = true
    if (this.store[cid] !== undefined) {
      if (c < this.minC) (this.minC = c), (this.looseMinC = false)
      if (c > this.maxC) (this.maxC = c), (this.looseMaxC = false)
    }
    if (lost) this.looseMinC = this.looseMaxC = true
  }

  // ----- band primitives (used by Sheet.insertLines / removeLines) -----------

  /** @internal Take out every cell in the given row ids. */
  takeRows(rids: Int32Array): TakenRows {
    const out: TakenRows = { kind: 'rows', rids: [], cids: [], cells: [] }
    if (!rids.length || !this.n) return out
    const store = this.store
    for (let cid = 0; cid < store.length; cid++) {
      const col = store[cid]
      if (col === undefined) continue
      for (let i = 0; i < rids.length; i++) {
        const rid = rids[i]
        const chunk = col.chunks[rid >> CHUNK_BITS]
        if (chunk === undefined || chunk.tags[rid & CHUNK_MASK] === T_EMPTY) continue
        out.rids.push(rid)
        out.cids.push(cid)
        out.cells.push(this.take(rid, cid)!)
        if (store[cid] === undefined) break
      }
    }
    return out
  }

  /** @internal Detach every column with the given ids. */
  takeCols(cids: Int32Array): TakenCols {
    const out: TakenCols = { kind: 'cols', cids: [], cols: [] }
    for (let i = 0; i < cids.length; i++) {
      const cid = cids[i]
      const col = this.store[cid]
      if (col === undefined) continue
      this.store[cid] = undefined
      this.n -= col.n
      col.detached = true
      for (let ci = 0; ci < col.chunks.length; ci++) {
        const chunk = col.chunks[ci]
        if (chunk === undefined) continue
        const base = ci << CHUNK_BITS
        for (let j = 0; j < CHUNK; j++) if (chunk.tags[j] !== T_EMPTY) this.rowCnt[base + j]--
      }
      out.cids.push(cid)
      out.cols.push(col)
    }
    return out
  }

  /** @internal Put back cells taken by takeRows / takeCols (their lines must be on the sheet again). */
  restore(t: TakenRows | TakenCols): void {
    if (t.kind === 'rows') {
      for (let i = 0; i < t.cells.length; i++) {
        if (this.put(t.rids[i], t.cids[i], t.cells[i])) this.grow(this.rows.pos(t.rids[i]), this.cols.pos(t.cids[i]))
      }
      return
    }
    for (let i = 0; i < t.cids.length; i++) {
      const cid = t.cids[i]
      const col = t.cols[i]
      // A column is only taken whole, and nothing can write to it while it is off the sheet.
      if (this.store[cid] !== undefined) throw new Error('CellMap.restore: column already present')
      this.store[cid] = col
      col.detached = false
      const c = this.cols.pos(cid)
      for (let ci = 0; ci < col.chunks.length; ci++) {
        const chunk = col.chunks[ci]
        if (chunk === undefined) continue
        // (written before a compaction: its ids index an older table)
        this.reintern(chunk, this.strings)
        const base = ci << CHUNK_BITS
        for (let j = 0; j < CHUNK; j++) {
          if (chunk.tags[j] === T_EMPTY) continue
          const rid = base + j
          if (chunk.tags[j] === T_OBJ && chunk.objs![j]!.arrayRange !== undefined) this.noteArrayCell(rid, cid, chunk.objs![j]!)
          if (rid >= this.rowCnt.length) {
            const grown = new Int32Array(Math.max(rid + 1, this.rows.idLimit))
            grown.set(this.rowCnt)
            this.rowCnt = grown
          }
          this.rowCnt[rid]++
          this.n++
          this.grow(this.rows.pos(rid), c)
        }
      }
    }
  }
}

/** Approximate memory held by taken line data (undo of a band edit), in bytes. */
export function lineDataBytes(d: LineData): number {
  let cells = 0
  if (d.cells.kind === 'rows') {
    // Taken row cells are objects carrying their own text.
    for (const c of d.cells.cells) {
      cells += 80
      if (typeof c.value === 'string') cells += 2 * c.value.length
      if (c.formula !== undefined) cells += 2 * c.formula.length
    }
  } else cells = d.cells.cols.reduce((n, c) => n + c.n * 24 + c.chunks.filter(Boolean).length * 40_000, 0)
  return cells + (d.comments.length + d.links.length) * 200 + (d.sizes.length + d.styles.length + d.hidden.length) * 32
}

const takenCount = (t: TakenRows | TakenCols) => (t.kind === 'rows' ? t.cells.length : t.cols.reduce((n, c) => n + c.n, 0))

// ---------------------------------------------------------------------------
// Line-keyed and cell-keyed side tables
// ---------------------------------------------------------------------------

/** Map keyed by LOGICAL line index (row or column), stored under line ids. */
export class LineMap<V> implements Map<number, V> {
  private readonly m = new Map<number, V>()
  constructor(readonly order: Order) {}

  get size(): number {
    return this.m.size
  }
  get [Symbol.toStringTag](): string {
    return 'LineMap'
  }
  get(i: number): V | undefined {
    return this.m.get(this.order.id(i))
  }
  has(i: number): boolean {
    return this.m.has(this.order.id(i))
  }
  set(i: number, v: V): this {
    if (!(i >= 0 && i < this.order.length)) throw new RangeError(`Invalid line index ${i}`)
    this.m.set(this.order.id(i), v)
    return this
  }
  delete(i: number): boolean {
    if (!(i >= 0 && i < this.order.length)) return false
    return this.m.delete(this.order.id(i))
  }
  clear(): void {
    this.m.clear()
  }
  /** Value stored for line id `id`. */
  getById(id: number): V | undefined {
    return this.m.get(id)
  }
  forEach(fn: (v: V, i: number, map: Map<number, V>) => void, thisArg?: unknown): void {
    for (const [id, v] of this.m) fn.call(thisArg, v, this.order.pos(id), this)
  }
  *entries(): MapIterator<[number, V]> {
    for (const [id, v] of this.m) yield [this.order.pos(id), v]
  }
  *keys(): MapIterator<number> {
    for (const id of this.m.keys()) yield this.order.pos(id)
  }
  values(): MapIterator<V> {
    return this.m.values()
  }
  [Symbol.iterator](): MapIterator<[number, V]> {
    return this.entries()
  }
  /** @internal Remove and return the entries of the given line ids. */
  takeIds(ids: Int32Array): [number, V][] {
    const out: [number, V][] = []
    if (!this.m.size) return out
    if (ids.length > this.m.size) {
      const set = new Set(ids)
      for (const [id, v] of this.m) if (set.has(id)) out.push([id, v])
    } else {
      for (let i = 0; i < ids.length; i++) {
        const v = this.m.get(ids[i])
        if (v !== undefined || this.m.has(ids[i])) out.push([ids[i], v as V])
      }
    }
    for (const [id] of out) this.m.delete(id)
    return out
  }
  /** @internal */
  restoreIds(entries: [number, V][]): void {
    for (const [id, v] of entries) this.m.set(id, v)
  }
}

/** Set of LOGICAL line indexes, stored as line ids. */
export class LineSet implements Set<number> {
  private readonly s = new Set<number>()
  /** `tail`: every line from this one on belongs to the set as well (`has`, `spans`); iterating leaves those out. */
  constructor(readonly order: Order, private readonly tail: () => number | undefined = () => undefined) {}

  get size(): number {
    return this.s.size
  }
  /** Lines from..to in the set, as [first, last] runs in order. */
  spans(from: number, to: number): [number, number][] {
    const tail = this.tail() ?? Infinity, out: [number, number][] = [], end = Math.min(to, tail - 1)
    const lines = end - from < this.s.size ? Array.from({ length: Math.max(0, end - from + 1) }, (_, i) => from + i).filter((i) => this.has(i)) : [...this].filter((i) => i >= from && i <= end).sort((a, b) => a - b)
    const add = (a: number, b: number) => { const last = out[out.length - 1]; if (last && last[1] + 1 === a) last[1] = b; else out.push([a, b]) }
    for (const i of lines) add(i, i)
    if (tail <= to) add(Math.max(tail, from), to)
    return out
  }
  get [Symbol.toStringTag](): string {
    return 'LineSet'
  }
  has(i: number): boolean {
    return this.s.has(this.order.id(i)) || i >= (this.tail() ?? Infinity)
  }
  add(i: number): this {
    if (!(i >= 0 && i < this.order.length)) throw new RangeError(`Invalid line index ${i}`)
    this.s.add(this.order.id(i))
    return this
  }
  delete(i: number): boolean {
    if (!(i >= 0 && i < this.order.length)) return false
    return this.s.delete(this.order.id(i))
  }
  clear(): void {
    this.s.clear()
  }
  hasId(id: number): boolean {
    return this.s.has(id)
  }
  forEach(fn: (v: number, v2: number, set: Set<number>) => void, thisArg?: unknown): void {
    for (const id of this.s) {
      const i = this.order.pos(id)
      fn.call(thisArg, i, i, this)
    }
  }
  *values(): SetIterator<number> {
    for (const id of this.s) yield this.order.pos(id)
  }
  keys(): SetIterator<number> {
    return this.values()
  }
  *entries(): SetIterator<[number, number]> {
    for (const i of this.values()) yield [i, i]
  }
  [Symbol.iterator](): SetIterator<number> {
    return this.values()
  }
  /** @internal */
  takeIds(ids: Int32Array): number[] {
    const out: number[] = []
    if (!this.s.size) return out
    if (ids.length > this.s.size) {
      const set = new Set(ids)
      for (const id of this.s) if (set.has(id)) out.push(id)
    } else for (let i = 0; i < ids.length; i++) if (this.s.has(ids[i])) out.push(ids[i])
    for (const id of out) this.s.delete(id)
    return out
  }
  /** @internal */
  restoreIds(ids: number[]): void {
    for (const id of ids) this.s.add(id)
  }
}

/** Map keyed by LOGICAL cellKey(row, col), stored under physKey(rowId, colId). For sparse per-cell data. */
export class CellKeyedMap<V> implements Map<number, V> {
  private readonly m = new Map<number, V>()
  constructor(readonly rows: Order, readonly cols: Order) {}

  private phys(key: number): number {
    if (!(key >= 0 && key < MAX_KEY)) return -1
    const row = Math.floor(key / MAX_COLS)
    return physKey(this.rows.id(row), this.cols.id(key - row * MAX_COLS))
  }
  private logical(pk: number): number {
    const rid = Math.floor(pk / PHYS_COLS)
    return this.rows.pos(rid) * MAX_COLS + this.cols.pos(pk - rid * PHYS_COLS)
  }
  get size(): number {
    return this.m.size
  }
  get [Symbol.toStringTag](): string {
    return 'CellKeyedMap'
  }
  get(key: number): V | undefined {
    return this.m.get(this.phys(key))
  }
  has(key: number): boolean {
    return this.m.has(this.phys(key))
  }
  set(key: number, v: V): this {
    const pk = this.phys(key)
    if (pk < 0 || key !== Math.floor(key)) throw new RangeError(`Invalid cell key ${key}`)
    this.m.set(pk, v)
    return this
  }
  delete(key: number): boolean {
    return this.m.delete(this.phys(key))
  }
  clear(): void {
    this.m.clear()
  }
  /** Value stored at physical (row id, column id). */
  getById(rid: number, cid: number): V | undefined {
    return this.m.get(physKey(rid, cid))
  }
  forEach(fn: (v: V, key: number, map: Map<number, V>) => void, thisArg?: unknown): void {
    for (const [pk, v] of this.m) fn.call(thisArg, v, this.logical(pk), this)
  }
  *entries(): MapIterator<[number, V]> {
    for (const [pk, v] of this.m) yield [this.logical(pk), v]
  }
  *keys(): MapIterator<number> {
    for (const pk of this.m.keys()) yield this.logical(pk)
  }
  values(): MapIterator<V> {
    return this.m.values()
  }
  [Symbol.iterator](): MapIterator<[number, V]> {
    return this.entries()
  }
  /** @internal Remove and return entries whose row (or column) id is in `ids`. */
  takeLines(axis: 'row' | 'col', ids: Int32Array): [number, V][] {
    const out: [number, V][] = []
    if (!this.m.size || !ids.length) return out
    const set = new Set(ids)
    for (const [pk, v] of this.m) {
      const rid = Math.floor(pk / PHYS_COLS)
      if (set.has(axis === 'row' ? rid : pk - rid * PHYS_COLS)) out.push([pk, v])
    }
    for (const [pk] of out) this.m.delete(pk)
    return out
  }
  /** @internal */
  restorePhys(entries: [number, V][]): void {
    for (const [pk, v] of entries) this.m.set(pk, v)
  }
}

/** Everything stored on a set of lines, taken out by a structural edit (kept by its undo entry). */
export interface LineData {
  axis: 'row' | 'col'
  cells: TakenRows | TakenCols
  comments: [number, Comment][]
  links: [number, Hyperlink][]
  sizes: [number, number][]
  styles: [number, number][]
  hidden: number[]
  bestFit: number[]
}

// ---------------------------------------------------------------------------
// Sheet
// ---------------------------------------------------------------------------

/**
 * Raw sheet storage. Methods on this class do NOT record undo history and do
 * NOT emit change events — all user-visible mutations must go through
 * `Workbook` mutation methods (inside `workbook.transact`). Read freely.
 *
 * Rows and columns have permanent ids (`rows` / `cols` orders, see order.ts); every per-cell and
 * per-line table is stored under ids and exposed as a view keyed by logical index.
 *
 * Sizes are in CSS pixels at zoom 1 (Excel default: col 64px ≈ 8.43 chars, row 20px = 15pt).
 */
export class Sheet {
  readonly id: string
  props: SheetProps
  /** Row order: logical row <-> permanent row id. */
  readonly rows = newRowOrder()
  /** Column order: logical column <-> permanent column id. */
  readonly cols = newColOrder()
  /** Sparse cell storage; as a Map it is keyed by cellKey(row, col). */
  readonly cells = new CellMap(this.rows, this.cols)
  readonly rowHeights = new LineMap<number>(this.rows)
  readonly colWidths = new LineMap<number>(this.cols)
  /** Rows hidden one by one, and with `has` those after `props.hiddenFrom` too. */
  readonly hiddenRows = new LineSet(this.rows, () => this.props?.hiddenFrom)
  readonly hiddenCols = new LineSet(this.cols)
  /** Columns whose width in `colWidths` was fitted to a number, not set by hand: they may grow again (`bestFit` in files). */
  readonly bestFit = new LineSet(this.cols)
  /** Whole-row / whole-column default style ids. */
  readonly rowStyles = new LineMap<number>(this.rows)
  readonly colStyles = new LineMap<number>(this.cols)
  readonly comments = new CellKeyedMap<Comment>(this.rows, this.cols)
  readonly hyperlinks = new CellKeyedMap<Hyperlink>(this.rows, this.cols)

  constructor(id: string, name: string) {
    this.id = id
    this.props = defaultSheetProps(name)
  }

  get name(): string {
    return this.props.name
  }

  // ----- ids (see docs/PERFORMANCE_PLAN.md, "Storage API") -------------------

  /** Permanent id of logical row `row`. */
  rowId(row: number): number {
    return this.rows.id(row)
  }
  /** Logical row of row id `id`, or -1 when that row is not on the sheet (deleted / pushed off). */
  rowPos(id: number): number {
    return this.rows.pos(id)
  }
  colId(col: number): number {
    return this.cols.id(col)
  }
  colPos(id: number): number {
    return this.cols.pos(id)
  }
  /** Changes whenever the row or column order changes (structural edits and their undo/redo). */
  get orderRevision(): number {
    return this.rows.revision + this.cols.revision
  }

  getCell(row: number, col: number): Cell | undefined {
    // An out-of-range column would alias the next row's key (cellKey(0, MAX_COLS) is A2).
    if (!(col >= 0 && col < MAX_COLS)) return undefined
    return this.cells.get(cellKey(row, col))
  }

  // ----- bulk / incremental IO (see docs/PERFORMANCE_PLAN.md, "Storage API") --

  /** Number of 4096-row bands (blocks) of a sheet. */
  static readonly BLOCKS = MAX_ROWS >> 12

  /** Write revision of logical rows [block * 4096, +4096); see CellMap.blockRevision. */
  blockRevision(block: number): number {
    return this.cells.blockRevision(block)
  }

  /** Typed, row-major copy of the cells of one 4096-row band; see CellMap.snapshotBlock. */
  snapshotBlock(block: number): BlockSnapshot {
    return this.cells.snapshotBlock(block)
  }

  /** Bulk-store columns of typed cells (imports; no undo, no events); see CellMap.loadColumn. */
  loadColumns(
    rowStart: number,
    cols: { col: number; tags: Uint8Array; nums?: Float64Array; strs?: (string | undefined)[]; styles?: Uint32Array | Int32Array; formulas?: (string | undefined)[] }[]
  ): void {
    // Validate everything first: a bad column or row span must not leave a half-loaded sheet (or
    // wrap into the next row's keys).
    if (!Number.isInteger(rowStart) || rowStart < 0) throw new RangeError(`loadColumns: invalid start row ${rowStart}`)
    for (const c of cols) {
      if (!Number.isInteger(c.col) || c.col < 0 || c.col >= MAX_COLS) throw new RangeError(`loadColumns: invalid column ${c.col}`)
      const n = c.tags.length
      if (rowStart + n > MAX_ROWS) throw new RangeError(`loadColumns: rows ${rowStart}..${rowStart + n - 1} run past the last row`)
    }
    for (const c of cols) this.cells.loadColumn(c.col, rowStart, c.tags, c.nums, c.strs, c.styles, c.formulas)
  }

  /** Bulk-store cells by logical key (imports; no undo, no events). */
  loadCells(keys: ArrayLike<number>, cells: Cell[]): void {
    if (keys.length < cells.length) throw new RangeError('loadCells: fewer keys than cells')
    for (let i = 0; i < cells.length; i++) {
      const k = keys[i]
      if (!(Number.isInteger(k) && k >= 0 && k < MAX_ROWS * MAX_COLS)) throw new RangeError(`loadCells: invalid cell key ${k}`)
    }
    for (let i = 0; i < cells.length; i++) this.cells.set(keys[i], cells[i])
  }

  getValue(row: number, col: number): CellValue {
    return this.cells.valueAt(row, col)
  }

  rowHeight(row: number): number {
    if (this.hiddenRows.has(row)) return 0
    const h = this.rowHeights.get(row)
    return h === undefined ? this.props.defaultRowHeight : plainHeight(h)
  }

  colWidth(col: number): number {
    if (this.hiddenCols.has(col)) return 0
    return this.colWidths.get(col) ?? this.props.defaultColWidth
  }

  /** Effective style id for a cell, falling back to row then column style (0 / undefined = none at that level). */
  styleIdAt(row: number, col: number): number {
    return this.cells.styleIdOf(row, col) || this.rowStyles.get(row) || this.colStyles.get(col) || 0
  }

  /** Bounding box of all non-empty cells, or null when the sheet is empty. */
  usedRange(): RangeAddress | null {
    return this.cells.bounds()
  }

  /**
   * Iterate non-empty cells inside a range (efficient for sparse sheets). Yields READ-ONLY views
   * (CellMap.peek): typed value cells come as fresh snapshots (writing to them changes nothing),
   * formula / spill / error cells as the stored object. Never mutate them: change cells through
   * Workbook mutation methods (or getCell + noteWrite).
   */
  *cellsInRange(range: RangeAddress): Generator<[CellAddress, Cell]> {
    const b = this.cells.bounds()
    if (!b) return
    const r1 = Math.max(range.start.row, b.start.row)
    const r2 = Math.min(range.end.row, b.end.row)
    const c1 = Math.max(range.start.col, b.start.col)
    const c2 = Math.min(range.end.col, b.end.col)
    if (r1 > r2 || c1 > c2) return
    if (c1 === c2) {
      // One column (e.g. a whole-column band): walk its chunks lazily instead of probing every row.
      for (const [row, cell] of this.cells.columnCells(c1, r1, r2)) yield [{ row, col: c1 }, cell]
      return
    }
    const area = (r2 - r1 + 1) * (c2 - c1 + 1)
    if (area > this.cells.size * 4) {
      for (const [key, cell] of this.cells) {
        const a = keyToAddress(key)
        if (a.row >= r1 && a.row <= r2 && a.col >= c1 && a.col <= c2) yield [a, cell]
      }
    } else {
      for (let row = r1; row <= r2; row++) {
        for (let col = c1; col <= c2; col++) {
          const cell = this.cells.peek(cellKey(row, col))
          if (cell) yield [{ row, col }, cell]
        }
      }
    }
  }

  /** The distinct ranges of the legacy (CSE) array formulas on the sheet; see CellMap.arrayRanges. */
  arrayRanges(): RangeAddress[] {
    return this.cells.arrayRanges()
  }

  /** The merged range containing a cell, if any. */
  mergeAt(row: number, col: number): RangeAddress | undefined {
    return this.props.merges.find(
      (m) => row >= m.start.row && row <= m.end.row && col >= m.start.col && col <= m.end.col
    )
  }

  // ----- structural primitives (used by Workbook.insertBand / deleteBand) ----

  /**
   * @internal Renumber row / column ids densely (id = logical index again), re-keying the stored
   * data. Only valid when nothing holds ids (no undo history; the engine rebuilds afterwards) — see
   * Workbook.compactIds. Returns false when the orders already are the identity.
   */
  compactIds(): boolean {
    if (this.rows.isIdentity && this.cols.isIdentity) return false
    const cells = [...this.cells]
    const lines = [this.rowHeights, this.colWidths, this.rowStyles, this.colStyles].map((m) => [...m])
    const sets = [this.hiddenRows, this.hiddenCols, this.bestFit].map((x) => [...x])
    const comments = [...this.comments]
    const links = [...this.hyperlinks]
    this.rows.resetIdentity()
    this.cols.resetIdentity()
    this.cells.clear()
    for (const m of [this.rowHeights, this.colWidths, this.rowStyles, this.colStyles]) m.clear()
    this.hiddenRows.clear()
    this.hiddenCols.clear()
    this.bestFit.clear()
    this.comments.clear()
    this.hyperlinks.clear()
    for (const [k, c] of cells) this.cells.set(k, c)
    ;[this.rowHeights, this.colWidths, this.rowStyles, this.colStyles].forEach((m, i) => {
      for (const [k, v] of lines[i]) m.set(k, v)
    })
    ;[this.hiddenRows, this.hiddenCols, this.bestFit].forEach((x, i) => {
      for (const k of sets[i]) x.add(k)
    })
    for (const [k, v] of comments) this.comments.set(k, v)
    for (const [k, v] of links) this.hyperlinks.set(k, v)
    return true
  }

  order(axis: 'row' | 'col'): Order {
    return axis === 'row' ? this.rows : this.cols
  }

  private takeLines(axis: 'row' | 'col', ids: Int32Array): LineData {
    const rows = axis === 'row'
    return {
      axis,
      cells: rows ? this.cells.takeRows(ids) : this.cells.takeCols(ids),
      comments: this.comments.takeLines(axis, ids),
      links: this.hyperlinks.takeLines(axis, ids),
      sizes: (rows ? this.rowHeights : this.colWidths).takeIds(ids),
      styles: (rows ? this.rowStyles : this.colStyles).takeIds(ids),
      hidden: (rows ? this.hiddenRows : this.hiddenCols).takeIds(ids),
      bestFit: rows ? [] : this.bestFit.takeIds(ids)
    }
  }

  private putLines(d: LineData): void {
    const rows = d.axis === 'row'
    this.cells.restore(d.cells)
    this.comments.restorePhys(d.comments)
    this.hyperlinks.restorePhys(d.links)
    ;(rows ? this.rowHeights : this.colWidths).restoreIds(d.sizes)
    ;(rows ? this.rowStyles : this.colStyles).restoreIds(d.styles)
    ;(rows ? this.hiddenRows : this.hiddenCols).restoreIds(d.hidden)
    if (!rows) this.bestFit.restoreIds(d.bestFit)
  }

  /**
   * @internal Insert the lines `ids` (off the sheet) at logical index `at`; the last lines fall off
   * the end and their data is taken out. `restore` puts back data of previously removed lines.
   */
  insertLines(axis: 'row' | 'col', at: number, ids: Int32Array, restore?: LineData): { dropped: Int32Array; droppedData: LineData } {
    const order = this.order(axis)
    const n = order.length
    // Check before taking anything out: a failed insert must not lose the lines it would push off.
    if (!Number.isInteger(at) || at < 0 || at > n || ids.length > n - at) throw new RangeError(`insertLines(${axis}, ${at}, ${ids.length}) out of range`)
    const droppedIds = order.slice(n - ids.length, n)
    const droppedData = this.takeLines(axis, droppedIds)
    order.insert(at, ids)
    this.cells.shiftBounds(axis, at, ids.length, true, takenCount(droppedData.cells) > 0)
    if (restore) this.putLines(restore)
    this.cells.syncArrayRanges()
    return { dropped: droppedIds, droppedData }
  }

  /**
   * @internal Remove lines [at, at + count), taking out their data; `tail` (off-sheet ids) fills
   * the end, with `tailData` put back (the lines an insert pushed off, on its undo).
   */
  removeLines(axis: 'row' | 'col', at: number, count: number, tail: Int32Array, tailData?: LineData): { removed: Int32Array; removedData: LineData } {
    const order = this.order(axis)
    if (!Number.isInteger(at) || !Number.isInteger(count) || at < 0 || count < 0 || at + count > order.length || tail.length !== count)
      throw new RangeError(`removeLines(${axis}, ${at}, ${count}) out of range`)
    const removedIds = order.slice(at, at + count)
    const removedData = this.takeLines(axis, removedIds)
    order.remove(at, count, tail)
    this.cells.shiftBounds(axis, at, count, false, takenCount(removedData.cells) > 0)
    if (tailData) this.putLines(tailData)
    this.cells.syncArrayRanges()
    return { removed: removedIds, removedData }
  }
}

/** Permanent id of logical row `row` on `sheet` (see Sheet.rowId). */
export const rowId = (sheet: Sheet, row: number): number => sheet.rows.id(row)
/** Logical row of row id `id` on `sheet`, -1 when not on the sheet. */
export const rowPos = (sheet: Sheet, id: number): number => sheet.rows.pos(id)
export const colId = (sheet: Sheet, col: number): number => sheet.cols.id(col)
export const colPos = (sheet: Sheet, id: number): number => sheet.cols.pos(id)

/** Row-major iterator over a CellMap (mode 0 = [key, cell], 1 = key, 2 = cell); see CellMap.entries. */
class RowMajorIterator {
  private st: ReturnType<CellMap['iterState']>
  private r = 0
  private i = 0
  private left = 0
  private ci = 0
  private j = 0
  private base = 0
  private x = 0
  constructor(map: CellMap, private readonly mode: 0 | 1 | 2) {
    this.st = map.iterState()
    if (this.st) this.r = this.st.r1 - 1
  }
  [Symbol.iterator](): this {
    return this
  }
  get [Symbol.toStringTag](): string {
    return 'Map Iterator'
  }
  private out(key: number, cell: Cell): IteratorResult<unknown> {
    return { value: this.mode === 0 ? [key, cell] : this.mode === 1 ? key : cell, done: false }
  }
  next(): IteratorResult<unknown> {
    const st = this.st
    if (st === null) return { value: undefined, done: true }
    if (st.sorted) {
      if (this.x >= st.sorted.keys.length) return { value: undefined, done: true }
      const x = this.x++
      return this.out(st.sorted.keys[x], st.sorted.cells[x])
    }
    const cols = st.cols
    for (;;) {
      if (this.left > 0) {
        while (this.i < cols.length) {
          const k = this.i++
          const chunk = cols[k].chunks[this.ci]
          if (chunk === undefined) continue
          const cell = chunk.peek(this.j)
          if (cell === undefined) continue
          if (--this.left === 0) this.i = cols.length
          return this.out(this.base + st.at[k], cell)
        }
        this.left = 0
      }
      if (++this.r > st.r2) {
        this.st = null
        return { value: undefined, done: true }
      }
      const rid = st.rows.id(this.r)
      const rowCnt = st.rowCnt()
      this.left = rid < rowCnt.length ? rowCnt[rid] : 0
      this.i = 0
      this.ci = rid >> CHUNK_BITS
      this.j = rid & CHUNK_MASK
      this.base = this.r * MAX_COLS
    }
  }
  return(): IteratorResult<unknown> {
    this.st = null
    return { value: undefined, done: true }
  }
}

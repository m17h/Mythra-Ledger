import { cellKey, MAX_COLS, type CellAddress } from './address'
import { Sheet } from './sheet'
import { StyleTable } from './styles'
import type {
  Cell,
  CellData,
  CellValue,
  Comment,
  DefinedName,
  Hyperlink,
  SheetProps,
  StructuralChange,
  WorkbookProps
} from './types'

// ---------------------------------------------------------------------------
// Change notification
// ---------------------------------------------------------------------------

export type ChangeOrigin = 'user' | 'claude' | 'import' | 'undo' | 'redo' | 'system'

export interface ChangeSet {
  origin: ChangeOrigin
  label?: string
  /** sheetId -> cell keys whose user data (value/formula/style) changed. */
  cells: Map<string, Set<number>>
  /** Sheets whose row/col sizes, hidden state, row/col styles changed. */
  layout: Set<string>
  /** Sheets whose SheetProps changed (merges, CF, freeze, name, ...). */
  sheetProps: Set<string>
  /** Sheets added/removed/reordered. */
  sheetList: boolean
  /** Defined names or workbook props changed. */
  names: boolean
  /** Structural operations, in order (insert/delete rows etc.). */
  structural: StructuralChange[]
  /**
   * The transaction failed and its changes were rolled back: the document is back where it
   * started, though the marks above describe the attempted changes (structural ones in their
   * forward direction).
   */
  rolledBack?: boolean
}

function emptyChangeSet(origin: ChangeOrigin, label?: string): ChangeSet {
  return { origin, label, cells: new Map(), layout: new Set(), sheetProps: new Set(), sheetList: false, names: false, structural: [] }
}

export type ChangeListener = (change: ChangeSet) => void

/**
 * Hook implemented by the formula engine. The workbook calls `onChange` after
 * every committed transaction (and undo/redo) BEFORE notifying listeners, so
 * listeners always see up-to-date computed values.
 */
export interface WorkbookEngine {
  onChange(change: ChangeSet): void
  /** Full rebuild of dependency graph + recalculation (after load/import). */
  rebuild(): void
  /** Force recalculation (F9). `full` = recalc everything including non-volatile. */
  recalculate(full?: boolean): void
  /** Rewrite references inside `formula` (living on sheet `formulaSheetId`) for a structural change. */
  adjustFormula(formula: string, formulaSheetId: string, change: StructuralChange): string
  /** Formula text when a formula at `from` is copied/filled to `to` (relative refs shift). */
  translateFormula(formula: string, from: CellAddress, to: CellAddress): string
  /** Evaluate an ad-hoc formula (no "=") in the context of a cell. Used for CF, validation, Claude tools. */
  evaluate(formula: string, sheetId: string, at: CellAddress): CellValue | CellValue[][]
  /** Returns an error message if the formula has a syntax error, else null. */
  validate(formula: string): string | null
}

// ---------------------------------------------------------------------------
// Undo history
// ---------------------------------------------------------------------------

interface Op {
  undo(): void
  redo(): void
  /** Mark affected things on a changeset (applies to both directions). */
  mark(cs: ChangeSet): void
}

interface HistoryEntry {
  label: string
  origin: ChangeOrigin
  ops: Op[]
  /** Identity of the document state right after this entry is applied (see Workbook.historyToken). */
  token: object
  /** Ops not retained by a bounded-rollback load (see Workbook.loadWithoutRollback); counts the rest. */
  dropped?: number
  /** Only set by loadWithoutRollback: ops may be dropped past HISTORYLESS_OP_CAP. */
  bounded?: boolean
}

/** Thrown by Workbook.loadWithoutRollback when a load failed past the point where it can be undone. */
export class PartialLoadError extends Error {
  constructor(readonly cause: unknown, readonly mutations: number) {
    super(`Loading failed after ${mutations} changes and was not rolled back: ${cause instanceof Error ? cause.message : String(cause)}`)
    this.name = 'PartialLoadError'
  }
}

let idCounter = 0
export function newId(prefix = 'id'): string {
  const rnd = globalThis.crypto?.randomUUID?.().slice(0, 8) ?? Math.random().toString(36).slice(2, 10)
  return `${prefix}_${rnd}${(idCounter++).toString(36)}`
}

// ---------------------------------------------------------------------------
// Workbook
// ---------------------------------------------------------------------------

/**
 * The single source of truth for a document.
 *
 * Rules:
 *  - Read anything directly (sheets, cells, styles).
 *  - Mutate ONLY via the mutation methods below. They must run inside
 *    `transact()`; if called outside one, a single-op transaction is created.
 *  - Every mutation is undoable. One `transact()` = one undo step.
 *  - Computed formula values are written by the engine directly into
 *    `cell.value` and are NOT part of history.
 */
export class Workbook {
  readonly styles = new StyleTable()
  sheets: Sheet[] = []
  names: DefinedName[] = []
  props: WorkbookProps = { calcMode: 'automatic', defaultFont: { name: 'Calibri', size: 11 } }
  engine: WorkbookEngine | null = null

  private listeners = new Set<ChangeListener>()
  private undoStack: HistoryEntry[] = []
  private redoStack: HistoryEntry[] = []
  private current: { entry: HistoryEntry; cs: ChangeSet; depth: number } | null = null
  private suspendHistory = 0
  /** Identity of the state at the bottom of the undo stack. */
  private baseToken: object = {}
  maxHistory = 500
  /** Ops retained (for rollback on error) inside one loadWithoutRollback transaction. */
  static HISTORYLESS_OP_CAP = 100_000

  constructor(opts: { empty?: boolean } = {}) {
    if (!opts.empty) {
      const s = new Sheet(newId('sheet'), 'Sheet1')
      this.sheets.push(s)
    }
  }

  // ----- events -------------------------------------------------------------

  on(listener: ChangeListener): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(cs: ChangeSet): void {
    try {
      this.engine?.onChange(cs)
    } catch (err) {
      console.error('engine.onChange failed', err)
    }
    for (const l of this.listeners) l(cs)
  }

  // ----- lookup -------------------------------------------------------------

  getSheet(id: string): Sheet | undefined {
    return this.sheets.find((s) => s.id === id)
  }

  getSheetByName(name: string): Sheet | undefined {
    const lower = name.toLowerCase()
    return this.sheets.find((s) => s.name.toLowerCase() === lower)
  }

  sheetIndex(id: string): number {
    return this.sheets.findIndex((s) => s.id === id)
  }

  private sheetOrThrow(id: string): Sheet {
    const s = this.getSheet(id)
    if (!s) throw new Error(`Unknown sheet id ${id}`)
    return s
  }

  // ----- transactions -------------------------------------------------------

  /**
   * Run `fn` as one atomic, undoable step. Nested calls join the outer
   * transaction. If `fn` throws, all ops recorded so far are rolled back.
   */
  transact<T>(label: string, fn: () => T, origin: ChangeOrigin = 'user'): T {
    if (this.current) {
      this.current.depth++
      try {
        return fn()
      } finally {
        this.current.depth--
      }
    }
    const entry: HistoryEntry = { label, origin, ops: [], token: {} }
    const cs = emptyChangeSet(origin, label)
    this.current = { entry, cs, depth: 1 }
    let result: T
    try {
      result = fn()
    } catch (err) {
      this.current = null
      if (entry.dropped) {
        // A bounded load past its cap cannot be rolled back: say so loudly, never half-silently.
        this.emit(cs)
        throw new PartialLoadError(err, entry.ops.length + entry.dropped)
      }
      for (let i = entry.ops.length - 1; i >= 0; i--) entry.ops[i].undo()
      cs.rolledBack = true
      if (entry.ops.length) this.emit(cs)
      throw err
    }
    this.current = null
    if (entry.ops.length || entry.dropped) {
      if (!this.suspendHistory) {
        this.undoStack.push(entry)
        // The oldest reachable state is now the one right after the dropped entry.
        if (this.undoStack.length > this.maxHistory) this.baseToken = this.undoStack.shift()!.token
        this.redoStack = []
      } else {
        this.invalidateHistoryTokens()
      }
      this.emit(cs)
    }
    return result
  }

  /**
   * Run `fn` as a continuation of the most recent undo step, for dependent recomputation that
   * must undo together with the edit that caused it (e.g. a PivotTable auto-refresh after a source
   * edit). `token` is `historyToken` captured right after that edit; if anything else was done or
   * undone since, `fn` simply becomes its own step.
   */
  transactInto<T>(token: object, label: string, fn: () => T, origin: ChangeOrigin = 'system'): T {
    const top = this.undoStack[this.undoStack.length - 1]
    if (this.current || this.suspendHistory || !top || top.token !== token || this.redoStack.length) return this.transact(label, fn, origin)
    const result = this.transact(label, fn, origin)
    const last = this.undoStack[this.undoStack.length - 1]
    if (last !== top && this.undoStack[this.undoStack.length - 2] === top) {
      this.undoStack.pop()
      for (const op of last.ops) top.ops.push(op)
      top.token = last.token
    }
    return result
  }

  /**
   * Run mutations without recording history (view state, temporary probes). Still emits changes.
   * If `fn` throws, every mutation is rolled back (all undo closures are kept for that).
   */
  withoutHistory<T>(fn: () => T, origin: ChangeOrigin = 'import'): T {
    this.suspendHistory++
    try {
      return this.transact('load', fn, origin)
    } finally {
      this.suspendHistory--
    }
  }

  /**
   * Like withoutHistory, for building a FRESH workbook (file import): to bound memory, it stops
   * keeping undo closures after HISTORYLESS_OP_CAP mutations. If `fn` throws after that point the
   * changes are NOT rolled back and a PartialLoadError is thrown — the caller must discard the
   * workbook. Never use this on a document the user is editing.
   */
  loadWithoutRollback<T>(fn: () => T, origin: ChangeOrigin = 'import'): T {
    if (this.canUndo || this.canRedo) throw new Error('loadWithoutRollback is only for fresh workbooks (file import); use withoutHistory')
    this.suspendHistory++
    this.boundedLoads++
    try {
      return this.transact('load', fn, origin)
    } finally {
      this.boundedLoads--
      this.suspendHistory--
    }
  }
  private boundedLoads = 0

  private record(op: Op): void {
    if (!this.current) {
      // Auto-wrap a lone mutation.
      this.transact('edit', () => this.record(op))
      return
    }
    op.redo()
    op.mark(this.current.cs)
    const entry = this.current.entry
    // A bounded load never keeps its entry: past a cap, stop holding an undo closure (and the
    // before/after cell data) per mutation. Importing 4M cells otherwise peaks at ~1GB extra.
    if (this.boundedLoads && entry.ops.length >= Workbook.HISTORYLESS_OP_CAP) entry.dropped = (entry.dropped ?? 0) + 1
    else entry.ops.push(op)
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0
  }
  get canRedo(): boolean {
    return this.redoStack.length > 0
  }
  get undoLabel(): string | undefined {
    return this.undoStack[this.undoStack.length - 1]?.label
  }
  get redoLabel(): string | undefined {
    return this.redoStack[this.redoStack.length - 1]?.label
  }

  undo(): boolean {
    const entry = this.undoStack.pop()
    if (!entry) return false
    const cs = emptyChangeSet('undo', entry.label)
    for (let i = entry.ops.length - 1; i >= 0; i--) {
      entry.ops[i].undo()
      entry.ops[i].mark(cs)
    }
    this.redoStack.push(entry)
    this.emit(cs)
    return true
  }

  redo(): boolean {
    const entry = this.redoStack.pop()
    if (!entry) return false
    const cs = emptyChangeSet('redo', entry.label)
    for (const op of entry.ops) {
      op.redo()
      op.mark(cs)
    }
    this.undoStack.push(entry)
    this.emit(cs)
    return true
  }

  /**
   * Opaque identity of the current document state for save-point tracking: compare with
   * `===` against the token captured when the file was saved. Stable for a given undo/redo
   * position (restored exactly by undo and redo); a new edit gets a fresh token, so the same
   * depth on a different branch never compares equal. Changes committed without history
   * (`withoutHistory`) invalidate every token, since no history position matches the saved
   * state any more. Rolled-back transactions and no-op transactions leave it unchanged.
   */
  get historyToken(): object {
    return this.undoStack[this.undoStack.length - 1]?.token ?? this.baseToken
  }

  private invalidateHistoryTokens(): void {
    this.baseToken = {}
    for (const e of this.undoStack) e.token = {}
    for (const e of this.redoStack) e.token = {}
  }

  clearHistory(): void {
    // The state itself is unchanged, so a save point taken before clearing stays valid.
    this.baseToken = this.historyToken
    this.undoStack = []
    this.redoStack = []
  }

  // ----- cell mutations -----------------------------------------------------

  /** Set (or clear with `undefined`) a cell's user data. */
  setCell(sheetId: string, row: number, col: number, data: CellData | undefined): void {
    const sheet = this.sheetOrThrow(sheetId)
    const key = cellKey(row, col)
    const prev = sheet.cells.get(key)
    const before: CellData | undefined = prev ? toCellData(prev) : undefined
    const after = data && !isEmptyData(data) ? { ...data } : undefined
    if (sameData(before, after)) return
    const write = (d: CellData | undefined) => {
      if (!d) sheet.cells.delete(key)
      else {
        const existing = sheet.cells.get(key)
        const cell: Cell = { value: d.value }
        if (d.formula !== undefined) cell.formula = d.formula
        if (d.arrayRange) cell.arrayRange = d.arrayRange
        if (d.styleId) cell.styleId = d.styleId
        // keep engine-computed value if formula unchanged (engine will recompute anyway)
        if (existing?.formula && existing.formula === d.formula && d.formula !== undefined) cell.value = existing.value
        sheet.cells.set(key, cell)
      }
    }
    this.record({
      redo: () => write(after),
      undo: () => write(before),
      mark: (cs) => markCell(cs, sheetId, key)
    })
  }

  /**
   * Rewrite the formula text of existing formula cells in place, keeping their cached values: the
   * reference adjustment that accompanies a structural change (insert/delete rows, sheet rename,
   * move), where every referenced cell moves with the formula so the results stay valid. One undo
   * op for the whole batch. Cells are not marked individually (the change is not a data edit);
   * callers must also record the structural change, which makes the engine re-read the formulas.
   */
  adjustFormulasInPlace(sheetId: string, keys: number[], formulas: string[], cells?: Cell[]): void {
    const sheet = this.sheetOrThrow(sheetId)
    if (!keys.length) return
    // `cells` (the current objects at `keys`) saves a lookup per formula on the first application;
    // undo/redo look the cells up again, since other ops may have replaced the objects meanwhile.
    let now = cells
    const before: string[] = new Array(keys.length)
    for (let i = 0; i < keys.length; i++) before[i] = (now ? now[i] : sheet.cells.get(keys[i]))?.formula ?? formulas[i]
    const write = (fs: string[]) => {
      for (let i = 0; i < keys.length; i++) {
        const cell = now ? now[i] : sheet.cells.get(keys[i])
        if (cell && cell.formula !== undefined) cell.formula = fs[i]
      }
      now = undefined
    }
    this.record({ redo: () => write(formulas), undo: () => write(before), mark: (cs) => cs.layout.add(sheetId) })
  }

  /** Convenience: change only the style id of a cell, keeping its content. */
  setCellStyleId(sheetId: string, row: number, col: number, styleId: number): void {
    const cell = this.sheetOrThrow(sheetId).getCell(row, col)
    const data: CellData = cell ? toCellData(cell) : { value: null }
    data.styleId = styleId || undefined
    this.setCell(sheetId, row, col, data)
  }

  // ----- layout mutations ---------------------------------------------------

  setRowHeight(sheetId: string, row: number, height: number | undefined): void {
    this.setMapEntry(sheetId, (s) => s.rowHeights, row, height, 'layout')
  }

  setColWidth(sheetId: string, col: number, width: number | undefined): void {
    this.setMapEntry(sheetId, (s) => s.colWidths, col, width, 'layout')
  }

  setRowStyle(sheetId: string, row: number, styleId: number | undefined): void {
    this.setMapEntry(sheetId, (s) => s.rowStyles, row, styleId || undefined, 'layout')
  }

  setColStyle(sheetId: string, col: number, styleId: number | undefined): void {
    this.setMapEntry(sheetId, (s) => s.colStyles, col, styleId || undefined, 'layout')
  }

  setRowHidden(sheetId: string, row: number, hidden: boolean): void {
    this.setSetEntry(sheetId, (s) => s.hiddenRows, row, hidden)
  }

  setColHidden(sheetId: string, col: number, hidden: boolean): void {
    this.setSetEntry(sheetId, (s) => s.hiddenCols, col, hidden)
  }

  setComment(sheetId: string, row: number, col: number, comment: Comment | undefined): void {
    this.setMapEntry(sheetId, (s) => s.comments, cellKey(row, col), comment, 'cell')
  }

  setHyperlink(sheetId: string, row: number, col: number, link: Hyperlink | undefined): void {
    this.setMapEntry(sheetId, (s) => s.hyperlinks, cellKey(row, col), link, 'cell')
  }

  private setMapEntry<V>(
    sheetId: string,
    pick: (s: Sheet) => Map<number, V>,
    key: number,
    value: V | undefined,
    kind: 'layout' | 'cell'
  ): void {
    const map = pick(this.sheetOrThrow(sheetId))
    const before = map.get(key)
    if (before === value) return
    const write = (v: V | undefined) => (v === undefined ? map.delete(key) : map.set(key, v))
    this.record({
      redo: () => write(value),
      undo: () => write(before),
      mark: (cs) => (kind === 'layout' ? cs.layout.add(sheetId) : markCell(cs, sheetId, key))
    })
  }

  private setSetEntry(sheetId: string, pick: (s: Sheet) => Set<number>, key: number, present: boolean): void {
    const set = pick(this.sheetOrThrow(sheetId))
    if (set.has(key) === present) return
    const write = (p: boolean) => (p ? set.add(key) : set.delete(key))
    this.record({ redo: () => write(present), undo: () => write(!present), mark: (cs) => cs.layout.add(sheetId) })
  }

  // ----- sheet mutations ----------------------------------------------------

  setSheetProp<K extends keyof SheetProps>(sheetId: string, key: K, value: SheetProps[K]): void {
    const sheet = this.sheetOrThrow(sheetId)
    const before = sheet.props[key]
    if (before === value) return
    this.record({
      redo: () => {
        sheet.props = { ...sheet.props, [key]: value }
      },
      undo: () => {
        sheet.props = { ...sheet.props, [key]: before }
      },
      mark: (cs) => cs.sheetProps.add(sheetId)
    })
  }

  /** Low-level add. Prefer commands.addSheet (handles unique naming). */
  insertSheet(sheet: Sheet, index = this.sheets.length): void {
    this.record({
      redo: () => this.sheets.splice(index, 0, sheet),
      undo: () => {
        const i = this.sheets.indexOf(sheet)
        if (i >= 0) this.sheets.splice(i, 1)
      },
      mark: (cs) => {
        cs.sheetList = true
        cs.sheetProps.add(sheet.id)
      }
    })
  }

  /** Low-level remove. Prefer commands.deleteSheet (adjusts formulas). */
  removeSheet(sheetId: string): void {
    const sheet = this.sheetOrThrow(sheetId)
    const index = this.sheets.indexOf(sheet)
    this.record({
      redo: () => {
        const i = this.sheets.indexOf(sheet)
        if (i >= 0) this.sheets.splice(i, 1)
      },
      undo: () => this.sheets.splice(index, 0, sheet),
      mark: (cs) => {
        cs.sheetList = true
        cs.sheetProps.add(sheetId)
      }
    })
  }

  moveSheet(sheetId: string, toIndex: number): void {
    const sheet = this.sheetOrThrow(sheetId)
    const from = this.sheets.indexOf(sheet)
    if (from === toIndex) return
    const move = (a: number, b: number) => {
      this.sheets.splice(a, 1)
      this.sheets.splice(b, 0, sheet)
    }
    this.record({ redo: () => move(from, toIndex), undo: () => move(toIndex, from), mark: (cs) => (cs.sheetList = true) })
  }

  // ----- names & workbook props --------------------------------------------

  setNames(names: DefinedName[]): void {
    const before = this.names
    this.record({ redo: () => (this.names = names), undo: () => (this.names = before), mark: (cs) => (cs.names = true) })
  }

  setWorkbookProps(props: WorkbookProps): void {
    const before = this.props
    this.record({ redo: () => (this.props = props), undo: () => (this.props = before), mark: (cs) => (cs.names = true) })
  }

  // ----- structural primitives ---------------------------------------------

  /**
   * Insert `count` empty rows/cols at index `at`, shifting everything at/after
   * `at` (cells, sizes, hidden flags, row/col styles, comments, links).
   * Does NOT rewrite formulas, merges, CF etc. — `commands.insertRows` does that.
   */
  insertBand(sheetId: string, axis: 'row' | 'col', at: number, count: number): void {
    const sheet = this.sheetOrThrow(sheetId)
    const change: StructuralChange =
      axis === 'row' ? { kind: 'insertRows', sheetId, at, count } : { kind: 'insertCols', sheetId, at, count }
    this.record({
      redo: () => shiftBand(sheet, axis, at, count),
      undo: () => {
        removeBand(sheet, axis, at, count)
        shiftBand(sheet, axis, at + count, -count)
      },
      mark: (cs) => markStructural(cs, sheetId, change)
    })
  }

  /** Delete rows/cols [at, at+count), capturing their contents for undo. */
  deleteBand(sheetId: string, axis: 'row' | 'col', at: number, count: number): void {
    const sheet = this.sheetOrThrow(sheetId)
    const change: StructuralChange =
      axis === 'row' ? { kind: 'deleteRows', sheetId, at, count } : { kind: 'deleteCols', sheetId, at, count }
    let captured: BandSnapshot | null = null
    this.record({
      redo: () => {
        captured = removeBand(sheet, axis, at, count)
        shiftBand(sheet, axis, at + count, -count)
      },
      undo: () => {
        shiftBand(sheet, axis, at, count)
        if (captured) restoreBand(sheet, captured)
      },
      mark: (cs) => markStructural(cs, sheetId, change)
    })
  }

  /** Record a structural change marker with no data effect (e.g. rename/move notifications for the engine). */
  noteStructural(change: StructuralChange): void {
    this.record({ redo: () => {}, undo: () => {}, mark: (cs) => cs.structural.push(change) })
  }
}

// ---------------------------------------------------------------------------
// helpers
// ---------------------------------------------------------------------------

export function toCellData(cell: Cell): CellData {
  // Formula results and engine-spilled values (spillParent) are computed, not user data.
  const d: CellData = { value: cell.formula !== undefined || cell.spillParent !== undefined ? null : cell.value }
  if (cell.formula !== undefined) d.formula = cell.formula
  if (cell.arrayRange) d.arrayRange = cell.arrayRange
  if (cell.styleId) d.styleId = cell.styleId
  return d
}

function isEmptyData(d: CellData): boolean {
  return (d.value === null || d.value === '') && d.formula === undefined && !d.styleId && !d.arrayRange
}

function sameData(a: CellData | undefined, b: CellData | undefined): boolean {
  if (!a || !b) return a === b
  return (
    a.formula === b.formula &&
    (a.styleId ?? 0) === (b.styleId ?? 0) &&
    JSON.stringify(a.value) === JSON.stringify(b.value) &&
    JSON.stringify(a.arrayRange) === JSON.stringify(b.arrayRange)
  )
}

function markCell(cs: ChangeSet, sheetId: string, key: number): void {
  let set = cs.cells.get(sheetId)
  if (!set) cs.cells.set(sheetId, (set = new Set()))
  set.add(key)
}

function markStructural(cs: ChangeSet, sheetId: string, change: StructuralChange): void {
  cs.structural.push(change)
  cs.layout.add(sheetId)
  cs.sheetProps.add(sheetId)
}

interface BandSnapshot {
  axis: 'row' | 'col'
  cells: [number, Cell][]
  sizes: [number, number][]
  hidden: number[]
  styles: [number, number][]
  comments: [number, Comment][]
  links: [number, Hyperlink][]
}

function axisMaps(sheet: Sheet, axis: 'row' | 'col') {
  return axis === 'row'
    ? { sizes: sheet.rowHeights, hidden: sheet.hiddenRows, styles: sheet.rowStyles }
    : { sizes: sheet.colWidths, hidden: sheet.hiddenCols, styles: sheet.colStyles }
}

function coord(key: number, axis: 'row' | 'col'): number {
  const row = Math.floor(key / MAX_COLS)
  return axis === 'row' ? row : key - row * MAX_COLS
}

function shiftKeyed<V>(map: Map<number, V>, axis: 'row' | 'col', from: number, delta: number): void {
  const rows = axis === 'row'
  const step = rows ? delta * MAX_COLS : delta
  let moving = 0
  for (const k of map.keys()) {
    const r = Math.floor(k / MAX_COLS)
    if ((rows ? r : k - r * MAX_COLS) >= from) moving++
  }
  if (!moving) return
  if (moving * 2 > map.size) {
    // Most entries move (e.g. a row inserted near the top of a big sheet): clearing and refilling is
    // about twice as fast as millions of deletes, which leave the hash table full of holes.
    const keys = new Float64Array(map.size)
    const vals: V[] = new Array(map.size)
    let i = 0
    for (const [k, v] of map) {
      const r = Math.floor(k / MAX_COLS)
      keys[i] = (rows ? r : k - r * MAX_COLS) >= from ? k + step : k
      vals[i++] = v
    }
    map.clear()
    for (let j = 0; j < i; j++) map.set(keys[j], vals[j])
    return
  }
  const keys = new Float64Array(moving)
  const vals: V[] = new Array(moving)
  let i = 0
  for (const [k, v] of map) {
    const r = Math.floor(k / MAX_COLS)
    if ((rows ? r : k - r * MAX_COLS) >= from) {
      keys[i] = k
      vals[i++] = v
    }
  }
  for (let j = 0; j < i; j++) map.delete(keys[j])
  for (let j = 0; j < i; j++) map.set(keys[j] + step, vals[j])
}

function shiftIndexMap<V>(map: Map<number, V>, from: number, delta: number): void {
  const moving: [number, V][] = []
  for (const [k, v] of map) if (k >= from) moving.push([k, v])
  for (const [k] of moving) map.delete(k)
  for (const [k, v] of moving) map.set(k + delta, v)
}

function shiftIndexSet(set: Set<number>, from: number, delta: number): void {
  const moving = [...set].filter((k) => k >= from)
  for (const k of moving) set.delete(k)
  for (const k of moving) set.add(k + delta)
}

/** Shift everything at index >= from by delta along axis. */
function shiftBand(sheet: Sheet, axis: 'row' | 'col', from: number, delta: number): void {
  shiftKeyed(sheet.cells, axis, from, delta)
  shiftKeyed(sheet.comments, axis, from, delta)
  shiftKeyed(sheet.hyperlinks, axis, from, delta)
  const m = axisMaps(sheet, axis)
  shiftIndexMap(m.sizes, from, delta)
  shiftIndexMap(m.styles, from, delta)
  shiftIndexSet(m.hidden, from, delta)
}

function removeBand(sheet: Sheet, axis: 'row' | 'col', at: number, count: number): BandSnapshot {
  const inBand = (i: number) => i >= at && i < at + count
  const take = <V>(map: Map<number, V>, keyed: boolean): [number, V][] => {
    const out: [number, V][] = []
    for (const [k, v] of map) if (inBand(keyed ? coord(k, axis) : k)) out.push([k, v])
    for (const [k] of out) map.delete(k)
    return out
  }
  const m = axisMaps(sheet, axis)
  const hidden = [...m.hidden].filter(inBand)
  for (const h of hidden) m.hidden.delete(h)
  return {
    axis,
    cells: take(sheet.cells, true),
    comments: take(sheet.comments, true),
    links: take(sheet.hyperlinks, true),
    sizes: take(m.sizes, false),
    styles: take(m.styles, false),
    hidden
  }
}

function restoreBand(sheet: Sheet, snap: BandSnapshot): void {
  const m = axisMaps(sheet, snap.axis)
  for (const [k, v] of snap.cells) sheet.cells.set(k, v)
  for (const [k, v] of snap.comments) sheet.comments.set(k, v)
  for (const [k, v] of snap.links) sheet.hyperlinks.set(k, v)
  for (const [k, v] of snap.sizes) m.sizes.set(k, v)
  for (const [k, v] of snap.styles) m.styles.set(k, v)
  for (const h of snap.hidden) m.hidden.add(h)
}

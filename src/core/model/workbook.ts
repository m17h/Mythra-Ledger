import { cellKey, MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from './address'
import { Sheet, lineDataBytes, SLOT_KINDS, type FormulaProvider, type LineData } from './sheet'
import { IdSpaceError } from './order'
import { BlockKeySet } from './blockKeys'
import { StyleTable, type FrozenStyle } from './styles'
import { styleForValue } from './richText'
import { checkMutation, hasPassword, MARKED_FINAL, NEEDS_PASSWORD, type Mutation } from './protection'
import { DEFAULT_THEME, resolveColor, resolveStyle, type WorkbookTheme } from './theme'
import type { StructuralLogEntry } from './structuralLog'
import type { KeptPivotData } from '../pivot/kept'
import type { PreservedPackage } from '../io/preserve/types'
import type { BookWindow } from './types'
import { linkBytes, type WorkbookLink } from '../links/model'
import { Online } from '../online'
import type {
  Cell,
  CellData,
  CellStyle,
  CellValue,
  Comment,
  DefinedName,
  Hyperlink,
  SheetProps,
  StructuralChange,
  WorkbookProps
} from './types'

// Slot kinds as module constants (hot loops in permuteRows; imported bindings can be slower).
const { T_EMPTY, T_OBJ, T_NUM, T_STR, T_TRUE, T_FALSE, T_NULL } = SLOT_KINDS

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
  /** Of those: columns whose width and rows whose style was set (what rows follow by themselves, commands/autoHeight.ts). */
  lines?: Map<string, { cols: Set<number>; rows: Set<number>; /** Columns whose style was set, with the one they had. */ fonts?: Map<number, number | undefined> }>
  /** Sheets whose SheetProps changed (merges, CF, freeze, name, ...). */
  sheetProps: Set<string>
  /** Sheets added/removed/reordered. */
  sheetList: boolean
  /** Defined names or workbook props changed. */
  names: boolean
  /** Links to other workbooks changed (their list, paths or values read from them); `names` is set too. */
  links?: boolean
  /** Structural operations, in order (insert/delete rows etc.). */
  structural: StructuralChange[]
  /**
   * The transaction failed and its changes were rolled back: the document is back where it
   * started, though the marks above describe the attempted changes (structural ones in their
   * forward direction).
   */
  rolledBack?: boolean
  /** Shown for a look only, or taken back again (see Workbook.tryOut): nothing to save, record or follow. */
  trial?: boolean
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
  /**
   * Optional takeover of formula-cell reference adjustment for a structural change. Return true
   * when the engine keeps formula references itself (id-based operands), so commands skip
   * rewriting every formula cell's text (CF, validation, charts, names are still adjusted as text).
   */
  adjustCellFormulas?(change: StructuralChange): boolean
  /**
   * Optional: every formula cell (any sheet) whose parsed references intersect `range` on
   * `sheetId`, as logical keys per sheet; null when unknown. Lets cut/paste re-point only the
   * dependents of the moved and overwritten blocks instead of re-tokenizing every formula.
   */
  formulaCellsReferencing?(sheetId: string, range: RangeAddress): { sheetId: string; keys: number[] }[] | null
  /**
   * Optional importer hint: the formula cells of `range` (one column, from `anchor` down) are
   * `anchorFormula` filled down (xlsx shared formulas). The engine may build them as one formula
   * group at its next rebuild; member cells may hold the anchor's text as a placeholder.
   */
  addFormulaGroupHint?(sheetId: string, anchor: CellAddress, range: RangeAddress, anchorFormula: string): void
  /**
   * Optional: before a sort permutes rows [top, top + perm.length) x [c1, c2] (see permuteRows), a
   * faster translate function for the moved formulas (the engine renders formula-group members from
   * their template instead of re-tokenizing); null: use translateFormula.
   */
  sortTranslator?(sheetId: string, top: number, c1: number, c2: number, perm: Int32Array): ((formula: string, fromRow: number, toRow: number, col: number) => string) | null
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
  /** Approximate memory the op keeps for undo/redo, in bytes (default OP_BYTES). Called after its first redo. */
  bytes?(): number
}

/** Assumed size of an op that does not report one (closures + a small snapshot). */
const OP_BYTES = 96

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
  /** Nothing up to and including this step can be undone (see Workbook.sealHistory). */
  sealed?: boolean
  /** Approximate memory held by the entry (sum of its ops' bytes). */
  bytes?: number
}

const entryBytes = (e: HistoryEntry): number => {
  let n = 64
  for (const op of e.ops) n += op.bytes ? op.bytes() : OP_BYTES
  return n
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
 * Run at the end of every outermost user / agent transaction, inside it: whatever a hook changes is
 * part of the same undo step (keeping table column names in step with their header cells). Not run
 * for imports, undo and redo.
 */
export const commitHooks: ((wb: Workbook, cs: ChangeSet) => void)[] = []
/** Run after such a step was calculated and told about; what a hook changes with `transactInto` still joins the step. */
export const settledHooks: ((wb: Workbook, cs: ChangeSet) => void)[] = []

export const CHART_SHEET_HAS_NO_CELLS = 'This sheet only holds a chart and has no cells. Choose a worksheet.'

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
  /** Other workbooks formulas refer to, by number ('[1]Sheet1'!A1 is the first); see links/. */
  links: readonly WorkbookLink[] = []
  /** Folder of the file, once there is one: what relative paths typed in formulas are relative to. */
  folder?: string
  /** What the web answered to WEBSERVICE and IMAGE, and the pictures in cells. */
  online = new Online()
  private ownProps: WorkbookProps = { calcMode: 'automatic', defaultFont: { name: 'Calibri', size: 11, scheme: 'minor' } }
  get props(): WorkbookProps { return this.ownProps }
  set props(p: WorkbookProps) {
    this.ownProps = p
    this.styles.setNormal(p.cellStyles?.find((s) => s.builtinId === 0)?.style)
  }
  engine: WorkbookEngine | null = null
  /**
   * Content of the opened file that the model does not represent (io/preserve). Set by the importer,
   * never edited; undefined when the file had none, and then nothing below costs anything.
   */
  preserved?: PreservedPackage
  /** Source data deleted under PivotTables that use it, by PivotTable id (see pivot/kept.ts). */
  readonly pivotData = new Map<string, KeptPivotData>()
  /** Row, column and sheet edits since import; only kept while `preserved` is set. */
  structuralLog: StructuralLogEntry[] | null = null

  private listeners = new Set<ChangeListener>()
  private undoStack: HistoryEntry[] = []
  private redoStack: HistoryEntry[] = []
  private current: { entry: HistoryEntry; cs: ChangeSet; depth: number } | null = null
  private suspendHistory = 0
  /** Identity of the state at the bottom of the undo stack. */
  private baseToken: object = {}
  maxHistory = 500
  /**
   * Undo + redo history is bounded by memory too: past this many (approximate) bytes the oldest
   * undo steps are dropped (the most recent step is always kept).
   */
  maxHistoryBytes = 128 * 2 ** 20
  private historyBytes = 0

  /** Approximate memory held by the undo and redo stacks, in bytes. */
  get historySize(): number {
    return this.historyBytes
  }

  private trimHistory(): void {
    if (this.group) return
    while (this.undoStack.length > this.maxHistory || (this.undoStack.length > 1 && this.historyBytes > this.maxHistoryBytes)) {
      const dropped = this.undoStack.shift()!
      this.historyBytes -= dropped.bytes ?? 0
      // The oldest reachable state is now the one right after the dropped entry.
      this.baseToken = dropped.token
    }
  }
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

  private mutationHooks = new Set<() => void>()

  /**
   * Run `fn` immediately before the next document mutation starts: an outermost transact()
   * (every recorded op), undo(), redo(), and the engine's own value writes (rebuild, recalculate,
   * an async rebuild slice). The document is still unchanged when it runs. A save snapshot uses it
   * to freeze what it has not encoded yet (snapshot isolation). Hooks stay registered until the
   * returned function is called.
   */
  onBeforeMutation(fn: () => void): () => void {
    this.mutationHooks.add(fn)
    return () => this.mutationHooks.delete(fn)
  }

  /** Called by every mutation entry point (and the engine) before anything changes. */
  beforeMutation(): void {
    this.endTrial()
    if (this.mutationHooks.size) for (const fn of [...this.mutationHooks]) fn()
  }

  /** Engine-owned formula text, or null (formula text lives in the cells). */
  private formulaProvider: FormulaProvider | null = null

  /**
   * Let the engine own formula text: every read of a formula cell from the store (getCell, get,
   * peek, iteration, cellsInRange, snapshots, snapshotBlock) compares the cell's stamp with
   * provider.revision(sheet) and, when it moved, re-reads provider.text(sheet, key) and caches it.
   * Bulk readers use textMany. With null, formula text is exactly what was written (the default).
   */
  setFormulaProvider(p: FormulaProvider | null): void {
    this.formulaProvider = p
    for (const sheet of this.sheets) this.attachProvider(sheet)
  }

  private attachProvider(sheet: Sheet): void {
    sheet.cells.setProvider(this.formulaProvider, sheet)
  }

  private emit(cs: ChangeSet): void {
    // Sheets added without insertSheet (importers push directly) pick the provider up here.
    if (this.formulaProvider) for (const sheet of this.sheets) if (sheet.cells.formulaProvider !== this.formulaProvider) this.attachProvider(sheet)
    try {
      this.engine?.onChange(cs)
    } catch (err) {
      console.error('engine.onChange failed', err)
    }
    for (const l of this.listeners) l(cs)
  }

  /** Log entries are pushed on do / redo and popped on undo, which is strictly last-in first-out. */
  private logged(op: Op, entry: () => StructuralLogEntry): Op {
    return {
      ...op,
      redo: () => { op.redo(); this.structuralLog?.push(entry()) },
      undo: () => { op.undo(); this.structuralLog?.pop() }
    }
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

  /** The sheet, for a change to its cells or lines: chart sheets have none. */
  private cellSheet(id: string): Sheet {
    const s = this.sheetOrThrow(id)
    if (s.props.chartSheet) throw new Error(CHART_SHEET_HAS_NO_CELLS)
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
    this.beforeMutation()
    const entry: HistoryEntry = { label, origin, ops: [], token: {} }
    const cs = emptyChangeSet(origin, label)
    this.current = { entry, cs, depth: 1 }
    let result: T
    try {
      result = fn()
      if (entry.ops.length && !this.suspendHistory && origin !== 'import') this.unguarded(() => { for (const hook of commitHooks) hook(this, cs) })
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
    if (this.trying) {
      if (!entry.ops.length) return result
      cs.trial = true
      this.emit(cs)
      this.tried = entry
      return result
    }
    if (entry.ops.length || entry.dropped) {
      if (!this.suspendHistory) {
        for (const e of this.redoStack) this.historyBytes -= e.bytes ?? 0
        this.redoStack = []
        entry.bytes = entryBytes(entry)
        this.historyBytes += entry.bytes
        const into = this.mergeInto
        if (into !== null && this.undoStack[this.undoStack.length - 1] === into) {
          // transactInto: join the step BEFORE trimming, so a small history never drops the edit
          // this continuation belongs to.
          for (const op of entry.ops) into.ops.push(op)
          into.token = entry.token
          into.bytes = (into.bytes ?? 0) + entry.bytes
        } else this.undoStack.push(entry)
        this.trimHistory()
        if (entry.sealed) this.clearHistory()
      } else {
        this.invalidateHistoryTokens()
      }
      this.emit(cs)
      if (!this.suspendHistory && !this.settling && origin !== 'import' && settledHooks.length) {
        this.settling = true
        try { this.unguarded(() => { for (const hook of settledHooks) hook(this, cs) }) } finally { this.settling = false }
      }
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
    if (this.current || this.suspendHistory || !top || top.token !== token || this.redoStack.length || (this.group && this.undoStack.length <= this.group.at)) return this.transact(label, fn, origin)
    this.mergeInto = top
    try {
      return this.transact(label, fn, origin)
    } finally {
      this.mergeInto = null
    }
  }
  /** The undo entry the running transactInto continues (merged at commit, before trimming). */
  private mergeInto: HistoryEntry | null = null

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

  private settling = false
  private trying = false
  private tried: HistoryEntry | null = null

  /**
   * Make a change for a look only (a preview): it is calculated and shown like any other, but it is
   * no undo step, leaves Undo, Redo and the saved state alone, and whatever changes the document
   * next takes it back first. Code that reads the document for keeps (saving, tools) calls endTrial.
   */
  tryOut(fn: () => void, origin: ChangeOrigin = 'user'): void {
    this.endTrial()
    if (this.current || this.group || this.suspendHistory) return
    this.trying = true
    try {
      this.transact('Preview', fn, origin)
    } finally {
      this.trying = false
    }
  }
  /** Take back what tryOut shows. */
  endTrial(): void {
    const entry = this.tried
    if (!entry || this.current) return
    this.tried = null
    for (const fn of [...this.mutationHooks]) fn()
    const cs = emptyChangeSet('undo', entry.label)
    cs.trial = true
    for (let i = entry.ops.length - 1; i >= 0; i--) {
      entry.ops[i].undo()
      entry.ops[i].mark(cs)
    }
    this.emit(cs)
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

  // ----- protection (model/protection.ts) -----------------------------------

  /** Password-protected edit ranges opened in this session. */
  readonly openRanges = new Set<string>()
  private trusted = 0

  /** Protection applies now: a user or Claude is making the change, not an import, undo or the app itself. */
  get guards(): boolean {
    if (this.trusted) return false
    const origin = this.current?.entry.origin ?? 'user'
    return origin === 'user' || origin === 'claude'
  }

  /**
   * Run changes that protection has already been checked for, or that merely follow from an allowed
   * one (formulas of a protected sheet that keep pointing at cells moved elsewhere).
   */
  unguarded<T>(fn: () => T): T {
    this.trusted++
    try {
      return fn()
    } finally {
      this.trusted--
    }
  }

  private locked(sheet: Sheet): boolean {
    return (sheet.props.protection?.enabled === true || this.props.final === true) && this.guards
  }
  private check(m: Mutation): void {
    if (this.guards) checkMutation(this, m)
  }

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

  /** Set while the steps of a saved action run (see beginGroup). */
  private group: { at: number; redo: HistoryEntry[]; lost: boolean } | null = null

  /**
   * Several undo steps that become one (a saved action): each commits by itself, so that the next
   * one sees calculated values, until endGroup joins them or cancelGroup takes them back.
   */
  beginGroup(): void {
    if (this.group || this.current || this.suspendHistory) throw new Error('Another action is still running.')
    this.group = { at: this.undoStack.length, redo: this.redoStack, lost: false }
  }
  get inGroup(): boolean {
    return this.group !== null
  }
  /** Join the steps since beginGroup into one. False: nothing was changed. */
  endGroup(label: string, origin: ChangeOrigin = 'user'): boolean {
    const g = this.group
    if (!g) return false
    this.group = null
    const steps = this.undoStack.splice(g.at)
    const last = steps[steps.length - 1]
    if (!last) return false
    const ops: Op[] = []
    for (const s of steps) for (const op of s.ops) ops.push(op)
    this.undoStack.push({ label, origin, ops, token: last.token, bytes: steps.reduce((n, s) => n + (s.bytes ?? 0), 0) })
    this.trimHistory()
    return true
  }
  /** Take back everything since beginGroup; Redo is again what it was. */
  cancelGroup(): void {
    const g = this.group
    if (!g) return
    if (this.endGroup('Cancelled action')) {
      this.undo()
      const undone = this.redoStack.pop()
      this.historyBytes -= undone?.bytes ?? 0
      this.redoStack = g.redo
      for (const e of g.redo) this.historyBytes += e.bytes ?? 0
    }
    if (g.lost) throw new Error('Part of the action could not be taken back.')
  }

  undo(): boolean {
    if (this.group) return false
    if (!this.undoStack.length) return false
    this.beforeMutation()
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
    if (this.group) return false
    if (!this.redoStack.length) return false
    this.beforeMutation()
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

  /**
   * Renumber every sheet's row / column ids densely (after a long session of structural edits the
   * id space and the id -> position tables grow). Needs an empty history, since undo entries hold
   * ids: call after load or clearHistory. Emits a sheet-list change so the engine rebuilds.
   * Returns the number of sheets compacted.
   */
  compactIds(): number {
    if (this.canUndo || this.canRedo || this.current) throw new Error('compactIds needs an empty undo history')
    let n = 0
    for (const sheet of this.sheets) if (sheet.compactIds()) n++
    if (n) {
      const cs = emptyChangeSet('system', 'Compact ids')
      cs.sheetList = true
      for (const sheet of this.sheets) cs.layout.add(sheet.id), cs.sheetProps.add(sheet.id)
      this.emit(cs)
    }
    return n
  }

  /**
   * Inside a transaction: it becomes final, and the steps before it too. For passwords, which Undo
   * must not get around.
   */
  sealHistory(): void {
    if (this.current) this.current.entry.sealed = true
  }

  clearHistory(): void {
    // The state itself is unchanged, so a save point taken before clearing stays valid.
    this.baseToken = this.historyToken
    this.undoStack = []
    this.redoStack = []
    this.historyBytes = 0
    if (this.group) Object.assign(this.group, { at: 0, redo: [], lost: true })
  }

  // ----- cell mutations -----------------------------------------------------

  /** Set (or clear with `undefined`) a cell's user data. */
  setCell(sheetId: string, row: number, col: number, data: CellData | undefined): void {
    const sheet = this.cellSheet(sheetId)
    checkCell(row, col)
    const key = cellKey(row, col)
    // peek: comparing (or a no-op write) never turns a typed cell into an object
    const prev = sheet.cells.peek(key)
    const before: CellData | undefined = prev ? toCellData(prev) : undefined
    const after = data && !isEmptyData(data) ? { ...data } : undefined
    // Formatting of parts of a text ends with that text.
    if (this.styles.hasRich && after?.styleId) {
      const style = this.styles.get(after.styleId), fits = styleForValue(style, after.value, after.formula)
      if (fits !== style) after.styleId = this.ownStyleId(sheet, row, col, this.styles.intern(fits as CellStyle)) || undefined
    }
    if (sameData(before, after)) return
    if (this.locked(sheet)) this.check({ kind: 'cell', sheet, row, col, content: !sameData(before && { ...before, styleId: 0 }, after && { ...after, styleId: 0 }) && !(blank(before) && blank(after)) })
    const write = (d: CellData | undefined) => {
      if (!d) sheet.cells.delete(key)
      else {
        const existing = sheet.cells.peek(key)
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
      mark: (cs) => markCell(cs, sheetId, key),
      bytes: () => OP_BYTES + cellDataBytes(before) + cellDataBytes(after)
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
        if (cell && cell.formula !== undefined) {
          cell.formula = fs[i]
          // The text is the cell's data as saved: the band's revision must move (incremental save).
          sheet.cells.noteWrite(keys[i])
        }
      }
      now = undefined
    }
    let bytes = 64 + keys.length * 24
    for (let i = 0; i < keys.length; i++) bytes += (formulas[i].length + (before[i]?.length ?? 0)) * 2
    this.record({ redo: () => write(formulas), undo: () => write(before), mark: (cs) => cs.layout.add(sheetId), bytes: () => bytes })
  }

  /**
   * Reorder whole rows of a block: within columns [c1, c2], the cell at logical row
   * `top + perm[i]` moves to row `top + i`. The result, its undo and redo are exactly what calling
   * `setCell(toCellData(moved cell))` at every destination of the block would give — moved
   * formulas get `translate(formula, fromRow, toRow, col)`, engine-spilled cells become empty or
   * style-only, positions whose data does not change are never written — but it is ONE undo op.
   * Plain value cells move as the same objects, so the op keeps the permutation, change flags and
   * only the cells it had to build (formulas, spills) instead of per-cell snapshots.
   */
  permuteRows(
    sheetId: string,
    top: number,
    c1: number,
    c2: number,
    perm: Int32Array,
    translate?: (formula: string, fromRow: number, toRow: number, col: number) => string
  ): void {
    const sheet = this.sheetOrThrow(sheetId)
    const n = perm.length
    if (!n || c2 < c1) return
    if (this.locked(sheet)) this.check({ kind: 'other', sheet })
    if (!(Number.isInteger(top) && top >= 0 && top + n <= MAX_ROWS && Number.isInteger(c1) && c1 >= 0 && Number.isInteger(c2) && c2 < MAX_COLS))
      throw new RangeError('permuteRows: block out of range')
    const inv = new Int32Array(n).fill(-1)
    for (let i = 0; i < n; i++) {
      const q = perm[i]
      if (!(q >= 0 && q < n) || inv[q] !== -1) throw new RangeError('permuteRows: not a permutation')
      inv[q] = i
    }
    const cells = sheet.cells
    // (the current table at each use: compactStrings replaces it, and undo / redo run later)
    const strings = { get list() { return cells.strings.list }, id: (s: string) => cells.strings.id(s) }
    const rids = sheet.rows.slice(top, top + n)
    const cids = sheet.cols.slice(c1, c2 + 1)
    const bottom = top + n - 1
    // Scratch for one column's raw slots, reused across columns and by every redo / undo.
    // (Released between redo / undo so the history entry does not keep them.)
    let tg = new Uint8Array(n)
    let nm = new Float64Array(n)
    let st = new Int32Array(n)
    let ob = new Array<Cell | undefined>(n)
    const scratch = (on: boolean) => {
      tg = new Uint8Array(on ? n : 0)
      nm = new Float64Array(on ? n : 0)
      st = new Int32Array(on ? n : 0)
      ob = new Array<Cell | undefined>(on ? n : 0)
    }
    /** Per original position: its slot may move as itself (non-empty plain value, or formula object). */
    const mv = new Uint8Array(n)
    /** Positions the typed fast compare could not decide. */
    const slow = new Int32Array(n)
    const va: Cell = { value: null }
    const vb: Cell = { value: null }
    /** A Cell view of scratch slot p (typed slots fill `into`, which only ever holds a value and style). */
    const view = (p: number, into: Cell): Cell | undefined => {
      const t = tg[p]
      if (t === T_EMPTY) return undefined
      if (t === T_OBJ) return ob[p]
      into.value = typedValue(t, nm[p], strings.list)
      into.styleId = st[p] || undefined
      return into
    }
    // CSE array rectangles crossing the block: the engine overwrites any value cell inside one in
    // place, so no value moves as itself from or into them (only chunks holding objects are walked).
    let rects: number[] | null = null
    cells.forEachObject((c) => {
      const ar = c.arrayRange
      if (!ar) return
      const ra = Math.max(top, Math.min(ar.start.row, ar.end.row))
      const rb = Math.min(bottom, Math.max(ar.start.row, ar.end.row))
      const ca = Math.max(c1, Math.min(ar.start.col, ar.end.col))
      const cb = Math.min(c2, Math.max(ar.start.col, ar.end.col))
      if (ra <= rb && ca <= cb) (rects ??= []).push(ra - top, ca, rb - top, cb)
    })
    /** Per position of the current column: inside a CSE array rectangle (null: none crosses it). */
    let inArray: Uint8Array | null = null
    const cols: PermCol[] = []
    const flagCols: Uint8Array[] = []
    let count = 0
    for (let j = 0; j < cids.length; j++) {
      cells.readRaw(cids[j], rids, tg, nm, st, ob)
      const col = c1 + j
      inArray = null
      if (rects !== null) {
        const rs: number[] = rects
        for (let x = 0; x < rs.length; x += 4) {
          if (col < rs[x + 1] || col > rs[x + 3]) continue
          inArray ??= new Uint8Array(n)
          inArray.fill(1, rs[x], rs[x + 2] + 1)
        }
      }
      const flags = new Uint8Array(n)
      // The redo / undo sources share the flags array (bits 2..5), so history holds one byte per slot.
      const how = flags
      const pc: PermCol = { flags, how, changed: 0, fNew: null, fOld: null, next: null, nextObj: null, orig: null, origObj: null }
      markMovable(tg, nm, st, ob, strings.list, mv, n)
      const nSlow = compareTyped(perm, tg, nm, st, mv, flags, n, slow)
      for (let x = 0; x < nSlow; x++) {
        const i = slow[x]
        const q = perm[i]
        const s = view(q, va)
        const dest = q === i ? s : view(i, vb)
        let f = s?.formula
        if (f !== undefined && translate && q !== i) f = translate(f, top + q, top + i, col)
        if ((s === dest && isPlainCell(s) && !isEmptyCell(s)) || sameMovedData(dest, s, f)) continue
        flags[i] = CHANGED
        // Only changed positions keep their text (a same-row formula usually translates to itself).
        if (f !== s?.formula) (pc.fNew ??= new Array<string | undefined>(n))[i] = f
      }
      for (let i = 0; i < n; i++) {
        if (!(flags[i] & CHANGED)) continue
        count++
        pc.changed++
        const q = perm[i]
        // A slot moves as itself when its own position is rewritten too (so it never sits twice),
        // and only where the engine cannot rewrite it in place (see markMovable).
        const m = mv[q]
        if (flags[q] & CHANGED && (m === MV_ANY || (m === MV_PLAIN && plainSlot(tg, ob, i) && (inArray === null || !(inArray[i] | inArray[q]))))) {
          flags[i] |= REUSED
          how[i] |= R_MOVE
          continue
        }
        const t = tg[q]
        if (t === T_EMPTY) how[i] |= R_EMPTY
        else if (t !== T_OBJ) {
          if (typedEmpty(t, nm[q], st[q], strings.list)) how[i] |= R_EMPTY
          else {
            how[i] |= R_TYPED
            saveTyped((pc.next ??= newSaved(n)), i, t, nm[q], st[q], strings.list)
          }
        } else {
          const s = ob[q]!
          const f = pc.fNew?.[i] ?? s.formula
          const c = rebuildCell(movedData(s, f), view(i, vb))
          if (c === undefined) how[i] |= R_EMPTY
          else {
            how[i] |= R_OBJ
            ;(pc.nextObj ??= new Map()).set(i, c)
          }
        }
      }
      for (let i = 0; i < n; i++) {
        if (!(flags[i] & CHANGED)) continue
        // Undo finds an original that moved as itself where it went; anything else is kept.
        if (flags[inv[i]] & REUSED) {
          how[i] |= U_MOVE
          if (tg[i] === T_OBJ && ob[i]!.formula !== undefined) (pc.fOld ??= new Array<string | undefined>(n))[i] = ob[i]!.formula
          continue
        }
        const t = tg[i]
        if (t === T_EMPTY) how[i] |= U_EMPTY
        else if (t === T_OBJ) {
          how[i] |= U_OBJ
          ;(pc.origObj ??= new Map()).set(i, ob[i])
        } else {
          how[i] |= U_TYPED
          saveTyped((pc.orig ??= newSaved(n)), i, t, nm[i], st[i], strings.list)
        }
      }
      cols.push(pc)
      flagCols.push(flags)
    }
    ob.fill(undefined)
    // Nothing changes (already sorted, blanks only, equal rows): like setCell, record nothing.
    if (!count) return
    /** Rewrite one column: redo takes position i's data from perm[i], undo from inv[i] (or what was kept). */
    const apply = (j: number, undo: boolean) => {
      const pc = cols[j]
      // A column the permutation does not change is never read or written again.
      if (!pc.changed) return
      const { flags, how } = pc
      const cid = cids[j]
      cells.readRaw(cid, rids, tg, nm, st, ob)
      const moveKind = undo ? U_MOVE : R_MOVE
      const mask = undo ? U_MASK : R_MASK
      // Formula objects moving as themselves get their new text and (setCell semantics) a cached
      // value only where the same formula already was. Decided before any object is touched.
      const fixes: [Cell, string, CellValue][] = []
      for (let i = 0; i < n; i++) {
        if (!(flags[i] & CHANGED) || (how[i] & mask) !== moveKind) continue
        const p = undo ? inv[i] : perm[i]
        if (tg[p] !== T_OBJ) continue
        const o = ob[p]!
        if (o.formula === undefined) continue
        const text = (undo ? pc.fOld?.[i] : pc.fNew?.[i]) ?? o.formula
        const here = tg[i] === T_OBJ ? ob[i] : undefined
        fixes.push([o, text, here !== undefined && here.formula === text ? here.value : null])
      }
      // What those objects held before the fixes: an undo that restores a kept original over one of
      // them compares against the data that was there (setCell's undo sees the cell redo left).
      let before: Map<Cell, Cell> | null = null
      for (const [o, text, v] of fixes) {
        if (undo) (before ??= new Map()).set(o, { value: o.value, formula: o.formula })
        o.formula = text
        o.value = v
      }
      let lost = false
      for (let i = 0; i < n; i++) {
        if (!(flags[i] & CHANGED)) continue
        const rid = rids[i]
        const k = how[i] & mask
        if (k === moveKind) {
          const p = undo ? inv[i] : perm[i]
          if (cells.writeRaw(rid, cid, tg[p], nm[p], st[p], ob[p])) lost = true
        } else if (k === (undo ? U_EMPTY : R_EMPTY)) {
          if (cells.writeRaw(rid, cid, T_EMPTY, 0, 0, undefined)) lost = true
        } else if (k === (undo ? U_TYPED : R_TYPED)) {
          const sv = undo ? pc.orig! : pc.next!
          const t = sv.tags[i]
          cells.writeRaw(rid, cid, t, t === T_STR ? strings.id(sv.strs[i]!) : sv.nums[i], sv.styles[i], undefined)
        } else if (!undo) cells.writeRaw(rid, cid, T_OBJ, 0, 0, pc.nextObj!.get(i))
        else {
          // The original object (off the sheet since redo), written back as setCell's undo would.
          const o = pc.origObj!.get(i)!
          const cur = view(i, vb)
          const here = (cur !== undefined && before?.get(cur)) || cur
          let c: Cell | undefined = o
          if (o.formula !== undefined && o.spillParent === undefined) o.value = here?.formula !== undefined && here.formula === o.formula ? here.value : null
          else if (!isPlainCell(o)) c = rebuildCell(toCellData(o), here)
          if (cells.writeRaw(rid, cid, c === undefined ? T_EMPTY : T_OBJ, 0, 0, c)) lost = true
        }
      }
      cells.blockWritten(cid, top, bottom, lost)
      ob.fill(undefined)
    }
    let undone = false
    let held = -1
    this.record({
      redo: () => {
        undone = false
        if (tg.length !== n) scratch(true)
        for (let j = 0; j < cids.length; j++) apply(j, false)
        scratch(false)
      },
      undo: () => {
        undone = true
        if (tg.length !== n) scratch(true)
        for (let j = 0; j < cids.length; j++) apply(j, true)
        scratch(false)
      },
      bytes: () => {
        if (held >= 0) return held
        // perm, inv, row ids; per column flags + how; kept slots, objects and formula texts.
        let b = 256 + n * 12
        for (const c of cols) {
          b += n
          if (c.next) b += 21 * n
          if (c.orig) b += 21 * n
          b += ((c.nextObj?.size ?? 0) + (c.origObj?.size ?? 0)) * 96
          for (const a of [c.fNew, c.fOld, c.next?.strs, c.orig?.strs]) {
            if (!a) continue
            b += 8 * n
            for (const s of a) if (s !== undefined) b += 16 + 2 * s.length
          }
        }
        return (held = b)
      },
      mark: (cs) => {
        // In the order per-cell setCell ops would have marked them: row by row, reversed by undo.
        if (!cs.cells.get(sheetId) && count > 4096) {
          cs.cells.set(sheetId, new BlockKeySet(top, c1, n, flagCols, CHANGED, count, undone))
          return
        }
        const m = flagCols.length
        if (undone) {
          for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) if (flagCols[j][i] & CHANGED) markCell(cs, sheetId, cellKey(top + i, c1 + j))
        } else {
          for (let i = 0; i < n; i++) for (let j = 0; j < m; j++) if (flagCols[j][i] & CHANGED) markCell(cs, sheetId, cellKey(top + i, c1 + j))
        }
      }
    })
  }

  /**
   * Bulk-load cells into a sheet of a FRESH workbook (file import): no undo closures, no change
   * events (callers rebuild the engine afterwards, as after any import). Refuses once the workbook
   * has history, since the writes could not be undone.
   */
  bulkLoadCells(sheetId: string, keys: ArrayLike<number>, cells: Cell[]): void {
    if (this.canUndo || this.canRedo) throw new Error('bulkLoadCells is only for fresh workbooks (file import)')
    this.sheetOrThrow(sheetId).loadCells(keys, cells)
  }

  /** Convenience: change only the style id of a cell, keeping its content. */
  setCellStyleId(sheetId: string, row: number, col: number, styleId: number): void {
    const sheet = this.sheetOrThrow(sheetId)
    checkCell(row, col)
    const cell = sheet.cells.peek(cellKey(row, col))
    const data: CellData = cell ? toCellData(cell) : { value: null }
    data.styleId = this.ownStyleId(sheet, row, col, styleId) || undefined
    if (!this.locked(sheet)) return this.setCell(sheetId, row, col, data)
    const before = sheet.styleIdAt(row, col)
    if (before === styleId) return
    this.check({ kind: 'style', sheet, before, after: styleId })
    this.unguarded(() => this.setCell(sheetId, row, col, data))
  }

  /**
   * The style id to store ON a cell whose formatting should be `styleId`. Default formatting (0)
   * inside a formatted row or column must override that line style (Excel: format B5 back to
   * Normal in a bold column B, B5 stays not bold), so it becomes the explicit-default id there.
   */
  ownStyleId(sheet: Sheet, row: number, col: number, styleId: number): number {
    if (styleId) return styleId
    return sheet.rowStyles.get(row) || sheet.colStyles.get(col) ? this.styles.explicitDefault() : 0
  }

  // ----- layout mutations ---------------------------------------------------

  setRowHeight(sheetId: string, row: number, height: number | undefined): void {
    checkLine('row', row)
    this.setMapEntry(sheetId, (s) => s.rowHeights, row, height, 'layout', (sheet) => ({ kind: 'rowSize', sheet }))
  }

  /** `fitted`: made wide enough for a number, not a width of the user's (see Sheet.bestFit). */
  setColWidth(sheetId: string, col: number, width: number | undefined, fitted = false): void {
    checkLine('col', col)
    this.setSetEntry(sheetId, (s) => s.bestFit, col, fitted && width !== undefined, 'colSize')
    this.setMapEntry(sheetId, (s) => s.colWidths, col, width, 'layout', (sheet) => ({ kind: 'colSize', sheet }))
  }

  setRowStyle(sheetId: string, row: number, styleId: number | undefined): void {
    checkLine('row', row)
    this.setMapEntry(sheetId, (s) => s.rowStyles, row, styleId || undefined, 'layout', (sheet) => ({ kind: 'style', sheet, before: sheet.rowStyles.get(row), after: styleId }))
  }

  setColStyle(sheetId: string, col: number, styleId: number | undefined): void {
    checkLine('col', col)
    this.setMapEntry(sheetId, (s) => s.colStyles, col, styleId || undefined, 'layout', (sheet) => ({ kind: 'style', sheet, before: sheet.colStyles.get(col), after: styleId }))
  }

  setRowHidden(sheetId: string, row: number, hidden: boolean): void {
    checkLine('row', row)
    const sheet = this.cellSheet(sheetId), tail = sheet.props.hiddenFrom
    if (!hidden && tail !== undefined && row >= tail) return this.setRowsHidden(sheetId, row, row, false)
    this.setSetEntry(sheetId, (s) => s.hiddenRows, row, hidden, 'rowSize')
  }

  /** Hide or show many rows; "all the rest" of a sheet is one setting, as in files. */
  setRowsHidden(sheetId: string, from: number, to: number, hidden: boolean): void {
    checkLine('row', from)
    checkLine('row', to)
    const sheet = this.cellSheet(sheetId), last = MAX_ROWS - 1, tail = sheet.props.hiddenFrom, set = (r: number, on: boolean) => this.setSetEntry(sheetId, (s) => s.hiddenRows, r, on, 'rowSize')
    if (hidden) {
      if (to === last) return this.setSheetProp(sheetId, 'hiddenFrom', Math.min(from, tail ?? last))
      for (let r = from; r <= Math.min(to, (tail ?? MAX_ROWS) - 1); r++) set(r, true)
      return
    }
    if (tail !== undefined && to >= tail) {
      this.setSheetProp(sheetId, 'hiddenFrom', to === last ? undefined : to + 1)
      for (let r = tail; r < from; r++) set(r, true)
    }
    if (to - from < sheet.hiddenRows.size) for (let r = from; r <= to; r++) set(r, false)
    else for (const r of [...sheet.hiddenRows]) if (r >= from && r <= to) set(r, false)
  }

  setColHidden(sheetId: string, col: number, hidden: boolean): void {
    checkLine('col', col)
    this.setSetEntry(sheetId, (s) => s.hiddenCols, col, hidden, 'colSize')
  }

  setComment(sheetId: string, row: number, col: number, comment: Comment | undefined): void {
    checkCell(row, col)
    this.setMapEntry(sheetId, (s) => s.comments, cellKey(row, col), comment, 'cell', (sheet) => ({ kind: 'comment', sheet }))
  }

  setHyperlink(sheetId: string, row: number, col: number, link: Hyperlink | undefined): void {
    checkCell(row, col)
    this.setMapEntry(sheetId, (s) => s.hyperlinks, cellKey(row, col), link, 'cell', (sheet) => ({ kind: 'link', sheet, row, col }))
  }

  private setMapEntry<V>(
    sheetId: string,
    pick: (s: Sheet) => Map<number, V>,
    key: number,
    value: V | undefined,
    kind: 'layout' | 'cell',
    mutation: (sheet: Sheet) => Mutation
  ): void {
    const sheet = this.cellSheet(sheetId)
    const map = pick(sheet)
    const before = map.get(key)
    if (before === value) return
    if (this.locked(sheet)) this.check(mutation(sheet))
    const write = (v: V | undefined) => (v === undefined ? map.delete(key) : map.set(key, v))
    this.record({
      redo: () => write(value),
      undo: () => write(before),
      mark: (cs) => {
        if (kind !== 'layout') return markCell(cs, sheetId, key)
        cs.layout.add(sheetId)
        if ((map as unknown) === sheet.colWidths || (map as unknown) === sheet.rowStyles || (map as unknown) === sheet.colStyles) {
          let l = (cs.lines ??= new Map()).get(sheetId)
          if (!l) cs.lines.set(sheetId, (l = { cols: new Set<number>(), rows: new Set<number>() }))
          if ((map as unknown) === sheet.colStyles) { if (!l.fonts?.has(key)) (l.fonts ??= new Map()).set(key, before as number | undefined) } else ((map as unknown) === sheet.colWidths ? l.cols : l.rows).add(key)
        }
      },
      bytes: () => OP_BYTES + approxBytes(before) + approxBytes(value)
    })
  }

  private setSetEntry(sheetId: string, pick: (s: Sheet) => Set<number>, key: number, present: boolean, kind: 'rowSize' | 'colSize'): void {
    const sheet = this.cellSheet(sheetId)
    const set = pick(sheet)
    if (set.has(key) === present) return
    if (this.locked(sheet)) this.check({ kind, sheet })
    const write = (p: boolean) => (p ? set.add(key) : set.delete(key))
    this.record({ redo: () => write(present), undo: () => write(!present), mark: (cs) => cs.layout.add(sheetId) })
  }

  // ----- sheet mutations ----------------------------------------------------

  setSheetProp<K extends keyof SheetProps>(sheetId: string, key: K, value: SheetProps[K]): void {
    const sheet = this.sheetOrThrow(sheetId)
    const before = sheet.props[key]
    if (before === value) return
    if (this.locked(sheet) || this.props.protection?.structure) this.check({ kind: 'prop', sheet, key, before, after: value })
    this.record({
      redo: () => {
        sheet.props = { ...sheet.props, [key]: value }
      },
      undo: () => {
        sheet.props = { ...sheet.props, [key]: before }
      },
      mark: (cs) => cs.sheetProps.add(sheetId),
      bytes: () => OP_BYTES + approxBytes(before) + approxBytes(value)
    })
  }

  /** Low-level add. Prefer commands.addSheet (handles unique naming). */
  insertSheet(sheet: Sheet, index = this.sheets.length): void {
    this.checkStructure()
    this.attachProvider(sheet)
    this.record(this.logged({
      redo: () => this.sheets.splice(index, 0, sheet),
      undo: () => {
        const i = this.sheets.indexOf(sheet)
        if (i >= 0) this.sheets.splice(i, 1)
      },
      mark: (cs) => {
        cs.sheetList = true
        cs.sheetProps.add(sheet.id)
      }
    }, () => ({ t: 'insert', id: sheet.id, name: sheet.name, index })))
  }

  private checkStructure(): void {
    if (this.props.protection?.structure || this.props.final) this.check({ kind: 'structure' })
  }

  /** Low-level remove. Prefer commands.deleteSheet (adjusts formulas). */
  removeSheet(sheetId: string): void {
    this.checkStructure()
    const sheet = this.sheetOrThrow(sheetId)
    const index = this.sheets.indexOf(sheet)
    this.record(this.logged({
      redo: () => {
        const i = this.sheets.indexOf(sheet)
        if (i >= 0) this.sheets.splice(i, 1)
      },
      undo: () => this.sheets.splice(index, 0, sheet),
      mark: (cs) => {
        cs.sheetList = true
        cs.sheetProps.add(sheetId)
      },
      // While deleted, the whole sheet lives only in the history.
      bytes: () => OP_BYTES + sheetBytes(sheet)
    }, () => ({ t: 'remove', id: sheetId, name: sheet.name })))
  }

  moveSheet(sheetId: string, toIndex: number): void {
    const sheet = this.sheetOrThrow(sheetId)
    const from = this.sheets.indexOf(sheet)
    if (from === toIndex) return
    this.checkStructure()
    const move = (a: number, b: number) => {
      this.sheets.splice(a, 1)
      this.sheets.splice(b, 0, sheet)
    }
    this.record(this.logged({ redo: () => move(from, toIndex), undo: () => move(toIndex, from), mark: (cs) => (cs.sheetList = true) }, () => ({ t: 'move', id: sheetId, to: toIndex })))
  }

  // ----- names & workbook props --------------------------------------------

  setNames(names: DefinedName[]): void {
    const before = this.names
    if (this.props.final && this.guards) throw new Error(MARKED_FINAL)
    this.record({ redo: () => (this.names = names), undo: () => (this.names = before), mark: (cs) => (cs.names = true), bytes: () => OP_BYTES + approxBytes(before) + approxBytes(names) })
  }

  setLinks(links: readonly WorkbookLink[]): void {
    const before = this.links
    if (this.props.final && this.guards) throw new Error(MARKED_FINAL)
    // `names`: every formula that uses them is compiled and calculated again.
    this.record({ redo: () => (this.links = links), undo: () => (this.links = before), mark: (cs) => { cs.links = true; cs.names = true }, bytes: () => OP_BYTES + linkBytes(before) + linkBytes(links) })
  }

  /** The theme colours and theme fonts refer to. */
  get theme(): WorkbookTheme {
    return this.props.theme ?? DEFAULT_THEME
  }
  /** The real colour ("#RRGGBB") of a colour of the model. */
  color(c: string): string
  color(c: string | undefined): string | undefined
  color(c: string | undefined): string | undefined {
    return resolveColor(c, this.theme.colors)
  }
  /** A style for drawing, with theme colours and fonts filled in; never store it back. */
  shownStyle(id: number | undefined): FrozenStyle {
    return resolveStyle(this.styles.get(id), this.theme)
  }

  setWorkbookProps(props: WorkbookProps): void {
    const before = this.props
    if (this.guards) {
      if (before.final && props.final) throw new Error(MARKED_FINAL)
      if (hasPassword(before.protection) && JSON.stringify(before.protection) !== JSON.stringify(props.protection)) throw new Error(NEEDS_PASSWORD)
    }
    this.record({ redo: () => (this.props = props), undo: () => (this.props = before), mark: (cs) => (cs.names = true), bytes: () => OP_BYTES + approxBytes(before) + approxBytes(props) })
  }

  /**
   * How the windows show the workbook, taken down when it is saved. Not a change of the document: no
   * undo step, nothing to calculate, allowed in a workbook marked as final.
   */
  setWindows(windows: BookWindow[] | undefined): void {
    const { windows: _, ...rest } = this.props
    // Not through the setter: styles have nothing to do with it (and may not be read to their end yet).
    this.ownProps = windows ? { ...rest, windows } : rest
  }

  // ----- structural primitives ---------------------------------------------

  /**
   * Insert `count` empty rows/cols at index `at`, shifting everything at/after `at` (cells, sizes,
   * hidden flags, row/col styles, comments, links). An order edit on permanent line ids: no stored
   * data moves, and undo only replays the id edit (bytes per inserted line, not snapshots).
   * Does NOT rewrite formulas, merges, CF etc. — `commands.insertRows` does that.
   */
  insertBand(sheetId: string, axis: 'row' | 'col', at: number, count: number): StructuralChange | undefined {
    const sheet = this.cellSheet(sheetId)
    const order = sheet.order(axis)
    checkBand(axis, at, count, order.length)
    count = Math.min(count, order.length - at)
    if (count <= 0) return undefined
    this.checkIds(sheet, axis, count)
    if (this.locked(sheet)) this.check({ kind: 'band', sheet, axis, at, count, insert: true })
    const change: StructuralChange =
      axis === 'row' ? { kind: 'insertRows', sheetId, at, count } : { kind: 'insertCols', sheetId, at, count }
    let ids: Int32Array | null = null
    let dropped: Int32Array | null = null
    let droppedData: LineData | null = null
    this.record(this.logged({
      redo: () => {
        if (!ids) change.ids = ids = order.allocate(count)
        const r = sheet.insertLines(axis, at, ids)
        dropped = r.dropped
        droppedData = r.droppedData
        ;(change as { dropped?: Int32Array }).dropped = dropped ?? new Int32Array(0)
      },
      undo: () => {
        sheet.removeLines(axis, at, count, dropped!, droppedData!)
      },
      bytes: () => 128 + count * 8 + (droppedData ? lineDataBytes(droppedData) : 0),
      mark: (cs) => markStructural(cs, sheetId, change)
    }, () => ({ t: 'change', change: { kind: change.kind, sheetId, at, count } as StructuralChange })))
    return change
  }

  /**
   * Delete rows/cols [at, at+count). Their ids leave the order; their data is taken out and held by
   * the undo entry (released when the entry is dropped), and comes back unchanged on undo.
   */
  deleteBand(sheetId: string, axis: 'row' | 'col', at: number, count: number): StructuralChange | undefined {
    const sheet = this.cellSheet(sheetId)
    const order = sheet.order(axis)
    checkBand(axis, at, count, order.length)
    count = Math.min(count, order.length - at)
    if (count <= 0) return undefined
    this.checkIds(sheet, axis, count)
    if (this.locked(sheet)) this.check({ kind: 'band', sheet, axis, at, count, insert: false })
    const change: StructuralChange =
      axis === 'row' ? { kind: 'deleteRows', sheetId, at, count } : { kind: 'deleteCols', sheetId, at, count }
    let tail: Int32Array | null = null
    let removed: Int32Array | null = null
    let removedData: LineData | null = null
    this.record(this.logged({
      redo: () => {
        if (!tail) tail = order.allocate(count)
        const r = sheet.removeLines(axis, at, count, tail)
        change.ids = removed = r.removed
        removedData = r.removedData
      },
      undo: () => {
        sheet.insertLines(axis, at, removed!, removedData!)
      },
      bytes: () => 128 + count * 8 + (removedData ? lineDataBytes(removedData) : 0),
      mark: (cs) => markStructural(cs, sheetId, change)
    }, () => ({ t: 'change', change: { kind: change.kind, sheetId, at, count } as StructuralChange })))
    return change
  }

  /**
   * Make sure `count` fresh ids can be issued on `axis` of a sheet (an insert or delete of `count`
   * lines issues that many). Column ids must stay below the physical-key radix (PHYS_COLS) and row
   * ids below 2^31. When the id space is exhausted and nothing holds old ids (empty undo history,
   * no open transaction), the ids are compacted first (compactIds: the engine rebuilds). Otherwise
   * throws an IdSpaceError, before anything changes. Commands call this before their transaction.
   */
  reserveIds(sheetId: string, axis: 'row' | 'col', count: number): void {
    const sheet = this.cellSheet(sheetId)
    if (sheet.order(axis).canAllocate(count)) return
    if (!this.current && !this.canUndo && !this.canRedo) {
      this.compactIds()
      if (sheet.order(axis).canAllocate(count)) return
    }
    this.checkIds(sheet, axis, count)
  }

  /** Throw (before mutating) when `count` more ids cannot be issued on the sheet's `axis`. */
  private checkIds(sheet: Sheet, axis: 'row' | 'col', count: number): void {
    if (sheet.order(axis).canAllocate(count)) return
    throw new IdSpaceError(
      `Sheet "${sheet.name}" has used up its internal ${axis === 'row' ? 'row' : 'column'} identifiers after many insert and delete operations. ` +
        'Save, close and reopen the workbook to continue (reopening resets them).'
    )
  }

  /** Record a structural change marker with no data effect (e.g. rename/move notifications for the engine). */
  noteStructural(change: StructuralChange): void {
    const op: Op = { redo: () => {}, undo: () => {}, mark: (cs) => cs.structural.push(change) }
    // A deleted sheet is logged by removeSheet.
    this.record(change.kind === 'deleteSheet' ? op : this.logged(op, () => ({ t: 'change', change })))
  }

  /** Record that sheet `to` (just inserted) is a copy of `from`, so preserved content is copied too. */
  noteCopy(from: string, to: string): void {
    this.record(this.logged({ redo: () => {}, undo: () => {}, mark: () => {} }, () => ({ t: 'copy', from, to })))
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

/**
 * A value that is no data at all (a cell holding only it, with no formula or style, is removed).
 * Only null: an empty-text cell ('') exists, like Excel's (ISBLANK is FALSE, COUNTA counts it).
 * Callers that mean "clear" pass null (parseInput('') gives null).
 */
const isEmptyValue = (v: CellValue): boolean => v === null

function isEmptyData(d: CellData): boolean {
  return isEmptyValue(d.value) && d.formula === undefined && !d.styleId && !d.arrayRange
}

/** No content (perhaps formatting). */
const blank = (d: CellData | undefined): boolean => !d || (isEmptyValue(d.value) && d.formula === undefined && !d.arrayRange)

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

// ----- permuteRows helpers (allocation-free versions of toCellData / sameData / setCell's write) ----

const isPlainCell = (c: Cell | undefined): c is Cell => c !== undefined && c.formula === undefined && c.spillParent === undefined

/** toCellData(c) would be empty data. */
function isEmptyCell(c: Cell): boolean {
  const v = c.formula !== undefined || c.spillParent !== undefined ? null : c.value
  return isEmptyValue(v) && c.formula === undefined && !c.styleId && !c.arrayRange
}

const simpleValue = (v: unknown) => v === null || typeof v === 'string' || typeof v === 'boolean' || (typeof v === 'number' && Number.isFinite(v))
/** JSON.stringify(a) === JSON.stringify(b), cheaply for plain values. */
const sameJson = (a: unknown, b: unknown) => (simpleValue(a) && simpleValue(b) ? a === b : JSON.stringify(a) === JSON.stringify(b))

/**
 * sameData(dest ? toCellData(dest) : undefined, after) where `after` is toCellData(s) with formula
 * `f`, dropped when empty: what setCell compares when the moved cell is written over `dest`.
 */
function sameMovedData(dest: Cell | undefined, s: Cell | undefined, f: string | undefined): boolean {
  let empty = s === undefined
  let sv: CellValue = null
  if (s !== undefined) {
    sv = s.formula !== undefined || s.spillParent !== undefined ? null : s.value
    empty = isEmptyValue(sv) && f === undefined && !s.styleId && !s.arrayRange
  }
  if (empty || dest === undefined) return empty && dest === undefined
  const dv = dest.formula !== undefined || dest.spillParent !== undefined ? null : dest.value
  return (
    dest.formula === f &&
    (dest.styleId ?? 0) === (s!.styleId ?? 0) &&
    sameJson(dv, sv) &&
    (dest.arrayRange === s!.arrayRange || JSON.stringify(dest.arrayRange) === JSON.stringify(s!.arrayRange))
  )
}

/** toCellData(s) with formula `f`; undefined when that data is empty. */
function movedData(s: Cell, f: string | undefined): CellData | undefined {
  const d = toCellData(s)
  if (f !== undefined) d.formula = f
  return isEmptyData(d) ? undefined : d
}

/** Workbook.setCell's write(): a fresh cell from data, keeping a cached value of an unchanged formula. */
function rebuildCell(d: CellData | undefined, existing: Cell | undefined): Cell | undefined {
  if (!d) return undefined
  const cell: Cell = { value: d.value }
  if (d.formula !== undefined) cell.formula = d.formula
  if (d.arrayRange) cell.arrayRange = d.arrayRange
  if (d.styleId) cell.styleId = d.styleId
  if (existing?.formula && existing.formula === d.formula && d.formula !== undefined) cell.value = existing.value
  return cell
}

/** Validate a band edit's position and count before anything is touched (at === length is an empty edit). */
function checkBand(axis: 'row' | 'col', at: number, count: number, length: number): void {
  if (!Number.isInteger(at) || at < 0 || at > length) throw new RangeError(`Invalid ${axis} index ${at}`)
  if (!Number.isInteger(count) || count < 0) throw new RangeError(`Invalid ${axis} count ${count}`)
}

/** A cell address must be integral and on the sheet: cellKey(0, MAX_COLS) would alias A2. */
function checkCell(row: number, col: number): void {
  if (!(Number.isInteger(row) && row >= 0 && row < MAX_ROWS && Number.isInteger(col) && col >= 0 && col < MAX_COLS))
    throw new RangeError(`Invalid cell address (row ${row}, column ${col})`)
}

function checkLine(axis: 'row' | 'col', i: number): void {
  if (!(Number.isInteger(i) && i >= 0 && i < (axis === 'row' ? MAX_ROWS : MAX_COLS))) throw new RangeError(`Invalid ${axis} index ${i}`)
}

// ----- history byte estimators (conservative: shared structure may be counted twice) ----------

/** Approximate memory of a JSON-like value: strings at 2 bytes per char, plus per-object overhead. */
export function approxBytes(v: unknown, depth = 0): number {
  if (v === null || v === undefined || typeof v === 'boolean' || typeof v === 'number') return 8
  if (typeof v === 'string') return 16 + 2 * v.length
  if (typeof v !== 'object' || depth > 12) return 16
  if (ArrayBuffer.isView(v)) return 32 + (v as ArrayBufferView).byteLength
  if (Array.isArray(v)) {
    let n = 16 + 8 * v.length
    for (const x of v) n += approxBytes(x, depth + 1)
    return n
  }
  let n = 32
  for (const k in v as Record<string, unknown>) n += 16 + 2 * k.length + approxBytes((v as Record<string, unknown>)[k], depth + 1)
  return n
}

/** Approximate memory of one cell's user data (setCell keeps before and after). */
function cellDataBytes(d: CellData | undefined): number {
  if (!d) return 0
  let n = 48
  const v = d.value
  n += typeof v === 'string' ? 16 + 2 * v.length : typeof v === 'object' && v !== null ? 48 : 8
  if (d.formula !== undefined) n += 16 + 2 * d.formula.length
  if (d.arrayRange) n += 64
  return n
}

/** Approximate memory held by a sheet: cells (and their text), line data, notes and props. */
function sheetBytes(sheet: Sheet): number {
  let n = 4096 + sheet.cells.size * 48
  // Typed text lives once in the string table; object cells carry their own.
  for (const s of sheet.cells.strings.list) n += 16 + 2 * s.length
  sheet.cells.forEachObject((c) => {
    n += 64
    if (c.formula !== undefined) n += 2 * c.formula.length
    if (typeof c.value === 'string') n += 2 * c.value.length
  })
  n += (sheet.rowHeights.size + sheet.colWidths.size + sheet.rowStyles.size + sheet.colStyles.size + sheet.hiddenRows.size + sheet.hiddenCols.size) * 32
  for (const c of sheet.comments.values()) n += 64 + approxBytes(c)
  for (const l of sheet.hyperlinks.values()) n += 64 + approxBytes(l)
  return n + approxBytes(sheet.props)
}

// ----- permuteRows state ---------------------------------------------------------------------

const CHANGED = 1
/** The slot moving into this position moves as itself (its own old position is rewritten too). */
const REUSED = 2
// Bits 2..3 / 4..5 of a CHANGED position's flags: where redo / undo take its data from.
const R_MOVE = 0 << 2
const R_EMPTY = 1 << 2
const R_TYPED = 2 << 2
/** Redo writes a kept object (nextObj). */
const R_OBJ = 3 << 2
const R_MASK = 3 << 2
const U_MOVE = 0 << 4
const U_EMPTY = 1 << 4
const U_TYPED = 2 << 4
const U_OBJ = 3 << 4
const U_MASK = 3 << 4
// markMovable kinds.
const MV_ANY = 1
const MV_PLAIN = 2
const MV_KEEP = 3

/** Typed slot data kept by a permutation (text by value: string ids may be renumbered meanwhile). */
interface SavedSlots {
  tags: Uint8Array
  nums: Float64Array
  styles: Int32Array
  strs: (string | undefined)[]
}

interface PermCol {
  flags: Uint8Array
  /** Same array as flags (redo / undo source bits). */
  how: Uint8Array
  /** Number of CHANGED positions. */
  changed: number
  /** Translated text of the formula moving into position i. */
  fNew: (string | undefined)[] | null
  /** Original text of the formula object that was at position i (when it moved as itself). */
  fOld: (string | undefined)[] | null
  next: SavedSlots | null
  nextObj: Map<number, Cell> | null
  orig: SavedSlots | null
  origObj: Map<number, Cell | undefined> | null
}

const newSaved = (n: number): SavedSlots => ({ tags: new Uint8Array(n), nums: new Float64Array(n), styles: new Int32Array(n), strs: [] })

function saveTyped(sv: SavedSlots, i: number, t: number, num: number, style: number, list: string[]): void {
  sv.tags[i] = t
  sv.styles[i] = style
  if (t === T_STR) sv.strs[i] = list[num]
  else sv.nums[i] = num
}

function typedValue(t: number, num: number, list: string[]): CellValue {
  switch (t) {
    case T_NUM:
      return num
    case T_STR:
      return list[num]
    case T_TRUE:
      return true
    case T_FALSE:
      return false
    default:
      return null
  }
}

/** A typed slot whose data setCell would treat as empty (no value, no style). */
const typedEmpty = (t: number, num: number, style: number, list: string[]): boolean =>
  style === 0 && (t === T_NULL || (t === T_STR && isEmptyValue(list[num])))

/**
 * How slot p may move as itself (mv[p]; 0 also means "its data is empty"):
 * - MV_ANY: a (non-spill) formula object. The engine only ever rewrites its cached value, which
 *   the permutation sets itself on every apply.
 * - MV_PLAIN: a value that blocks spills (not null, not ''). It moves only into a position holding
 *   no formula, spill or array cell, and only when neither position lies in a CSE array rectangle
 *   (the engine overwrites values there in place, even ones it has not reached yet).
 * - MV_KEEP: non-empty data the engine may overwrite in place wherever it lands (a style-only or
 *   '' cell under a later spill, an arrayRange without a formula): always kept as data.
 * A slot moving as itself is not copied into history, so the engine must not change it in place
 * before the slot moves back (undo) or forward again (redo).
 */
function markMovable(tg: Uint8Array, nm: Float64Array, st: Int32Array, ob: (Cell | undefined)[], list: string[], mv: Uint8Array, n: number): void {
  for (let p = 0; p < n; p++) {
    const t = tg[p]
    if (t === T_EMPTY) mv[p] = 0
    else if (t === T_OBJ) {
      const o = ob[p]!
      if (o.spillParent !== undefined) mv[p] = 0
      else if (o.formula !== undefined) mv[p] = MV_ANY
      else if (isEmptyCell(o)) mv[p] = 0
      else mv[p] = o.arrayRange === undefined && o.value !== null && o.value !== '' ? MV_PLAIN : MV_KEEP
    } else if (typedEmpty(t, nm[p], st[p], list)) mv[p] = 0
    else mv[p] = t === T_NULL || (t === T_STR && list[nm[p]] === '') ? MV_KEEP : MV_PLAIN
  }
}

/** Slot p holds no formula, spill or array cell (so no CSE array covers its position). */
const plainSlot = (tg: Uint8Array, ob: (Cell | undefined)[], p: number): boolean => {
  if (tg[p] !== T_OBJ) return true
  const o = ob[p]!
  return o.formula === undefined && o.spillParent === undefined && o.arrayRange === undefined
}

/**
 * Change flags of a column where source and destination are both typed with finite numbers (the
 * common case of a sort): equal raw slots are equal data. Other positions go to `slow` (returns
 * their count) for the general comparison.
 */
function compareTyped(perm: Int32Array, tg: Uint8Array, nm: Float64Array, st: Int32Array, mv: Uint8Array, flags: Uint8Array, n: number, slow: Int32Array): number {
  let k = 0
  for (let i = 0; i < n; i++) {
    const q = perm[i]
    const ts = tg[q]
    const td = tg[i]
    if (ts < T_NUM || td < T_NUM) {
      slow[k++] = i
      continue
    }
    const a = nm[q]
    const b = nm[i]
    if ((ts === T_NUM && a - a !== 0) || (td === T_NUM && b - b !== 0)) {
      slow[k++] = i
      continue
    }
    const same = q === i || (ts === td && st[q] === st[i] && ((ts !== T_NUM && ts !== T_STR) || a === b))
    if (!same || mv[q] === 0) flags[i] = CHANGED
  }
  return k
}

/**
 * View replica of the DocumentHost's workbook (UI thread). See docs/PERFORMANCE_PLAN.md,
 * "DocumentHost".
 *
 * - Metadata (sheets, props, styles with identical ids, names, line sizes/styles/hidden,
 *   comments, links, used range, history state) is mirrored exactly.
 * - Cells exist only for the tiles the UI has cached (host/client.ts installs and evicts them).
 * - It never mutates itself on behalf of UI code: `transact`/`withoutHistory` run their function in
 *   RECORDING mode, where hostable commands (host/cmd.ts) and the Workbook mutation methods below
 *   are captured as calls and sent to the host as one batch (one undo step). Reads inside the
 *   function see the replica as it was (no read-your-writes inside a recorded transaction).
 */
import type { CellAddress, RangeAddress } from '@core/model/address'
import { Sheet } from '@core/model/sheet'
import { StyleTable } from '@core/model/styles'
import { Workbook, type ChangeListener, type ChangeOrigin, type ChangeSet } from '@core/model/workbook'
import type { CellStyle, CellValue } from '@core/model/types'
import { readLinks } from '@core/links'
import { sheetView, type SheetViewProps } from '@core/commands/view'
import { translateFormulaText } from '@core/engine/adjust'
import { FormulaSyntaxError, parseFormula } from '@core/engine/parser'
import { encodeArg } from './modules'
import { isQuitPending } from '../lifecycle/quitGate'

/** Refusal while a close/quit confirmation is pending (admission and execution). */
export const QUIT_PENDING_MESSAGE = 'Mythra Ledger is waiting for quit confirmation. No changes made.'
import type { HistoryState, MetaDelta, RecordedCall, SheetMeta } from './protocol'

/** A command reached the replica that has no host route yet. */
export class HostRoutingError extends Error {
  constructor(what = 'This command') {
    super(`${what} isn't available yet while the document runs in a background thread (File › Options › Advanced).`)
    this.name = 'HostRoutingError'
  }
}

/** Thrown inside a probe when the probed command reaches its first mutation. */
export const PROBE: { readonly probe: true } = Object.freeze({ probe: true })

/** By sheet: how a second window shows it. */
export type OwnViews = Map<string, Partial<SheetViewProps>>

export interface RecordedBatch {
  /** '' = a lone command call: the host runs it as-is (its own label/origin). */
  label: string
  origin: ChangeOrigin
  history: 'normal' | 'none'
  calls: RecordedCall[]
}

/** What the replica needs from the client. */
export interface HostLink {
  /** History-making requests not yet answered by the host (their history isn't mirrored yet). */
  readonly pendingEdits: number
  batch(b: RecordedBatch): void
  undo(): void
  redo(): void
  recalc(): void
  /** Optimistic local echo of a recorded call (input text, clears). */
  echo(call: RecordedCall): void
}

/** Mirrored style table: ids are the host's; UI code may only look up existing styles. */
class MirrorStyleTable extends StyleTable {
  mirroring = false
  owner: { probing: number } | null = null
  private refuse(): never {
    if (this.owner?.probing) throw PROBE
    throw new HostRoutingError('Creating a cell style')
  }
  override intern(style: CellStyle): number {
    if (this.mirroring) return super.intern(style)
    const before = this.size
    const id = super.intern(style)
    if (this.size !== before) {
      // Roll the lookup-only intern back so ids stay aligned with the host.
      const t = this as unknown as { styles: CellStyle[]; index: Map<string, number> }
      t.styles.pop()
      for (const [k, v] of t.index) if (v === id) t.index.delete(k)
      this.refuse()
    }
    return id
  }
  override explicitDefault(): number {
    if (this.mirroring) return super.explicitDefault()
    return this.refuse()
  }
  appendMirrored(from: number, list: CellStyle[], explicit: number[]): void {
    this.mirroring = true
    try {
      const ex = new Set(explicit)
      for (let i = 0; i < list.length; i++) {
        const id = from + i
        if (id < this.size) continue
        if (ex.has(id)) super.explicitDefault()
        else {
          const got = super.intern(list[i])
          // A duplicate would dedupe to an old id: keep the ids aligned anyway.
          if (got !== id) (this as unknown as { styles: CellStyle[] }).styles.push(Object.freeze({ ...list[i] }))
        }
      }
    } finally {
      this.mirroring = false
    }
  }
}

export class ViewSheet extends Sheet {
  used: RangeAddress | null = null
  cellCount = 0
  /** Row/column line data not received yet (fetched when the sheet is shown). */
  linesPending = false
  override usedRange(): RangeAddress | null {
    return this.used
  }
}

/** Formula syntax check (pure parser; same messages as FormulaEngine.validate). */
function localValidate(formula: string): string | null {
  const f = formula.startsWith('=') ? formula.slice(1) : formula
  try {
    parseFormula(readLinks([], f, () => false).formula)
    return null
  } catch (e) {
    if (e instanceof FormulaSyntaxError) return `${e.message} (at character ${e.position + 1})`
    return String(e)
  }
}

function stubEngine(link: () => HostLink | null): NonNullable<Workbook['engine']> {
  return {
    onChange() {},
    rebuild() {},
    recalculate() { link()?.recalc() },
    adjustFormula: (f: string) => f,
    translateFormula: (f: string, from: CellAddress, to: CellAddress) => translateFormulaText(f, from, to),
    evaluate: (): CellValue => ({ type: 'error', code: '#BUSY!' }) as CellValue,
    validate: localValidate
  } as unknown as NonNullable<Workbook['engine']>
}

export class ViewWorkbook extends Workbook {
  /** Host epoch this replica belongs to. */
  readonly epoch: number
  link: HostLink | null
  hist: HistoryState = { canUndo: false, canRedo: false, token: 0 }
  private tokenObjects: Map<number, object>
  private viewListeners = new Set<ChangeListener>()
  /** > 0 while a hostable command is being probed (host/cmd.ts). */
  probing = 0
  private rec: RecordedBatch | null = null

  constructor(epoch: number, link: HostLink | null, tokens = new Map<number, object>()) {
    super({ empty: true })
    const styles = new MirrorStyleTable()
    styles.owner = this
    Object.defineProperty(this, 'styles', { value: styles, writable: false, enumerable: true })
    this.epoch = epoch
    this.link = link
    this.tokenObjects = tokens
    this.engine = stubEngine(() => this.link)
  }

  /** The host decides what protection refuses: the cells it has to look at may not be here. */
  override get guards(): boolean { return false }

  /** A second window on the document keeps its own zoom, gridlines, headings and panes (null: the document's). */
  ownViews: OwnViews | null = null
  setOwnView(sheetId: string, patch: Partial<SheetViewProps>): void {
    const sheet = this.getSheet(sheetId)
    if (!sheet || !this.ownViews) return
    const own = { ...this.ownViews.get(sheetId), ...patch }
    this.ownViews.set(sheetId, own)
    sheet.props = { ...sheet.props, ...own }
    this.publish({ origin: 'system', cells: new Map(), layout: new Set(), sheetProps: new Set([sheetId]), sheetList: false, names: false, structural: [] })
  }

  // ----- mirroring (client only) ---------------------------------------------

  applyMeta(meta: MetaDelta, order?: string[]): void {
    if (meta.styles) (this.styles as MirrorStyleTable).appendMirrored(meta.styles.from, meta.styles.list, meta.styles.explicit)
    const ids = order ?? meta.order
    if (ids) {
      const byId = new Map(this.sheets.map((s) => [s.id, s]))
      this.sheets = ids.map((id) => byId.get(id) ?? new ViewSheet(id, 'Sheet'))
    }
    for (const m of meta.sheets ?? []) {
      const sheet = this.getSheet(m.id) as ViewSheet | undefined
      if (!sheet) continue
      applySheetMeta(sheet, m)
      if (!m.props || !this.ownViews) continue
      const own = this.ownViews.get(m.id)
      // A sheet this window has not seen before starts as the document has it.
      if (own) sheet.props = { ...sheet.props, ...own }
      else this.ownViews.set(m.id, sheetView(sheet.props))
    }
    if (meta.names) this.names = meta.names
    if (meta.props) this.props = meta.props
    if (meta.links) { this.links = meta.links.list; this.folder = meta.links.folder }
    this.hist = meta.history
  }

  tokenFor(n: number): object {
    let t = this.tokenObjects.get(n)
    if (!t) this.tokenObjects.set(n, (t = {}))
    return t
  }

  get tokens(): Map<number, object> {
    return this.tokenObjects
  }

  publish(cs: ChangeSet): void {
    for (const l of this.viewListeners) l(cs)
  }

  // ----- events / history (mirrored) ------------------------------------------

  override on(listener: ChangeListener): () => void {
    this.viewListeners.add(listener)
    return () => this.viewListeners.delete(listener)
  }

  /** Changes may be queued on the host that the mirrored history doesn't show yet. */
  get hasPendingChanges(): boolean {
    return (this.link?.pendingEdits ?? 0) > 0
  }
  override get canUndo(): boolean {
    return this.hist.canUndo || this.hasPendingChanges
  }
  override get canRedo(): boolean {
    return this.hist.canRedo
  }
  override get undoLabel(): string | undefined {
    return this.hist.undoLabel
  }
  override get redoLabel(): string | undefined {
    return this.hist.redoLabel
  }
  override get historyToken(): object {
    return this.tokenFor(this.hist.token)
  }

  override undo(): boolean {
    if (this.probing) throw PROBE
    if (this.frozen || isQuitPending()) return false
    // A command still on its way to the host is undoable: the undo queues behind it.
    if (!this.hist.canUndo && !this.hasPendingChanges) return false
    this.link?.undo()
    return true
  }

  override redo(): boolean {
    if (this.probing) throw PROBE
    if (this.frozen || isQuitPending()) return false
    if (!this.hist.canRedo && !this.hasPendingChanges) return false
    this.link?.redo()
    return true
  }

  override clearHistory(): void {
    throw new HostRoutingError('Clearing the undo history')
  }

  override compactIds(): number {
    throw new HostRoutingError('Compacting ids')
  }

  // ----- recording ----------------------------------------------------------

  get recording(): boolean {
    return this.rec !== null
  }

  /**
   * Set when the document's host failed: the replica is partial and nothing can reach the host,
   * so every edit is refused (with this message) instead of silently going nowhere.
   */
  frozen: string | null = null

  private runRecorded<T>(label: string, fn: () => T, origin: ChangeOrigin, history: 'normal' | 'none'): T {
    if (this.probing) throw PROBE
    if (this.frozen) throw new Error(this.frozen)
    // Admission: no new document changes while another window's close/quit is being confirmed
    // (asked live each time; inside withQuitWork the editor's draft may still commit).
    if (isQuitPending()) throw new Error(QUIT_PENDING_MESSAGE)
    if (this.rec) return fn()
    const rec: RecordedBatch = { label: label || 'Edit', origin, history, calls: [] }
    this.rec = rec
    let result: T
    try {
      result = fn()
    } finally {
      this.rec = null
    }
    if (rec.calls.length) {
      if (!this.link) throw new HostRoutingError('Editing before the document host is ready')
      this.link.batch(rec)
    }
    return result
  }

  override transact<T>(label: string, fn: () => T, origin: ChangeOrigin = 'user'): T {
    return this.runRecorded(label, fn, origin, 'normal')
  }

  override transactInto<T>(_token: object, label: string, fn: () => T, origin: ChangeOrigin = 'system'): T {
    return this.runRecorded(label, fn, origin, 'normal')
  }

  override withoutHistory<T>(fn: () => T, origin: ChangeOrigin = 'import'): T {
    return this.runRecorded('', fn, origin, 'none')
  }

  override loadWithoutRollback<T>(_fn?: () => T): T {
    throw new HostRoutingError('Loading into the view replica')
  }

  /** Record one command call (host/cmd.ts). Returns undefined: results stay on the host. */
  recordCall(mod: string, name: string, args: unknown[]): undefined {
    if (this.frozen) throw new Error(this.frozen)
    if (isQuitPending()) throw new Error(QUIT_PENDING_MESSAGE)
    const call = [mod, name, ...args.map(encodeArg)] as RecordedCall
    this.link?.echo(call)
    if (this.rec) {
      this.rec.calls.push(call)
      return undefined
    }
    if (!this.link) throw new HostRoutingError('Editing before the document host is ready')
    this.link.batch({ label: '', origin: 'user', history: 'normal', calls: [call] })
    return undefined
  }

  /** Record a Workbook mutation method call. Its result stays on the host (undefined here). */
  private prim(name: string, args: unknown[]): undefined {
    if (this.probing) throw PROBE
    return this.recordCall('wb', name, args)
  }

  override setCell(...a: Parameters<Workbook['setCell']>): ReturnType<Workbook['setCell']> { return this.prim('setCell', a) as ReturnType<Workbook['setCell']> }
  override setCellStyleId(...a: Parameters<Workbook['setCellStyleId']>): ReturnType<Workbook['setCellStyleId']> { return this.prim('setCellStyleId', a) as ReturnType<Workbook['setCellStyleId']> }
  override setRowHeight(...a: Parameters<Workbook['setRowHeight']>): ReturnType<Workbook['setRowHeight']> { return this.prim('setRowHeight', a) as ReturnType<Workbook['setRowHeight']> }
  override setColWidth(...a: Parameters<Workbook['setColWidth']>): ReturnType<Workbook['setColWidth']> { return this.prim('setColWidth', a) as ReturnType<Workbook['setColWidth']> }
  override setRowStyle(...a: Parameters<Workbook['setRowStyle']>): ReturnType<Workbook['setRowStyle']> { return this.prim('setRowStyle', a) as ReturnType<Workbook['setRowStyle']> }
  override setColStyle(...a: Parameters<Workbook['setColStyle']>): ReturnType<Workbook['setColStyle']> { return this.prim('setColStyle', a) as ReturnType<Workbook['setColStyle']> }
  override setRowHidden(...a: Parameters<Workbook['setRowHidden']>): ReturnType<Workbook['setRowHidden']> { return this.prim('setRowHidden', a) as ReturnType<Workbook['setRowHidden']> }
  override setColHidden(...a: Parameters<Workbook['setColHidden']>): ReturnType<Workbook['setColHidden']> { return this.prim('setColHidden', a) as ReturnType<Workbook['setColHidden']> }
  override setComment(...a: Parameters<Workbook['setComment']>): ReturnType<Workbook['setComment']> { return this.prim('setComment', a) as ReturnType<Workbook['setComment']> }
  override setHyperlink(...a: Parameters<Workbook['setHyperlink']>): ReturnType<Workbook['setHyperlink']> { return this.prim('setHyperlink', a) as ReturnType<Workbook['setHyperlink']> }
  override setSheetProp<K extends keyof Sheet['props']>(sheetId: string, key: K, value: Sheet['props'][K]): void { this.prim('setSheetProp', [sheetId, key, value]) }
  override removeSheet(...a: Parameters<Workbook['removeSheet']>): ReturnType<Workbook['removeSheet']> { return this.prim('removeSheet', a) as ReturnType<Workbook['removeSheet']> }
  override moveSheet(...a: Parameters<Workbook['moveSheet']>): ReturnType<Workbook['moveSheet']> { return this.prim('moveSheet', a) as ReturnType<Workbook['moveSheet']> }
  override setNames(...a: Parameters<Workbook['setNames']>): ReturnType<Workbook['setNames']> { return this.prim('setNames', a) as ReturnType<Workbook['setNames']> }
  override setWorkbookProps(...a: Parameters<Workbook['setWorkbookProps']>): ReturnType<Workbook['setWorkbookProps']> { return this.prim('setWorkbookProps', a) as ReturnType<Workbook['setWorkbookProps']> }
  override insertBand(...a: Parameters<Workbook['insertBand']>): ReturnType<Workbook['insertBand']> { return this.prim('insertBand', a) as ReturnType<Workbook['insertBand']> }
  override deleteBand(...a: Parameters<Workbook['deleteBand']>): ReturnType<Workbook['deleteBand']> { return this.prim('deleteBand', a) as ReturnType<Workbook['deleteBand']> }
  override insertSheet(): void {
    if (this.probing) throw PROBE
    throw new HostRoutingError('Inserting a sheet object')
  }
  override bulkLoadCells(): void {
    throw new HostRoutingError('Bulk loading cells')
  }
  override adjustFormulasInPlace(): void {
    if (this.probing) throw PROBE
    throw new HostRoutingError('Adjusting formulas')
  }
}

/** Install mirrored sheet metadata into a replica sheet (raw writes, no history). */
export function applySheetMeta(sheet: ViewSheet, m: SheetMeta): void {
  if (m.props) sheet.props = m.props
  sheet.used = m.used
  if (m.lines) sheet.linesPending = false
  else if (m.linesPending) sheet.linesPending = true
  sheet.cellCount = m.cellCount
  if (m.lines) {
    const l = m.lines
    const fill = (m: { clear(): void; set(i: number, v: number): unknown }, p: { idx: Int32Array; v: Float64Array }) => {
      m.clear()
      for (let k = 0; k < p.idx.length; k++) m.set(p.idx[k], p.v[k])
    }
    fill(sheet.rowHeights, l.rowHeights)
    fill(sheet.colWidths, l.colWidths)
    fill(sheet.rowStyles, l.rowStyles)
    fill(sheet.colStyles, l.colStyles)
    sheet.hiddenRows.clear()
    for (const i of l.hiddenRows) sheet.hiddenRows.add(i)
    sheet.hiddenCols.clear()
    for (const i of l.hiddenCols) sheet.hiddenCols.add(i)
  }
  if (m.notes) {
    sheet.comments.clear()
    for (const [k, v] of m.notes.comments) sheet.comments.set(k, v)
    sheet.hyperlinks.clear()
    for (const [k, v] of m.notes.links) sheet.hyperlinks.set(k, v)
  }
  if (m.notesDelta) {
    for (const [k, v] of m.notesDelta.comments) { if (v) sheet.comments.set(k, v); else sheet.comments.delete(k) }
    for (const [k, v] of m.notesDelta.links) { if (v) sheet.hyperlinks.set(k, v); else sheet.hyperlinks.delete(k) }
  }
}

export function isViewWorkbook(wb: unknown): wb is ViewWorkbook {
  return wb instanceof ViewWorkbook
}

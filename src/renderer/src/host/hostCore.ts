/**
 * DocumentHost core: the authoritative Workbook + engine + history, driven by HostRequests.
 * Pure (no DOM): runs inside the document worker, and in-process in tests. See
 * docs/PERFORMANCE_PLAN.md, "DocumentHost".
 */
import { MAX_COLS, type RangeAddress } from '@core/model/address'
import * as commands from '@core/commands'
import { linkOutline } from '@core/links'
import { Sheet } from '@core/model/sheet'
import { Workbook, newId, type ChangeSet } from '@core/model/workbook'
import { createEngine, getEngine, setLoadHint } from '@core/engine'
import { executeTool, type ToolContext } from '@core/api'
import { importCsv } from '@core/io/csv'
import { setUserRegion } from '@core/locale/region'
import { cachedValuesTrusted, importXlsx } from '@core/io/xlsx'
import { ImportCancelled, importXlsxFast, inlineScan } from '@core/io/fastImport'
import { exportXlsx } from '@core/io/xlsx'
import { JournalStyles, applyJournal, decodeJournal, encodeRecords, journalRecords } from '@core/io/journal'
import { fileFacts } from '@core/io/preserve'
import { SaveMirror } from '@core/io/save/mirror'
import { beginHostSave, type HostSaveJob } from '@core/io/save/prepare'
import type { Comment, Hyperlink, StructuralChange } from '@core/model/types'
import { validateRequest } from './validate'
import { CfEvaluator } from '../grid/cf'
import { encodeTile } from './tiles'
import { clipsOf, keepClip } from './clips'
import { serveView } from './views'
import { HOST_MODULES, reviveArgs, serializeResult } from './modules'
import { actionRunning } from './actionOps'
import { DOC_OPS, DOC_QUERIES, copyPayload, type OpContext, type OpResult } from './docOps'
import { quietly } from './tap'
import {
  CHANGE_KEYS_CAP, TILE_COLS, TILE_ROWS, inRects, metaTransfers, tileKey, tileTransfers, type ChangeLite, type LinePairs, type TileRect,
  type DocContext, type HistoryState, type HostPush, type HostReply, type HostRequest, type MetaDelta, type SheetMeta, type Tile
} from './protocol'

export interface HostOutput {
  post(message: HostPush, transfer: Transferable[]): void
}

export interface HostResult {
  value: HostReply
  transfer?: Transferable[]
}

/** Annotation maps above this size are only re-sent with sheet-level changes. */

/** What another window on the document may ask for: the document itself belongs to the first one. */
const VIEW_REQUESTS = new Set<HostRequest['type']>(['attach', 'viewport', 'tiles', 'batch', 'op', 'undo', 'redo', 'query', 'call', 'ping'])

const changes = (req: HostRequest): boolean => req.type === 'batch' || req.type === 'undo' || req.type === 'redo' || (req.type === 'call' && !req.read) || (req.type === 'op' && !DOC_OPS[req.name]?.readOnly)

export class HostCore {
  wb: Workbook = new Workbook()
  epoch = 0
  revision = 0
  private unlisten: (() => void) | null = null
  private unvalues: (() => void) | null = null
  private viewport: { sheetId: string; rects: TileRect[] } | null = null
  /** Tiles the UI holds (as far as the host knows): key -> revision sent. */
  private client = new Map<string, number>()
  private sentStyles = 0
  private tokens = new WeakMap<object, number>()
  private nextToken = 1
  private valueDirty = new Map<string, Set<number>>()
  private valueFlush = false
  private currentCmd: number | undefined
  /** Annotations as last sent to the UI, per sheet (JSON per cell key): deltas are diffs against it. */
  private sentNotes = new Map<string, { c: Map<number, string>; l: Map<number, string> }>()
  private cf = new Map<string, { rev: number; ev: CfEvaluator }>()
  private mirror: SaveMirror | null = null
  private saveJobs = new Map<number, HostSaveJob>()
  private nextJob = 1
  private loading = false

  /** Clipboard snapshots taken on the host (copy), referenced by the UI as {__hostClip: id}. */
  private get clips(): Map<number, unknown> { return clipsOf(this.wb).map }

  /**
   * `fullSync` (in-process test mode): every dirty tile of every sheet is pushed, so the client's
   * replica is a complete mirror and the whole renderer suite can run with the host on.
   */
  /** `inProcess`: false in the worker entry (requests there come from another thread and are untrusted clones). */
  /** `view`: another window's core on a document that belongs to someone else (host/views.ts). */
  constructor(private out: HostOutput, private opts: { fullSync?: boolean; inProcess?: boolean; view?: Workbook } = {}) {}

  /** Other windows on this document (id: main's window id). Replacing the document ends them. */
  private views = new Map<number, () => void>()
  private closeViews(): void { for (const close of this.views.values()) close(); this.views.clear() }
  private gone = false
  /** The window of this core is closed, or shows a document that was replaced: nothing it still sends may do anything. */
  detach(): void {
    this.gone = true
    this.unlisten?.()
    this.unvalues?.()
  }

  /** Line data sent per sheet (signature of sizes), so streamed opens resend only what grew. */
  private lineSig = new Map<string, string>()
  /** AutoRecover journal styles (null: journaling off). One per document, reset at each snapshot. */
  private journal: JournalStyles | null = null
  /**
   * Bumped at every journal reset. Journal text carries the generation it was encoded in, and a
   * snapshot reports the generation that starts at it: the UI drops older text (already in the
   * snapshot) that reached it after it began the snapshot.
   */
  private journalGen = 0
  private resetJournal(): void {
    this.journal = new JournalStyles()
    this.journalGen++
  }
  /** The open in progress (cancellable), and the document to restore when it is cancelled. */
  private loadSignal: { aborted: boolean } | null = null
  /** The io-host port (handed over by the UI). */
  private io = new IoPortClient()

  // ----- document lifetime --------------------------------------------------

  private install(wb: Workbook, push = true, extra: { replaced?: boolean } = {}): void {
    this.unlisten?.()
    this.unvalues?.()
    this.mirror?.dispose()
    this.mirror = null
    for (const job of this.saveJobs.values()) job.abandon()
    this.saveJobs.clear()
    // Clipboard snapshots belong to the document they were copied from.
    this.closeViews()
    if (!wb.engine) createEngine(wb)
    if (this.wb && this.wb !== wb) this.wb.online.listen(null)
    this.wb = wb
    this.epoch++
    const epoch = this.epoch
    if (!this.opts.view) {
      this.clips.clear()
      wb.online.listen((keys) => this.out.post({ push: 'wants', epoch, keys }, []))
    }
    this.client.clear()
    this.sentStyles = 0
    this.sentNotes.clear()
    this.cf.clear()
    this.valueDirty.clear()
    this.lineSig.clear()
    if (this.journal) this.resetJournal()
    this.viewport = null
    this.unlisten = wb.on((cs) => this.onCommit(cs))
    this.unvalues = getEngine(wb)?.onValuesChanged((changed) => this.onValues(changed)) ?? null
    if (push) this.pushReset(extra.replaced)
  }

  private pushReset(replaced?: boolean): void {
    const meta = this.metaDelta({ all: true })
    const tiles = this.opts.fullSync ? this.wb.sheets.flatMap((sheet) => usedTiles(sheet).map(([tr, tc]) => this.encode(sheet, tr, tc))) : undefined
    this.out.post({ push: 'reset', epoch: this.epoch, revision: this.revision, meta, order: this.wb.sheets.map((s) => s.id), replaced, tiles }, metaTransfers(meta, tiles ? tileTransfers(tiles) : []))
  }

  /** Full state for a freshly connected client (the reply to the first load). */
  private tokenOf(t: object): number {
    let n = this.tokens.get(t)
    if (n === undefined) this.tokens.set(t, (n = this.nextToken++))
    return n
  }

  history(): HistoryState {
    const wb = this.wb
    return { canUndo: wb.canUndo, canRedo: wb.canRedo, undoLabel: wb.undoLabel, redoLabel: wb.redoLabel, token: this.tokenOf(wb.historyToken) }
  }

  // ----- metadata -----------------------------------------------------------

  private sheetMeta(sheet: Sheet, opts: { props: boolean; lines: boolean; notes: boolean; noteKeys?: Iterable<number> }): SheetMeta {
    const m: SheetMeta = { id: sheet.id, used: sheet.usedRange(), cellCount: sheet.cells.size } as SheetMeta
    if (opts.props) m.props = structuredClone(sheet.props)
    if (opts.lines) {
      m.lines = {
        rowHeights: pairs(sheet.rowHeights), colWidths: pairs(sheet.colWidths),
        rowStyles: pairs(sheet.rowStyles), colStyles: pairs(sheet.colStyles),
        hiddenRows: Int32Array.from(sheet.hiddenRows), hiddenCols: Int32Array.from(sheet.hiddenCols)
      }
      this.lineSig.set(sheet.id, lineSignature(sheet))
    } else if (!this.lineSig.has(sheet.id)) m.linesPending = true
    if (opts.notes) {
      m.notes = { comments: [...sheet.comments], links: [...sheet.hyperlinks] }
      const sent = { c: new Map<number, string>(), l: new Map<number, string>() }
      for (const [k, v] of sheet.comments) sent.c.set(k, JSON.stringify(v))
      for (const [k, v] of sheet.hyperlinks) sent.l.set(k, JSON.stringify(v))
      this.sentNotes.set(sheet.id, sent)
    } else if (opts.noteKeys) {
      // Keyed delta for the touched cells (removals as null): any number of annotations.
      const sent = this.sentNotes.get(sheet.id)
      if (sent) {
        const comments: [number, Comment | null][] = [], links: [number, Hyperlink | null][] = []
        for (const k of opts.noteKeys) {
          const c = sheet.comments.get(k), l = sheet.hyperlinks.get(k)
          const cj = c ? JSON.stringify(c) : undefined, lj = l ? JSON.stringify(l) : undefined
          if (cj !== sent.c.get(k)) { comments.push([k, c ?? null]); if (cj) sent.c.set(k, cj); else sent.c.delete(k) }
          if (lj !== sent.l.get(k)) { links.push([k, l ?? null]); if (lj) sent.l.set(k, lj); else sent.l.delete(k) }
        }
        if (comments.length || links.length) m.notesDelta = { comments, links }
      }
    }
    return m
  }

  private metaDelta(what: { all?: boolean; cs?: ChangeSet }): MetaDelta {
    const wb = this.wb
    const meta: MetaDelta = { history: this.history() }
    const styles = wb.styles
    if (styles.size > this.sentStyles) {
      const all = styles.all()
      const explicit: number[] = []
      for (let i = this.sentStyles; i < all.length; i++) if (styles.isExplicitDefault(i)) explicit.push(i)
      meta.styles = { from: this.sentStyles, list: all.slice(this.sentStyles) as never, explicit }
      this.sentStyles = all.length
    }
    const cs = what.cs
    if (what.all) {
      meta.order = wb.sheets.map((s) => s.id)
      // Line data (row heights, …) can be large: only the first visible sheet's comes with a reset.
      const first = wb.sheets.find((s) => !s.props.hidden) ?? wb.sheets[0]
      meta.sheets = wb.sheets.map((s) => this.sheetMeta(s, { props: true, lines: !!this.opts.fullSync || s === first, notes: true }))
      meta.names = structuredClone(wb.names)
      meta.props = structuredClone(wb.props)
      meta.links = { list: linkOutline(wb.links), folder: wb.folder }
      return meta
    }
    if (!cs) return meta
    if (cs.sheetList) meta.order = wb.sheets.map((s) => s.id)
    if (cs.names) {
      meta.names = structuredClone(wb.names)
      meta.props = structuredClone(wb.props)
    }
    if (cs.links) meta.links = { list: linkOutline(wb.links), folder: wb.folder }
    const structural = new Set(cs.structural.map((s) => s.sheetId))
    const sheets: SheetMeta[] = []
    for (const sheet of wb.sheets) {
      const id = sheet.id
      const fresh = cs.sheetList && !this.sentNotes.has(id)
      const props = fresh || cs.sheetProps.has(id) || structural.has(id)
      const lines = fresh || cs.layout.has(id) || structural.has(id)
      const touched = cs.cells.has(id)
      // Keys move on a structural edit: resend the sheet's annotations; otherwise diff the touched keys.
      const notes = fresh || structural.has(id) || !this.sentNotes.has(id)
      if (props || lines || touched || notes) sheets.push(this.sheetMeta(sheet, { props, lines, notes, noteKeys: touched && !notes ? cs.cells.get(id) : undefined }))
    }
    if (sheets.length) meta.sheets = sheets
    return meta
  }

  // ----- change tracking ----------------------------------------------------

  private onValues(changed: Map<string, Set<number>>): void {
    for (const [sheetId, keys] of changed) {
      let set = this.valueDirty.get(sheetId)
      if (!set) this.valueDirty.set(sheetId, (set = new Set()))
      for (const k of keys) set.add(k)
    }
    // Values outside a commit (cooperative rebuild, async recalc): flush on the next turn.
    if (!this.valueFlush) {
      this.valueFlush = true
      queueMicrotask(() => {
        this.valueFlush = false
        if (!this.valueDirty.size) return
        this.revision++
        const { tiles, stale } = this.dirtyTiles(new Map(), new Set())
        if (tiles.length || stale.length) this.out.post({ push: 'commit', epoch: this.epoch, revision: this.revision, origin: 'system', structural: [], meta: { history: this.history() }, tiles, stale }, tileTransfers(tiles))
      })
    }
  }

  private onCommit(cs: ChangeSet): void {
    this.revision++
    const structural = new Set<string>()
    for (const s of cs.structural) structural.add(s.sheetId)
    if (cs.sheetList) for (const id of this.knownSheets()) if (!this.wb.getSheet(id)) structural.add(id)
    const meta = this.metaDelta({ cs })
    const { tiles, stale } = this.dirtyTiles(cs.cells, structural, cs)
    // AutoRecover: journal records for this change set (null = it needs a snapshot instead).
    let journal: string | null | undefined
    if (this.journal) {
      const records = journalRecords(this.wb, cs, this.journal)
      journal = records === null ? null : encodeRecords(records)
    }
    this.out.post({
      push: 'commit', epoch: this.epoch, revision: this.revision, cmdId: this.currentCmd, origin: cs.origin, label: cs.label,
      structural: [...structural], change: changeLite(cs), meta, tiles, stale, rolledBack: cs.rolledBack, trial: cs.trial, journal,
      journalGen: journal === undefined ? undefined : this.journalGen
    }, metaTransfers(meta, tileTransfers(tiles)))
  }

  private knownSheets(): Set<string> {
    const s = new Set<string>()
    for (const k of this.client.keys()) s.add(k.slice(0, k.indexOf('|')))
    return s
  }

  /** Dirty tiles: visible ones are encoded and pushed, others the client holds become stale. */
  private dirtyTiles(cells: Map<string, Set<number>>, structural: Set<string>, cs?: ChangeSet): { tiles: Tile[]; stale: string[] } {
    const dirty = new Set<string>()
    const add = (sheetId: string, keys: Iterable<number>) => {
      for (const k of keys) {
        const row = Math.floor(k / MAX_COLS)
        dirty.add(tileKey(sheetId, Math.floor(row / TILE_ROWS), Math.floor((k - row * MAX_COLS) / TILE_COLS)))
      }
    }
    for (const [id, keys] of cells) add(id, keys)
    for (const [id, keys] of this.valueDirty) add(id, keys)
    this.valueDirty.clear()
    // Sheets whose whole tile set is invalid: structural edits, row/col style changes (a column
    // style can change how every cell of that column renders), and conditional formats.
    const wholeSheets = new Set(structural)
    if (cs) for (const id of cs.layout) wholeSheets.add(id)
    if (cs) for (const id of cs.sheetProps) wholeSheets.add(id)
    // Sparklines read source ranges anywhere: any change re-sends the tiles that show them.
    if (dirty.size || cells.size || wholeSheets.size) {
      for (const sheet of this.wb.sheets) {
        for (const g of sheet.props.sparklines ?? []) for (const sp of g.sparklines) dirty.add(tileKey(sheet.id, Math.floor(sp.location.row / TILE_ROWS), Math.floor(sp.location.col / TILE_COLS)))
      }
    }
    for (const sheet of this.wb.sheets) {
      if (sheet.props.conditionalFormats.length && (cells.has(sheet.id) || wholeSheets.has(sheet.id) || [...dirty].some((k) => k.startsWith(sheet.id + '|')))) wholeSheets.add(sheet.id)
    }
    if (this.opts.fullSync) {
      const tiles: Tile[] = []
      const seen = new Set<string>()
      for (const sheet of this.wb.sheets) {
        if (!wholeSheets.has(sheet.id)) continue
        for (const [tr, tc] of usedTiles(sheet)) {
          seen.add(tileKey(sheet.id, tr, tc))
          tiles.push(this.encode(sheet, tr, tc))
        }
      }
      for (const key of dirty) {
        if (seen.has(key)) continue
        const [id, tr, tc] = key.split('|')
        const sheet = this.wb.getSheet(id)
        if (sheet) tiles.push(this.encode(sheet, +tr, +tc))
      }
      return { tiles, stale: [] }
    }
    const vp = this.viewport
    const tiles: Tile[] = []
    const stale: string[] = []
    const visible = (sheetId: string, tr: number, tc: number) => !!vp && vp.sheetId === sheetId && inRects(vp.rects, tr, tc)
    const sheet = vp ? this.wb.getSheet(vp.sheetId) : undefined
    const pushed = new Set<string>()
    if (vp && sheet) {
      const whole = wholeSheets.has(sheet.id)
      for (const [tr, tc] of rectTiles(vp.rects)) {
        const key = tileKey(sheet.id, tr, tc)
        if (whole || dirty.has(key)) {
          tiles.push(this.encode(sheet, tr, tc))
          pushed.add(key)
        }
      }
    }
    for (const key of [...this.client.keys()]) {
      if (pushed.has(key)) continue
      const sheetId = key.slice(0, key.indexOf('|'))
      if (dirty.has(key) || wholeSheets.has(sheetId) || !this.wb.getSheet(sheetId)) {
        const [, tr, tc] = key.split('|')
        if (visible(sheetId, +tr, +tc)) continue
        stale.push(key)
        this.client.delete(key)
      }
    }
    return { tiles, stale }
  }

  private cfFor(sheet: Sheet): CfEvaluator | null {
    if (!sheet.props.conditionalFormats.length) return null
    const hit = this.cf.get(sheet.id)
    if (hit && hit.rev === this.revision) return hit.ev
    const ev = new CfEvaluator(this.wb, sheet)
    this.cf.set(sheet.id, { rev: this.revision, ev })
    return ev
  }

  private encode(sheet: Sheet, tr: number, tc: number): Tile {
    const t = encodeTile(sheet, tr, tc, this.revision, this.cfFor(sheet), this.wb)
    this.client.set(tileKey(sheet.id, tr, tc), this.revision)
    return t
  }

  // ----- requests -----------------------------------------------------------

  private reply(extra: Partial<HostReply> = {}): HostReply {
    return { epoch: this.epoch, revision: this.revision, ...extra }
  }

  private checkEpoch(epoch: number): void {
    if (epoch !== this.epoch) throw new Error('Stale document request (the workbook was replaced).')
  }

  private guardLoading(): void {
    if (this.loading) throw new Error('The workbook is still opening. Editing is available once it has finished loading.')
  }

  private ctxOf(req: DocContext): OpContext {
    const sheet = this.wb.getSheet(req.sheetId) ?? this.wb.sheets[0]
    return { wb: this.wb, sheetId: sheet.id, sheet, selection: req.selection }
  }

  private withCmd<T>(cmdId: number, fn: () => T): T {
    this.currentCmd = cmdId
    try {
      return fn()
    } finally {
      this.currentCmd = undefined
    }
  }

  /** Synchronous for everything except loads and saves (in-process transports rely on that). */
  handle(req: HostRequest): HostResult | Promise<HostResult> {
    validateRequest(req, { inProcess: this.opts.inProcess !== false })
    if (this.gone) throw new Error('This window no longer shows the document.')
    if (!this.opts.view) return this.answer(req)
    if (!VIEW_REQUESTS.has(req.type)) throw new Error('Only the first window of the document can do this.')
    if (actionRunning(this.opts.view) && changes(req)) throw new Error('A saved action is running on this workbook in its first window. Nothing was changed. Try again when it is done.')
    // In the page with the document a recorder may listen: it hears what is done in its own window.
    return quietly(() => this.answer(req))
  }
  private answer(req: HostRequest): HostResult | Promise<HostResult> {
    // Nothing is decided from what is only shown for a look.
    if (changes(req) || req.type === 'tool' || req.type === 'openView') this.wb.endTrial()
    switch (req.type) {
      case 'attach': {
        if (!this.opts.view) throw new Error('This window has a document of its own.')
        this.install(this.opts.view)
        return { value: this.reply() }
      }
      case 'openView': {
        this.guardLoading()
        const wb = this.wb
        this.views.get(req.id)?.()
        this.views.set(req.id, serveView(req.port, (out) => new HostCore(out, { inProcess: false, view: wb })))
        return { value: this.reply() }
      }
      case 'closeView': {
        this.views.get(req.id)?.()
        this.views.delete(req.id)
        return { value: this.reply() }
      }
      case 'ioPort': {
        this.io.attach(req.port)
        return { value: this.reply({ value: this.io.ready }) }
      }
      case 'saveToIo':
        return this.saveToIo(req)
      case 'cancelLoad': {
        if (this.loadSignal) this.loadSignal.aborted = true
        return { value: this.reply() }
      }
      case 'journal': {
        if (req.action === 'disable') this.journal = null
        else this.resetJournal()
        return { value: this.reply() }
      }
      case 'adopt': {
        // In-process only: the Workbook object itself is handed over (tests, local adoption).
        this.loading = false
        this.install(req.wb, true)
        return { value: this.reply() }
      }
      case 'call': {
        this.checkEpoch(req.epoch)
        if (!req.read) this.guardLoading()
        const fn = HOST_MODULES[req.mod]?.[req.name]
        if (typeof fn !== 'function') throw new Error(`Unknown host function ${req.mod}.${req.name}`)
        const args = reviveArgs(this.wb, req.args, (ref) => this.clips.get(ref))
        const run = () => serializeResult(req.mod === 'wb' ? (fn as (...a: unknown[]) => unknown).apply(this.wb, args) : (fn as (...a: unknown[]) => unknown)(this.wb, ...args))
        const value = req.read ? run() : this.withCmd(req.cmdId, run)
        return { value: this.reply({ value }) }
      }
      case 'ping':
        return { value: this.reply({ value: 'pong' }) }
      case 'region': {
        // In-process the thread has it already.
        if ((setUserRegion(req.region) || this.opts.inProcess !== false) && !this.loading) this.wb.engine?.recalculate(true)
        return { value: this.reply() }
      }
      case 'load':
        return this.load(req)
      case 'viewport': {
        this.checkEpoch(req.epoch)
        this.viewport = { sheetId: req.sheetId, rects: req.rects.slice(0, 8) }
        return { value: this.reply() }
      }
      case 'tiles': {
        this.checkEpoch(req.epoch)
        for (const k of req.evict ?? []) this.client.delete(k)
        const sheet = this.wb.getSheet(req.sheetId)
        if (!sheet) return { value: this.reply({ value: [] }) }
        const tiles = req.keys.map(([tr, tc]) => this.encode(sheet, tr, tc))
        return { value: this.reply({ value: tiles }), transfer: tileTransfers(tiles) }
      }
      case 'batch': {
        this.checkEpoch(req.epoch)
        this.guardLoading()
        const wb = this.wb
        const results = this.withCmd(req.cmdId, () => {
          const run = () => req.calls.map(([mod, name, ...args]) => {
            const m = HOST_MODULES[mod]
            const fn = m?.[name]
            if (typeof fn !== 'function') throw new Error(`Unknown host command ${mod}.${name}`)
            const revived = reviveArgs(wb, args, (ref) => this.clips.get(ref))
            return serializeResult(mod === 'wb' ? (fn as (...a: unknown[]) => unknown).apply(wb, revived) : (fn as (...a: unknown[]) => unknown)(wb, ...revived))
          })
          if (req.history === 'none') return wb.withoutHistory(run, req.origin)
          return req.label ? wb.transact(req.label, run, req.origin) : run()
        })
        return { value: this.reply({ value: results }) }
      }
      case 'op': {
        this.checkEpoch(req.epoch)
        const op = DOC_OPS[req.name]
        if (!op) throw new Error(`Unknown host operation ${req.name}`)
        if (!op.readOnly) this.guardLoading()
        const arg = reviveArgs(this.wb, [req.arg], (ref) => this.clips.get(ref))[0]
        const res: OpResult = this.withCmd(req.cmdId, () => op.run(this.ctxOf(req), arg)) ?? {}
        return { value: this.reply(res) }
      }
      case 'undo':
      case 'redo': {
        this.checkEpoch(req.epoch)
        this.guardLoading()
        const done = this.withCmd(req.cmdId, () => (req.type === 'undo' ? this.wb.undo() : this.wb.redo()))
        return { value: this.reply({ value: done }) }
      }
      case 'query': {
        this.checkEpoch(req.epoch)
        if (req.name === 'copy') return { value: this.reply({ value: this.copy(req) }) }
        const format = (req.arg as { format?: 'xlsx' | 'xlsm' } | undefined)?.format
        if (req.name === 'fileFacts') return fileFacts(this.wb, { format }).then((value) => ({ value: this.reply({ value }) }))
        if (req.name === 'fileConnections') return import('@core/io/queriesXml').then((m) => m.fileConnections(this.wb)).then((value) => ({ value: this.reply({ value }) }))
        if (req.name === 'exportOds') return import('@core/io/foreign/odsExport').then((m) => m.exportOds(this.wb, { activeSheetId: this.ctxOf(req).sheetId })).then((value) => ({ value: this.reply({ value }), transfer: [value.bytes.buffer as ArrayBuffer] }))
        if (req.name === 'exportXlsx') return exportXlsx(this.wb, { format }).then((bytes) => ({ value: this.reply({ value: bytes }), transfer: [bytes.buffer as ArrayBuffer] }))
        if (req.name === 'sheetLines') {
          const sheet = this.wb.getSheet(String(req.arg))
          const meta: MetaDelta = { history: this.history(), sheets: sheet ? [this.sheetMeta(sheet, { props: false, lines: true, notes: false })] : [] }
          return { value: this.reply({ value: meta }), transfer: metaTransfers(meta) }
        }
        const q = DOC_QUERIES[req.name]
        if (!q) throw new Error(`Unknown host query ${req.name}`)
        const answer = q(this.ctxOf(req), req.arg)
        return answer instanceof Promise ? answer.then((value) => ({ value: this.reply({ value }) })) : { value: this.reply({ value: answer }) }
      }
      case 'tool':
        return this.tool(req)
      case 'cancelFlags':
        this.cancelFlags = req.flags
        return { value: this.reply() }
      case 'save':
        return this.save(req)
      case 'saveDone': {
        const job = this.saveJobs.get(req.jobId)
        this.saveJobs.delete(req.jobId)
        if (job) req.commit ? job.commit() : job.abandon()
        if (req.invalidate) this.mirror?.invalidate()
        return { value: this.reply() }
      }
      case 'recoverySnapshot':
        throw new Error('AutoRecover snapshots are not available in background-thread mode yet.')
    }
  }

  /**
   * Save straight to the io-host from this thread: snapshot (O(dirty blocks)), encode, and post the
   * request with the main-issued token. The block buffers never visit the UI thread.
   */
  private async saveToIo(req: Extract<HostRequest, { type: 'saveToIo' }>): Promise<HostResult> {
    this.checkEpoch(req.epoch)
    if (!this.io.ready) return { value: this.reply({ value: { kind: 'noPort' } }) }
    this.mirror ??= new SaveMirror(this.wb)
    const job = beginHostSave(this.wb, this.mirror, { format: req.format })
    if (req.journalReset && this.journal) this.resetJournal()
    const journalGen = this.journalGen
    const token = this.tokenOf(job.token)
    try {
      const r = await this.io.save(req.token, await job.request())
      if (r.type === 'saved') {
        job.commit()
        return { value: this.reply({ value: { kind: 'saved', path: r.path, result: r.result, token, journalGen } }) }
      }
      job.abandon()
      if (r.code === 'missing') this.mirror.invalidate()
      return { value: this.reply({ value: { kind: 'failed', code: r.code, message: r.message } }) }
    } catch (e) {
      job.abandon()
      this.mirror.invalidate()
      return { value: this.reply({ value: { kind: 'portGone', message: e instanceof Error ? e.message : String(e) } }) }
    }
  }

  private async save(req: Extract<HostRequest, { type: 'save' }>): Promise<HostResult> {
    {
        this.checkEpoch(req.epoch)
        this.mirror ??= new SaveMirror(this.wb)
        const job = beginHostSave(this.wb, this.mirror, { format: req.format })
        // AutoRecover: changes from here on belong to the journal that starts at this snapshot.
        if (req.journalReset && this.journal) this.resetJournal()
        const journalGen = this.journalGen
        const jobId = this.nextJob++
        this.saveJobs.set(jobId, job)
        try {
          const request = await job.request()
          const transfer: Transferable[] = []
          for (const refs of Object.values(request.blocks)) for (const b of refs) collectBuffers(b, transfer)
          return { value: this.reply({ value: { jobId, request, token: this.tokenOf(job.token), journalGen } }), transfer: dedupe(transfer) }
        } catch (e) {
          this.saveJobs.delete(jobId)
          job.abandon()
          throw e
        }
    }
  }

  /**
   * A streamed open delivered more cells: the visible tiles, the sheet list (sheets appear as they
   * stream in), and line data only for sheets whose line maps grew.
   */
  private pushStreamed(): void {
    this.revision++
    const wb = this.wb
    const meta: MetaDelta = { history: this.history(), order: wb.sheets.map((s) => s.id), sheets: [] }
    const vp = this.viewport
    for (const sheet of wb.sheets) {
      const known = this.sentNotes.has(sheet.id)
      const lines = this.lineSig.has(sheet.id) && this.lineSig.get(sheet.id) !== lineSignature(sheet)
      if (!known || lines || vp?.sheetId === sheet.id) meta.sheets!.push(this.sheetMeta(sheet, { props: !known, lines: lines || (!known && vp?.sheetId === sheet.id), notes: !known }))
    }
    const sheet = vp && wb.getSheet(vp.sheetId)
    const tiles: Tile[] = []
    if (vp && sheet) for (const [tr, tc] of rectTiles(vp.rects)) tiles.push(this.encode(sheet, tr, tc))
    this.out.post({ push: 'commit', epoch: this.epoch, revision: this.revision, origin: 'import', structural: [], meta, tiles, stale: [] }, metaTransfers(meta, tileTransfers(tiles)))
  }

  /** Copy: the clipboard payload (TSV + HTML) and an internal snapshot kept here by id. */
  private copy(req: Extract<HostRequest, { type: 'query' }>): unknown {
    const { ranges, all } = req.arg as { ranges: RangeAddress[]; all?: boolean }
    const ctx = this.ctxOf(req)
    // `all`: a cut takes every cell, also the filtered ones.
    const data = all ? commands.snapshotRange(ctx.wb, ctx.sheetId, ranges[0]) : commands.withObjects(ctx.wb, commands.copyRanges(ctx.wb, ctx.sheetId, ranges))
    const payload = copyPayload(ctx.wb, ctx.sheet, data.source, data)
    return { ...payload, ref: keepClip(ctx.wb, data) }
  }

  private async load(req: Extract<HostRequest, { type: 'load' }>): Promise<HostResult> {
    let wb: Workbook
    if (req.kind === 'new') {
      wb = new Workbook({ empty: true })
      wb.sheets.push(new Sheet(req.sheetId ?? newId('sheet'), 'Sheet1'))
    }
    else if (req.kind === 'csv') wb = importCsv(req.bytes!, { sheetName: req.sheetName ?? 'Sheet1', delimiter: req.delimiter })
    else {
      const bytes = req.bytes!
      const previous = this.epoch > 0 ? this.wb : null
      const signal = { aborted: false }
      this.loadSignal = signal
      this.loading = true
      let shown = false
      try {
        const name = req.name ?? null
        this.out.post({ push: 'progress', epoch: this.epoch, loaded: 0, total: 0, name }, [])
        wb = await importXlsxFast(bytes.slice(), {
          scan: inlineScan,
          signal,
          onFirstScreen: (w) => {
            // Read-only first screen: the real engine is attached at the end.
            shown = true
            w.engine = loadingEngine()
            this.install(w, true)
            this.out.post({ push: 'status', epoch: this.epoch, text: `Opening ${req.name ?? 'workbook'}…` }, [])
          },
          onProgress: (loaded, total) => {
            this.out.post({ push: 'progress', epoch: this.epoch, loaded, total, name }, [])
            if (shown) this.pushStreamed()
          }
        }).catch(async (e) => {
          if (e instanceof ImportCancelled) throw e
          console.warn('Fast open failed in the document host; using the classic importer', e)
          return importXlsx(bytes)
        })
        if (req.journal) applyJournal(wb, decodeJournal(req.journal))
        else if (cachedValuesTrusted(wb)) setLoadHint(wb, { trustCachedValues: true })
        wb.engine = null
        createEngine(wb)
      } catch (e) {
        // Cancelled (or failed after the first screen): the previous document comes back.
        if (shown && previous) this.install(previous, true)
        throw e
      } finally {
        this.loading = false
        if (this.loadSignal === signal) this.loadSignal = null
        this.out.post({ push: 'status', epoch: this.epoch, text: null }, [])
        this.out.post({ push: 'progress', epoch: this.epoch, loaded: 0, total: -1, name: null }, [])
      }
    }
    this.install(wb, true)
    return { value: this.reply({ value: { sheetId: (wb.sheets.find((s) => !s.props.hidden) ?? wb.sheets[0]).id } }) }
  }

  /** Cancel flags shared with the UI (a queued Claude tool can be cancelled while this thread is busy). */
  private cancelFlags: Int32Array | null = null

  private tool(req: Extract<HostRequest, { type: 'tool' }>): HostResult {
    this.checkEpoch(req.epoch)
    this.guardLoading()
    // Checked immediately before running: a request cancelled or expired while it waited in the
    // queue (behind a long sort, say) must change nothing.
    if (req.cancelSlot !== undefined && this.cancelFlags && Atomics.load(this.cancelFlags, req.cancelSlot) === 1) throw new Error('Tool cancelled before it ran. No changes made.')
    if (req.deadline !== undefined && Date.now() > req.deadline) throw new Error('Tool request expired before it ran. No changes made.')
    const out: Partial<HostReply> = {}
    let selection = req.selection
    let activeSheetId = req.sheetId
    let replaced: Workbook | null = null
    const ctx: ToolContext = {
      wb: this.wb, activeSheetId, selection, dirty: req.dirty,
      setActiveSheet: (id) => { activeSheetId = id; ctx.activeSheetId = id; out.activeSheetId = id },
      setSelection: (s) => { selection = s; ctx.selection = s; out.selection = s },
      replaceWorkbook: (wb) => { replaced = wb }
    }
    const result = this.withCmd(req.cmdId, () => executeTool(ctx, req.tool, req.args))
    if (replaced) {
      this.install(replaced, true, { replaced: true })
      out.selection = undefined
      out.activeSheetId = undefined
    }
    return { value: this.reply({ ...out, value: result }) }
  }
}

/** Distinct tiles of a rect list (rects may overlap). */
function rectTiles(rects: TileRect[]): [number, number][] {
  const seen = new Set<string>()
  const out: [number, number][] = []
  for (const r of rects)
    for (let tr = r.tr0; tr <= r.tr1; tr++)
      for (let tc = r.tc0; tc <= r.tc1; tc++) {
        const k = tr + ':' + tc
        if (!seen.has(k)) { seen.add(k); out.push([tr, tc]) }
      }
  return out
}

/** Tiles covering a sheet's used range. */
function usedTiles(sheet: Sheet): [number, number][] {
  const u = sheet.usedRange()
  if (!u) return []
  const out: [number, number][] = []
  for (let tr = Math.floor(u.start.row / TILE_ROWS); tr <= Math.floor(u.end.row / TILE_ROWS); tr++)
    for (let tc = Math.floor(u.start.col / TILE_COLS); tc <= Math.floor(u.end.col / TILE_COLS); tc++) out.push([tr, tc])
  return out
}

type IoReply =
  | { type: 'saved'; id: number; path: string; result: { bytes: number; ms: number; blocks: number; reusedBlocks: number } }
  | { type: 'failed'; id: number; code: 'missing' | 'failed' | 'denied'; message: string }

/** The renderer side of the io-host port protocol (see files/ioPort.ts), run in the worker. */
class IoPortClient {
  private port: MessagePort | null = null
  private nextId = 1
  private pending = new Map<number, { resolve: (r: IoReply) => void; reject: (e: Error) => void; ackTimer?: ReturnType<typeof setTimeout> }>()
  get ready(): boolean { return this.port !== null }
  attach(port: MessagePort | null): void {
    this.drop()
    if (!port) return
    this.port = port
    port.onmessage = (m: MessageEvent) => {
      const r = m.data as IoReply | { type: 'ack'; id: number }
      const p = r && this.pending.get(r.id)
      if (!p) return
      clearTimeout(p.ackTimer)
      if (r.type === 'ack') return
      this.pending.delete(r.id)
      p.resolve(r)
    }
    port.start()
  }
  private drop(): void {
    this.port?.close()
    this.port = null
    for (const [id, p] of this.pending) { this.pending.delete(id); p.reject(new Error('The background saver restarted')) }
  }
  save(token: string, request: unknown): Promise<IoReply> {
    const port = this.port
    if (!port) return Promise.reject(new Error('No io-host port'))
    const id = this.nextId++
    return new Promise((resolve, reject) => {
      // No receipt within 5 s: the message was lost (port broken).
      const ackTimer = setTimeout(() => { if (this.pending.delete(id)) { this.drop(); reject(new Error('The background saver did not answer')) } }, 5000)
      this.pending.set(id, { resolve, reject, ackTimer })
      // Serialised here, in the worker; Electron delivers it straight to the io-host.
      try { port.postMessage({ type: 'save', id, token, request }) } catch (e) { clearTimeout(ackTimer); this.pending.delete(id); reject(e as Error) }
    })
  }
}

/** Line map -> typed index/value arrays. */
function pairs(m: Iterable<[number, number]>): LinePairs {
  const idx: number[] = [], v: number[] = []
  for (const [i, x] of m) { idx.push(i); v.push(x) }
  return { idx: Int32Array.from(idx), v: Float64Array.from(v) }
}

const lineSignature = (s: Sheet): string => `${s.rowHeights.size}|${s.colWidths.size}|${s.rowStyles.size}|${s.colStyles.size}|${s.hiddenRows.size}|${s.hiddenCols.size}`

function changeLite(cs: ChangeSet): ChangeLite {
  const cells: [string, number[]][] = []
  let n = 0
  let truncated = false
  for (const [id, keys] of cs.cells) {
    if (n + keys.size > CHANGE_KEYS_CAP) { truncated = true; cells.push([id, []]); continue }
    n += keys.size
    cells.push([id, [...keys]])
  }
  return {
    cells, truncated: truncated || undefined, layout: [...cs.layout], sheetProps: [...cs.sheetProps], sheetList: cs.sheetList, names: cs.names, links: cs.links,
    structural: cs.structural.map((s) => ({ ...s, ids: undefined, dropped: undefined }) as StructuralChange)
  }
}

function loadingEngine(): NonNullable<Workbook['engine']> {
  return {
    onChange() {}, rebuild() {}, recalculate() {},
    adjustFormula: (f: string) => f,
    translateFormula: (f: string) => f,
    evaluate: () => ({ type: 'error', code: '#BUSY!' as never }),
    validate: () => null
  } as unknown as NonNullable<Workbook['engine']>
}

function collectBuffers(v: unknown, out: Transferable[]): void {
  if (!v || typeof v !== 'object') return
  if (ArrayBuffer.isView(v)) {
    const b = v.buffer
    if (b instanceof ArrayBuffer && v.byteOffset === 0 && v.byteLength === b.byteLength) out.push(b)
    return
  }
  if (Array.isArray(v)) for (const x of v) collectBuffers(x, out)
  else for (const x of Object.values(v)) collectBuffers(x, out)
}

function dedupe(list: Transferable[]): Transferable[] {
  return [...new Set(list)]
}


/**
 * DocumentHost client (UI thread): owns the worker, the view replica of the current epoch, the
 * viewport tile cache and optimistic echoes. See docs/PERFORMANCE_PLAN.md, "DocumentHost".
 */
import { MAX_COLS, cellKey } from '@core/model/address'
import type { Cell } from '@core/model/types'
import { StringTable } from '@core/model/sheet'
import type { ChangeSet, Workbook } from '@core/model/workbook'
import { parseInput } from '@core/commands/input'
import type { Region } from '@core/locale/region'
import { createWorkerRpc } from '../workers/rpc'
import { applyTile, tileKeys, tilesFor } from './tiles'
import { report, reportUndo, type TappedCall } from './tap'
import { QUIT_PENDING_MESSAGE, ViewSheet, ViewWorkbook, type HostLink, type OwnViews, type RecordedBatch } from './viewWorkbook'
import { isQuitPending } from '../lifecycle/quitGate'
import {
  TILE_COLS, TILE_ROWS, inRects, isHostPush, tileKey, type TileRect,
  type DocContext, type HostPush, type HostReply, type HostRequest, type MetaDelta, type RecordedCall, type Tile
} from './protocol'
import type { CfResult } from '../grid/cf'
import { setSparkSourceResolver } from '../grid/sparklines'
import { setJournalText } from './current'
import type { OpResult } from './docOps'

/** Tiles kept in the replica (LRU); 192 × 2048 cells ≈ 400k cells at most. */
export const MAX_TILES = 192
/** UI-thread time per frame for installing fetched tiles. */
const INSTALL_BUDGET_MS = 3
/**
 * With the next frame. A window that is covered or minimised draws none, and its copy of the
 * document has to stay current all the same: what it shows first when it is uncovered, and what is
 * read from the copy until then. So a timer stands in for the frame that does not come.
 */
const FRAME_LATE_MS = 250
const undrawn = () => typeof document !== 'undefined' && document.visibilityState === 'hidden'
function frame(fn: () => void): void {
  if (typeof requestAnimationFrame !== 'function') return queueMicrotask(fn)
  const go = () => { clearTimeout(timer); globalThis.cancelAnimationFrame?.(id); fn() }
  const id = requestAnimationFrame(go), timer = setTimeout(go, undrawn() ? 0 : FRAME_LATE_MS)
}
/** Tile requests in flight at once, and tiles per request. */
const MAX_INFLIGHT = 4
const BATCH = 6

interface TileRec {
  /** Tiles encoded before this revision are out of date for this slot (see commit). */
  minRev?: number
  sheetId: string
  tr: number
  tc: number
  rev: number
  keys: number[]
  stale: boolean
  cf: Map<number, CfResult> | null
  spark: Map<number, { v: (number | null)[]; gr: { min: number; max: number } | null }> | null
}

interface Echo {
  sheetId: string
  cells: [number, Cell | null][]
}

export interface ClientHooks {
  /** A host open's progress (total -1: finished or cancelled). */
  progress?(loaded: number, total: number, name: string | null): void
  /** A new document (epoch) replaced the previous one. */
  reset(view: ViewWorkbook, info: { replaced: boolean; filePath?: string | null }): void
  /** The current document changed (null: only tiles arrived — redraw). */
  changed(cs: ChangeSet | null): void
  status(text: string | null): void
  error(message: string): void
  /** Current active sheet + selection, sent with every op. */
  context(): DocContext
  /** The host worker failed (crashed, exited, unreadable messages): the document is gone. */
  fatal?(reason: string): void
  /** The host has not answered for a long time (true), or answered again (false). */
  hung?(on: boolean): void
}

export interface Transport {
  request(value: HostRequest, transfer?: Transferable[]): Promise<HostReply>
  onPush(fn: (p: HostPush) => void): void
  /** The other side is gone for good (worker crashed / exited / unreadable message). */
  onFatal?(fn: (reason: string) => void): void
  dispose(): void
}

/** Watchdog: requests outstanding and nothing heard from the host for this long = not responding. */
export const HANG_MS = { value: 45_000 }

/**
 * A settled value that runs its callbacks synchronously: the in-process transport's replies, so a
 * whole request/response (and the pushes it causes) completes inside the caller's call stack.
 */
export class Settled<T> implements PromiseLike<T> {
  constructor(readonly ok: boolean, readonly v: unknown) {}
  then<A = T, B = never>(onOk?: ((v: T) => A | PromiseLike<A>) | null, onErr?: ((e: unknown) => B | PromiseLike<B>) | null): PromiseLike<A | B> {
    try {
      if (this.ok) return onOk ? settle(onOk(this.v as T)) : (this as unknown as Settled<A>)
      return onErr ? settle(onErr(this.v)) : (this as unknown as Settled<B>)
    } catch (e) {
      return new Settled<A | B>(false, e)
    }
  }
  catch<B = never>(onErr?: (e: unknown) => B | PromiseLike<B>): PromiseLike<T | B> {
    return this.then(undefined, onErr)
  }
  finally(fn?: () => void): PromiseLike<T> {
    fn?.()
    return this
  }
}
/** The settled outcome of an in-process reply (undefined for real promises / plain values). */
export function unwrapSettled(x: unknown): { ok: boolean; v: unknown } | undefined {
  return x instanceof Settled ? { ok: x.ok, v: x.v } : undefined
}

function settle<X>(x: X | PromiseLike<X>): PromiseLike<X> {
  return x instanceof Settled || (x && typeof (x as PromiseLike<X>).then === 'function') ? (x as PromiseLike<X>) : new Settled<X>(true, x)
}

/** Something that handles host requests (HostCore). */
export interface RequestHandler {
  handle(req: HostRequest): { value: HostReply } | Promise<{ value: HostReply }>
}

/**
 * In-process transport (tests, environments without Workers): the host runs on this thread and
 * replies synchronously; nothing is cloned.
 */
export function inProcessTransport(make: (post: (p: HostPush) => void) => RequestHandler): Transport {
  const listeners: ((p: HostPush) => void)[] = []
  const core = make((p) => { for (const fn of listeners) fn(p) })
  return {
    request: (v) => {
      try {
        const r = core.handle(v)
        if (r instanceof Promise) return r.then((x) => x.value)
        return new Settled<HostReply>(true, r.value) as unknown as Promise<HostReply>
      } catch (e) {
        return new Settled<HostReply>(false, e) as unknown as Promise<HostReply>
      }
    },
    onPush: (fn) => listeners.push(fn),
    dispose: () => {}
  }
}

/** Transport over a dedicated worker. */
export function workerTransport(worker: Worker): Transport {
  const rpc = createWorkerRpc<HostRequest, HostReply>(worker, 10 * 60_000)
  return {
    request: (v, t) => rpc.request(v, t),
    onPush: (fn) => worker.addEventListener('message', (e: MessageEvent) => { if (isHostPush(e.data)) fn(e.data) }),
    onFatal: (fn) => {
      let fired = false
      const fail = (reason: string) => { if (!fired) { fired = true; fn(reason) } }
      worker.addEventListener('error', (e: Event) => fail((e as ErrorEvent).message || 'The document worker stopped'))
      worker.addEventListener('messageerror', () => fail('A message from the document worker could not be read'))
    },
    dispose: () => rpc.dispose()
  }
}

/** Requests that can change the document (counted by pendingMutations). */
const MUTATING = new Set<HostRequest['type']>(['batch', 'op', 'undo', 'redo', 'tool', 'call', 'load', 'adopt'])

export class DocClient implements HostLink {
  epoch = 0
  revision = 0
  view: ViewWorkbook
  private tiles = new Map<string, TileRec>()
  private requested = new Set<string>()
  private inflight = 0
  private vp: { sheetId: string; rects: TileRect[]; key: string } | null = null
  private nextCmd = 1
  private echoes = new Map<number, Echo>()
  private pendingEcho: Echo[] = []
  private evicted: string[] = []
  /** Per sheet: the revision of its last structural edit (older tiles are wrong positionally). */
  private sheetMinRev = new Map<string, number>()
  /** Tiles pinned by hydrate(): kept installed and current until released. */
  private pins = new Map<string, number>()
  private tokens = new Map<number, object>()
  private filePathForNextReset: string | null | undefined
  private changedScheduled = false
  /** Resolves when the first document is live. */
  ready: Promise<void>
  private markReady!: () => void
  /** Last error from an op (tests / diagnostics). */
  lastError: string | null = null

  /** Full mirror (in-process test mode): every tile is kept; no viewport, no eviction. */
  readonly fullMirror: boolean

  constructor(private transport: Transport, private hooks: ClientHooks, initialSheetId: string, opts: { fullMirror?: boolean; attach?: OwnViews } = {}) {
    this.fullMirror = !!opts.fullMirror
    setSparkSourceResolver((wb) => (wb === this.view ? { values: (s, r, c) => this.sparkAt(s, r, c)?.v ?? null, groupRange: (s, r, c) => this.sparkAt(s, r, c)?.gr ?? null } : null))
    this.ready = new Promise((r) => (this.markReady = r))
    this.view = new ViewWorkbook(1, this, this.tokens)
    // A placeholder that matches the host's first document (same sheet id) so the UI can paint
    // and even record edits before the worker has started.
    const first = new ViewSheet(initialSheetId, 'Sheet1')
    this.view.sheets = [first]
    this.view.ownViews = opts.attach ?? null
    transport.onPush((p) => { this.heard(); this.onPush(p) })
    transport.onFatal?.((reason) => this.die(reason))
    this.epoch = 1
    void this.send(opts.attach ? { type: 'attach' } : { type: 'load', epoch: 0, kind: 'new', sheetId: initialSheetId }).catch((e) => hooks.error(String(e)))
  }

  dispose(): void {
    this.transport.dispose()
  }

  // ----- requests -----------------------------------------------------------

  /** The host failed: the replica is all that's left (partial). Nothing is sent any more. */
  dead: string | null = null
  /** Requests sent and not yet answered (any kind), and when the host was last heard from. */
  private outstanding = 0
  private lastHeard = Date.now()
  private watchdog: ReturnType<typeof setInterval> | null = null
  private hung = false

  /** "Keep waiting": report the next long silence again. */
  resetHang(): void {
    this.hung = false
    this.lastHeard = Date.now()
  }

  private heard(): void {
    this.lastHeard = Date.now()
    if (this.hung) { this.hung = false; this.hooks.hung?.(false) }
  }

  private die(reason: string): void {
    if (this.dead) return
    this.dead = reason
    this.view.frozen = this.view.ownViews ? 'This window no longer shows the workbook.' : 'The document engine stopped, so this document can’t be edited. Recover it from AutoRecover.'
    if (this.watchdog) { clearInterval(this.watchdog); this.watchdog = null }
    this.lastError = reason
    this.hooks.fatal?.(reason)
  }

  private armWatchdog(): void {
    if (this.watchdog || this.fullMirror) return
    this.watchdog = setInterval(() => {
      if (!this.outstanding) { clearInterval(this.watchdog!); this.watchdog = null; return }
      if (!this.hung && Date.now() - this.lastHeard > HANG_MS.value) { this.hung = true; this.hooks.hung?.(true) }
    }, Math.min(1000, HANG_MS.value / 4))
    ;(this.watchdog as { unref?: () => void }).unref?.()
  }

  private send(req: HostRequest, transfer?: Transferable[]): Promise<HostReply> {
    if (this.dead) return Promise.reject(new Error(`The document engine stopped (${this.dead}). Recover the document from AutoRecover.`))
    // Execution time: a change on its way to the host is refused once a quit is pending (asked live).
    if (MUTATING.has(req.type) && req.type !== 'load' && req.type !== 'adopt' && !(req.type === 'call' && req.read) && isQuitPending()) return Promise.reject(new Error(QUIT_PENDING_MESSAGE))
    if (!this.outstanding) this.lastHeard = Date.now()
    this.outstanding++
    this.armWatchdog()
    const p = this.transport.request(req, transfer)
    const settle = () => { this.outstanding--; if (!this.dead) this.heard() }
    p.then(settle, settle)
    if (MUTATING.has(req.type) && !(req.type === 'call' && req.read)) this.track(p, req.type !== 'load' && req.type !== 'adopt')
    return p
  }

  /**
   * Mutating requests sent and not yet answered. The host handles requests in order and pushes a
   * request's commit before its reply, so once these settle, history/dirty state is current.
   * Until then the document may hold changes the replica's history doesn't show yet.
   */
  private mutations = new Set<Promise<unknown>>()
  get pendingMutations(): number {
    return this.mutations.size
  }
  /** Of those, the edits that make history (not loads): an Undo queues behind them. */
  pendingEdits = 0
  private track(p: Promise<unknown>, edit: boolean): void {
    const done = p.then(() => {}, () => {})
    this.mutations.add(done)
    if (edit) this.pendingEdits++
    if (this.mutations.size === 1) this.scheduleChanged()
    void done.then(() => {
      this.mutations.delete(done)
      if (edit) this.pendingEdits--
      if (!this.mutations.size) this.scheduleChanged()
    })
  }

  /**
   * Ordered barrier: resolves true when every mutating request sent so far has been answered (its
   * commit installed), false after `timeoutMs` (the host is busy or gone).
   */
  async barrier(timeoutMs = 30_000): Promise<boolean> {
    const deadline = Date.now() + timeoutMs
    while (this.mutations.size) {
      const left = deadline - Date.now()
      if (left <= 0) return false
      let timer: ReturnType<typeof setTimeout> | undefined
      const timedOut = await Promise.race([
        Promise.all([...this.mutations]).then(() => false),
        new Promise<boolean>((r) => { timer = setTimeout(() => r(true), left) })
      ])
      clearTimeout(timer)
      if (timedOut) return false
    }
    return true
  }

  /** Load a document into the host. Resolves when the final document is installed. */
  async load(kind: 'new' | 'xlsx' | 'csv', bytes?: Uint8Array, opts: { name?: string; delimiter?: string; sheetName?: string; filePath?: string | null; journal?: string } = {}): Promise<HostReply> {
    this.filePathForNextReset = opts.filePath ?? null
    const transfer = bytes ? [bytes.buffer as ArrayBuffer] : []
    return this.send({ type: 'load', epoch: this.epoch, kind, bytes, name: opts.name, delimiter: opts.delimiter, sheetName: opts.sheetName, journal: opts.journal }, transfer)
  }

  /** Hand an existing Workbook to an in-process host (tests / local documents). */
  adopt(wb: Workbook, info: { filePath?: string | null } = {}): Promise<HostReply> {
    this.filePathForNextReset = info.filePath ?? null
    return this.send({ type: 'adopt', epoch: this.epoch, wb })
  }

  /** Run a hostable function (host/modules.ts) on the host and get its serialized result. */
  call<T>(mod: string, name: string, args: unknown[], read: boolean, ctx = this.hooks.context()): Promise<T> {
    const cmdId = this.cmd(), done = read ? undefined : report([[mod, name, ...args]])
    return this.send({ type: 'call', epoch: this.epoch, cmdId, mod, name, args, read, ...ctx }).then((r) => { done?.(true, r.value); return r.value as T }, (e) => { done?.(false); throw e })
  }

  private cmd(): number {
    return this.nextCmd++
  }

  batch(b: RecordedBatch): void {
    const cmdId = this.cmd()
    const echoes = this.pendingEcho.splice(0)
    if (echoes.length) {
      const merged: Echo = { sheetId: echoes[0].sheetId, cells: echoes.flatMap((e) => e.cells) }
      this.echoes.set(cmdId, merged)
    }
    const ctx = this.hooks.context()
    const done = report(b.calls as unknown as TappedCall[], b.label)
    this.send({ type: 'batch', epoch: this.epoch, cmdId, label: b.label, origin: b.origin, history: b.history, calls: b.calls, ...ctx })
      .then(() => { this.completed(cmdId); done(true) }, (e: Error) => { done(false); this.failed(cmdId, e) })
  }

  /**
   * A command's reply: its commit (pushed before the reply) normally retired its echo already. An
   * echo still here means the host changed nothing there (a no-op such as "01" over 1, or a partial
   * result): drop it and refetch its cells, so it can never mask a later value.
   */
  private completed(cmdId: number): void {
    const echo = this.echoes.get(cmdId)
    if (!echo) return
    this.echoes.delete(cmdId)
    this.refetchEcho(echo)
  }

  private failed(cmdId: number, e: Error): void {
    const echo = this.echoes.get(cmdId)
    this.echoes.delete(cmdId)
    if (echo) this.refetchEcho(echo)
    this.lastError = e.message
    this.hooks.error(e.message)
  }

  private refetchEcho(echo: Echo): void {
    for (const [k] of echo.cells) {
      const row = Math.floor(k / MAX_COLS)
      const key = tileKey(echo.sheetId, Math.floor(row / TILE_ROWS), Math.floor((k - row * MAX_COLS) / TILE_COLS))
      const rec = this.tiles.get(key)
      // The tile did not have a cell that was typed into an empty one: it goes with the next copy of the tile.
      if (rec) { rec.stale = true; rec.keys.push(k) }
      else this.view.getSheet(echo.sheetId)?.cells.delete(k)
    }
    this.pump()
    this.scheduleChanged()
  }

  undo(): void {
    const cmdId = this.cmd()
    reportUndo('undo')
    this.send({ type: 'undo', epoch: this.epoch, cmdId }).catch((e: Error) => this.failed(cmdId, e))
  }

  redo(): void {
    const cmdId = this.cmd()
    reportUndo('redo')
    this.send({ type: 'redo', epoch: this.epoch, cmdId }).catch((e: Error) => this.failed(cmdId, e))
  }

  recalc(): void {
    void this.op('recalc').catch((e: Error) => this.hooks.error(e.message))
  }

  /** The host reads and writes texts by the user's region too. */
  setRegion(region: Region): void {
    void this.send({ type: 'region', region }).catch((e: Error) => this.hooks.error(e.message))
  }

  /** Run a named doc op (host/docOps.ts DOC_OPS) on the host. */
  op(name: string, arg?: unknown, ctx = this.hooks.context()): Promise<OpResult> {
    const cmdId = this.cmd(), done = report([['op', name, arg]])
    return this.send({ type: 'op', epoch: this.epoch, cmdId, name, arg, ...ctx })
      .then((r) => { const result = { message: r.message, selection: r.selection, activeSheetId: r.activeSheetId, value: r.value }; done(true, result); return result }, (e) => { done(false); throw e })
  }

  /** Run a read-only query (host/docOps.ts DOC_QUERIES) on the host. */
  query<T = unknown>(name: string, arg?: unknown, ctx = this.hooks.context(), epoch = this.epoch): Promise<T> {
    return this.send({ type: 'query', epoch, name, arg, ...ctx }).then((r) => r.value as T)
  }

  /** Claude tool call on the host. */
  tool(tool: string, args: unknown, dirty: boolean, ctx = this.hooks.context(), req: { requestId?: string; deadline?: number } = {}): Promise<HostReply> {
    const cmdId = this.cmd()
    const cancelSlot = req.requestId !== undefined ? this.cancelSlotFor(req.requestId) : undefined
    const p = this.send({ type: 'tool', epoch: this.epoch, cmdId, tool, args, dirty, requestId: req.requestId, deadline: req.deadline, cancelSlot, ...ctx })
    if (req.requestId !== undefined) {
      const id = req.requestId
      const release = () => { if (this.cancelSlots.get(id) === cancelSlot) this.cancelSlots.delete(id) }
      p.then(release, release)
    }
    return p
  }

  /**
   * Cancel a queued tool call: sets its shared flag, which the host reads right before running it
   * (works while the host is busy with earlier requests). False: unknown, or flags unavailable.
   */
  cancelTool(requestId: string): boolean {
    const slot = this.cancelSlots.get(requestId)
    if (slot === undefined || !this.cancelFlags) return false
    Atomics.store(this.cancelFlags, slot, 1)
    return true
  }

  private cancelFlags: Int32Array | null = null
  private cancelSlots = new Map<string, number>()
  private nextSlot = 0
  private cancelSlotFor(requestId: string): number | undefined {
    if (!this.cancelFlags) {
      if (typeof SharedArrayBuffer === 'undefined') return undefined
      try {
        this.cancelFlags = new Int32Array(new SharedArrayBuffer(256 * 4))
      } catch {
        return undefined // not cross-origin isolated
      }
      void this.send({ type: 'cancelFlags', flags: this.cancelFlags }).catch(() => {})
    }
    const slot = this.nextSlot++ % this.cancelFlags.length
    Atomics.store(this.cancelFlags, slot, 0)
    this.cancelSlots.set(requestId, slot)
    return slot
  }

  /** Begin a host save: the revision-consistent snapshot for the io-host. */
  async saveSnapshot(opts: { journalReset?: boolean; epoch?: number; format?: 'xlsx' | 'xlsm' } = {}): Promise<{ jobId: number; request: unknown; token: object; epoch: number; journalGen: number }> {
    // The document the save started on (the host rejects a request for a replaced one).
    const epoch = opts.epoch ?? this.epoch
    const r = await this.send({ type: 'save', epoch, journalReset: opts.journalReset, format: opts.format })
    const v = r.value as { jobId: number; request: unknown; token: number; journalGen: number }
    return { jobId: v.jobId, request: v.request, token: this.view.tokenFor(v.token), epoch, journalGen: v.journalGen }
  }

  /** Let another window on the document in (host/views.ts), or say that it is gone. */
  openView(id: number, port: MessagePort): Promise<unknown> { return this.send({ type: 'openView', id, port }, [port]) }
  closeView(id: number): Promise<unknown> { return this.send({ type: 'closeView', id }) }

  /** Hand the io-host port to the host (transferred; null drops it). */
  attachIoPort(port: MessagePort | null): Promise<boolean> {
    return this.send({ type: 'ioPort', port }, port ? [port] : []).then((r) => !!r.value)
  }

  /** Save from the host straight over its io-host port (token issued by main for this window). */
  saveToIo(token: string, opts: { journalReset?: boolean; epoch?: number; format?: 'xlsx' | 'xlsm' } = {}): Promise<
    | { kind: 'saved'; path: string; result: { bytes: number; ms: number; blocks: number; reusedBlocks: number }; token: object; journalGen: number }
    | { kind: 'failed'; code: 'missing' | 'failed' | 'denied'; message: string }
    | { kind: 'portGone' | 'noPort'; message?: string }
  > {
    return this.send({ type: 'saveToIo', epoch: opts.epoch ?? this.epoch, token, journalReset: opts.journalReset, format: opts.format }).then((r) => {
      const v = r.value as { kind: string; token?: number }
      return (v.kind === 'saved' ? { ...v, token: this.view.tokenFor(v.token!) } : v) as never
    })
  }

  saveDone(jobId: number, commit: boolean, opts: { epoch?: number; invalidate?: boolean } = {}): Promise<HostReply> {
    return this.send({ type: 'saveDone', epoch: opts.epoch ?? this.epoch, jobId, commit, invalidate: opts.invalidate })
  }

  // ----- optimistic echo ----------------------------------------------------

  echo(call: RecordedCall): void {
    const [mod, name, ...args] = call
    const view = this.view
    if (mod === 'cmd' && name === 'setCellInput') {
      const [sheetId, row, col, raw] = args as [string, number, number, string]
      this.echoCell(sheetId, row, col, raw)
    } else if (mod === 'fill' && name === 'fillSelectionInput') {
      const [sheetId, , active, raw] = args as [string, unknown, { row: number; col: number }, string]
      this.echoCell(sheetId, active.row, active.col, raw)
    } else if (mod === 'cmd' && name === 'clearRange') {
      const [sheetId, range, what] = args as [string, { start: { row: number; col: number }; end: { row: number; col: number } }, string]
      if (what !== 'contents' && what !== 'all') return
      const sheet = view.getSheet(sheetId)
      if (!sheet) return
      const cells: [number, Cell | null][] = []
      for (const [a, cell] of sheet.cellsInRange(range)) {
        const k = cellKey(a.row, a.col)
        const next: Cell | null = what === 'all' || !cell.styleId ? null : { value: null, styleId: cell.styleId }
        cells.push([k, next])
        if (cells.length > 50_000) break
      }
      this.applyEcho({ sheetId, cells })
    }
  }

  private echoCell(sheetId: string, row: number, col: number, raw: string): void {
    const sheet = this.view.getSheet(sheetId)
    if (!sheet) return
    const k = cellKey(row, col)
    const old = sheet.cells.peek(k)
    let next: Cell | null
    try {
      const p = parseInput(raw)
      if (p.formula !== undefined) next = { value: old?.formula !== undefined ? old.value : null, formula: p.formula }
      else next = p.value === null ? null : { value: p.value }
    } catch {
      next = { value: raw }
    }
    if (next && old?.styleId) next.styleId = old.styleId
    if (!next && old?.styleId) next = { value: null, styleId: old.styleId }
    this.applyEcho({ sheetId, cells: [[k, next]] })
  }

  private applyEcho(e: Echo): void {
    this.pendingEcho.push(e)
    this.writeEcho(e)
    this.scheduleChanged()
  }

  private writeEcho(e: Echo, only?: { tr: number; tc: number }): void {
    const sheet = this.view.getSheet(e.sheetId)
    if (!sheet) return
    for (const [k, cell] of e.cells) {
      if (only) {
        const row = Math.floor(k / MAX_COLS)
        if (Math.floor(row / TILE_ROWS) !== only.tr || Math.floor((k - row * MAX_COLS) / TILE_COLS) !== only.tc) continue
      }
      if (cell) sheet.cells.set(k, { ...cell })
      else sheet.cells.delete(k)
    }
  }

  // ----- viewport / tiles ---------------------------------------------------

  /**
   * The grid's visible cells (called every frame; cheap when unchanged): the scrolling pane
   * r1..r2 × c1..c2 plus frozen rows [0, frozenRows) / columns [0, frozenCols).
   */
  setViewport(sheetId: string, r1: number, r2: number, c1: number, c2: number, frozenRows = 0, frozenCols = 0, pane = 'tl'): void {
    if (this.fullMirror) return
    this.ensureLines(sheetId)
    const t = tilesFor(r1, r2, c1, c2)
    // One tile row of prefetch above and below for smooth scrolling.
    const main: TileRect = { tr0: Math.max(0, t.tr0 - 1), tr1: t.tr1 + 1, tc0: t.tc0, tc1: t.tc1 }
    const rects = [main]
    if (frozenRows > 0) rects.push({ tr0: 0, tr1: Math.floor((frozenRows - 1) / TILE_ROWS), tc0: main.tc0, tc1: main.tc1 })
    if (frozenCols > 0) rects.push({ tr0: main.tr0, tr1: main.tr1, tc0: 0, tc1: Math.floor((frozenCols - 1) / TILE_COLS) })
    if (frozenRows > 0 && frozenCols > 0) rects.push({ tr0: 0, tr1: Math.floor((frozenRows - 1) / TILE_ROWS), tc0: 0, tc1: Math.floor((frozenCols - 1) / TILE_COLS) })
    // Split panes: the document is shown by several grids. Those that are gone say so (dropPane).
    this.paneRects.set(pane, { sheetId, rects: [...rects] })
    if (this.paneRects.size > 1) { rects.length = 0; for (const p of this.paneRects.values()) if (p.sheetId === sheetId) rects.push(...p.rects) }
    const key = sheetId + '|' + rects.map((r) => `${r.tr0},${r.tr1},${r.tc0},${r.tc1}`).join(';')
    if (this.vp?.key === key) return
    this.vp = { sheetId, rects: [...rects], key }
    void this.send({ type: 'viewport', epoch: this.epoch, sheetId, rects }).catch(() => {})
    this.pump()
  }

  private paneRects = new Map<string, { sheetId: string; rects: TileRect[] }>()
  dropPane(pane: string): void { this.paneRects.delete(pane) }

  private visible(rec: { sheetId: string; tr: number; tc: number }): boolean {
    const vp = this.vp
    return !!vp && vp.sheetId === rec.sheetId && inRects(vp.rects, rec.tr, rec.tc)
  }

  private viewportTiles(): [number, number][] {
    const vp = this.vp
    if (!vp) return []
    const seen = new Set<string>()
    const out: [number, number][] = []
    for (const r of vp.rects)
      for (let tr = r.tr0; tr <= r.tr1; tr++)
        for (let tc = r.tc0; tc <= r.tc1; tc++) {
          const k = tr + ':' + tc
          if (!seen.has(k)) { seen.add(k); out.push([tr, tc]) }
        }
    return out
  }

  /** True when every tile of the viewport is installed and current. */
  get viewportReady(): boolean {
    const vp = this.vp
    if (!vp) return false
    for (const [tr, tc] of this.viewportTiles()) {
      const rec = this.tiles.get(tileKey(vp.sheetId, tr, tc))
      if (!rec || rec.stale) return false
    }
    return true
  }

  private wanted(): [number, number][] {
    const vp = this.vp
    if (!vp || !this.view.getSheet(vp.sheetId)) return []
    const out: [number, number][] = []
    for (const [tr, tc] of this.viewportTiles()) {
      const key = tileKey(vp.sheetId, tr, tc)
      const rec = this.tiles.get(key)
      if ((!rec || rec.stale) && !this.requested.has(key) && !this.waiting.has(key)) out.push([tr, tc])
    }
    // Pinned (hydrated) tiles of the same sheet stay current too.
    for (const key of this.pins.keys()) {
      const rec = this.tiles.get(key)
      if (!rec?.stale || rec.sheetId !== vp.sheetId || this.requested.has(key) || this.waiting.has(key)) continue
      out.push([rec.tr, rec.tc])
    }
    return out
  }

  private pump(): void {
    if (this.dead) return
    while (this.inflight < MAX_INFLIGHT) {
      const want = this.wanted()
      if (!want.length || !this.vp) return
      const keys = want.slice(0, BATCH)
      const sheetId = this.vp.sheetId
      const epoch = this.epoch
      for (const [tr, tc] of keys) this.requested.add(tileKey(sheetId, tr, tc))
      this.inflight++
      const evict = this.evicted.splice(0)
      this.send({ type: 'tiles', epoch, sheetId, keys, evict: evict.length ? evict : undefined })
        .then((r) => {
          if (r.epoch !== this.epoch) return
          // Scrolling fetches are installed under a per-frame budget (visible tiles first), so
          // a burst of arriving tiles never makes one long frame.
          this.enqueue(r.value as Tile[])
        })
        .catch(() => {})
        .finally(() => {
          for (const [tr, tc] of keys) this.requested.delete(tileKey(sheetId, tr, tc))
          this.inflight--
          if (epoch === this.epoch) this.pump()
        })
    }
  }

  private queue: Tile[] = []
  /** Keys of the queue: they have arrived, and are not asked for again while they wait for a frame. */
  private waiting = new Set<string>()
  private draining = false

  private enqueue(tiles: Tile[]): void {
    for (const t of tiles) { this.queue.push(t); this.waiting.add(tileKey(t.sheetId, t.tr, t.tc)) }
    if (this.draining) return
    this.draining = true
    const step = () => {
      const t0 = performance.now()
      // Visible tiles first.
      this.queue.sort((a, b) => Number(this.visible(b)) - Number(this.visible(a)))
      while (this.queue.length && (undrawn() || performance.now() - t0 < INSTALL_BUDGET_MS)) { const t = this.queue.shift()!; this.waiting.delete(tileKey(t.sheetId, t.tr, t.tc)); this.install(t) }
      this.hooks.changed(null)
      if (this.queue.length) frame(step)
      else this.draining = false
      // One that was out of date by now is asked for again.
      this.pump()
    }
    frame(step)
  }

  private install(t: Tile): void {
    const key = tileKey(t.sheetId, t.tr, t.tc)
    // Encoded before a structural edit (or before the commit that staled it): positions moved.
    if (t.rev < (this.sheetMinRev.get(t.sheetId) ?? 0) || t.rev < (this.tiles.get(key)?.minRev ?? 0)) return
    const sheet = this.view.getSheet(t.sheetId)
    if (!sheet) return
    const rec = this.tiles.get(key)
    if (rec && !rec.stale && rec.rev > t.rev) return
    const keys = applyTile(sheet, t, rec?.keys ?? null)
    this.tiles.delete(key) // LRU: re-insert at the end
    this.tiles.set(key, { sheetId: t.sheetId, tr: t.tr, tc: t.tc, rev: t.rev, keys, stale: false, cf: t.cf ? new Map(t.cf) : null, spark: t.spark ? new Map(t.spark) : null })
    for (const e of this.echoes.values()) if (e.sheetId === t.sheetId) this.writeEcho(e, t)
    for (const e of this.pendingEcho) if (e.sheetId === t.sheetId) this.writeEcho(e, t)
    this.evict()
  }

  private evict(): void {
    if (this.fullMirror || this.tiles.size <= MAX_TILES) return
    const touched = new Set<string>()
    for (const [key, rec] of this.tiles) {
      if (this.tiles.size <= MAX_TILES) break
      if (this.visible(rec) || this.pins.has(key)) continue
      this.drop(key, rec)
      touched.add(rec.sheetId)
    }
    for (const id of touched) this.compactStrings(id)
  }

  /**
   * The replica's string table only grows (evicted cells leave their strings behind): once it
   * holds far more strings than the resident cells could use, rebuild the sheet's cell map with a
   * fresh table, so text memory stays bounded by the tile cache like everything else.
   */
  private compactStrings(sheetId: string): void {
    const cells = this.view.getSheet(sheetId)?.cells
    if (!cells || cells.strings.list.length <= Math.max(8192, 2 * cells.size)) return
    const all = [...cells]
    cells.clear()
    ;(cells as unknown as { strings: StringTable }).strings = new StringTable()
    for (const [k, c] of all) cells.set(k, c)
  }

  private drop(key: string, rec: TileRec): void {
    const sheet = this.view.getSheet(rec.sheetId)
    if (sheet) for (const k of rec.keys) sheet.cells.delete(k)
    this.tiles.delete(key)
    this.evicted.push(key)
  }

  /**
   * Make the replica hold every cell of `range` (at most `maxTiles` tiles, row-major from the top)
   * so synchronous UI code (chart dialogs, previews) reads complete data. The tiles stay installed
   * and are kept current until the returned release function is called.
   */
  /**
   * Pin and fetch the tiles covering `range` (at most `maxTiles`). Resolves with the release
   * function; its `complete` says whether the WHOLE range is now in the replica. Anything that
   * decides from the data must not proceed when it is false (see withRanges).
   */
  hydrate(sheetId: string, range: { start: { row: number; col: number }; end: { row: number; col: number } }, maxTiles = 512): Promise<(() => void) & { complete: boolean }> {
    if (this.fullMirror) return Promise.resolve(Object.assign(() => {}, { complete: true }))
    const t = tilesFor(range.start.row, range.end.row, range.start.col, range.end.col)
    const keys: [number, number][] = []
    for (let tr = t.tr0; tr <= t.tr1 && keys.length < maxTiles; tr++)
      for (let tc = t.tc0; tc <= t.tc1 && keys.length < maxTiles; tc++) keys.push([tr, tc])
    const complete = keys.length === (t.tr1 - t.tr0 + 1) * (t.tc1 - t.tc0 + 1)
    const names = keys.map(([tr, tc]) => tileKey(sheetId, tr, tc))
    for (const k of names) this.pins.set(k, (this.pins.get(k) ?? 0) + 1)
    let released = false
    const release = () => {
      if (released) return
      released = true
      for (const k of names) {
        const n = (this.pins.get(k) ?? 1) - 1
        if (n <= 0) this.pins.delete(k)
        else this.pins.set(k, n)
      }
      this.evict()
    }
    const missing = keys.filter(([tr, tc]) => { const r = this.tiles.get(tileKey(sheetId, tr, tc)); return !r || r.stale })
    const epoch = this.epoch
    const batches: Promise<unknown>[] = []
    for (let i = 0; i < missing.length; i += 32) {
      batches.push(this.send({ type: 'tiles', epoch, sheetId, keys: missing.slice(i, i + 32) }).then((r) => {
        if (r.epoch !== this.epoch) return
        for (const tile of r.value as Tile[]) this.install(tile)
      }))
    }
    return Promise.all(batches).then(() => {
      this.scheduleChanged()
      return Object.assign(release, { complete })
    }, (e) => { release(); throw e })
  }

  private linesRequested = new Set<string>()
  /** Fetch a sheet's row/column line data the first time it is shown (big documents). */
  private ensureLines(sheetId: string): void {
    const sheet = this.view.getSheet(sheetId) as ViewSheet | undefined
    if (!sheet?.linesPending || this.linesRequested.has(sheetId)) return
    this.linesRequested.add(sheetId)
    const epoch = this.epoch
    void this.send({ type: 'query', epoch, name: 'sheetLines', arg: sheetId, ...this.hooks.context() }).then((r) => {
      this.linesRequested.delete(sheetId)
      if (r.epoch !== this.epoch) return
      this.view.applyMeta(r.value as MetaDelta)
      this.view.publish({ origin: 'system', cells: new Map(), layout: new Set([sheetId]), sheetProps: new Set(), sheetList: false, names: false, structural: [] })
    }, () => this.linesRequested.delete(sheetId))
  }

  /** Stop a host open in progress (Esc). */
  cancelLoad(): void {
    void this.send({ type: 'cancelLoad' }).catch(() => {})
  }

  /** AutoRecover journaling on the host (records come back with each commit). */
  journal(action: 'enable' | 'disable' | 'reset'): void {
    void this.send({ type: 'journal', action }).catch(() => {})
  }

  /** Precomputed sparkline data for a cell (from its tile). */
  sparkAt(sheetId: string, row: number, col: number): { v: (number | null)[]; gr: { min: number; max: number } | null } | null {
    const tr = Math.floor(row / TILE_ROWS), tc = Math.floor(col / TILE_COLS)
    return this.tiles.get(tileKey(sheetId, tr, tc))?.spark?.get((row - tr * TILE_ROWS) * TILE_COLS + (col - tc * TILE_COLS)) ?? null
  }

  /** Precomputed conditional-format result for a cell (from its tile). */
  cfAt(sheetId: string, row: number, col: number): CfResult | null {
    const tr = Math.floor(row / TILE_ROWS), tc = Math.floor(col / TILE_COLS)
    const rec = this.tiles.get(tileKey(sheetId, tr, tc))
    return rec?.cf?.get((row - tr * TILE_ROWS) * TILE_COLS + (col - tc * TILE_COLS)) ?? null
  }

  // ----- pushes -------------------------------------------------------------

  private onPush(p: HostPush): void {
    if (p.push === 'status') {
      if (p.epoch >= this.epoch) this.hooks.status(p.text)
      return
    }
    if (p.push === 'progress') {
      this.hooks.progress?.(p.loaded, p.total, p.name)
      return
    }
    if (p.push === 'reset') return this.reset(p)
    if (p.epoch !== this.epoch) return
    if (p.push === 'wants') return this.view.online.want(p.keys)
    if (p.push === 'tiles') {
      for (const t of p.tiles) this.install(t)
      this.scheduleChanged()
      return
    }
    this.commit(p)
  }

  private reset(p: Extract<HostPush, { push: 'reset' }>): void {
    if (p.epoch < this.epoch) return
    const first = p.epoch === 1 && this.view.epoch === 1 && !this.view.sheets.some((s) => s.cells.size)
    this.epoch = p.epoch
    this.revision = p.revision
    this.tiles.clear()
    this.requested.clear()
    this.echoes.clear()
    this.pendingEcho = []
    this.evicted = []
    this.pins.clear()
    this.queue = []
    this.waiting.clear()
    this.sheetMinRev.clear()
    // The placeholder's save point (token 0) IS the host's fresh document: keep it clean.
    if (first && !this.tokens.has(p.meta.history.token)) this.tokens.set(p.meta.history.token, this.view.tokenFor(0))
    // History tokens are per document: the replaced document's numbers mean nothing any more.
    if (!first) this.tokens.clear()
    const view = first ? this.view : new ViewWorkbook(p.epoch, this, this.tokens)
    if (!first) { view.ownViews = this.view.ownViews; this.view.link = null }
    view.applyMeta(p.meta, p.order)
    this.view = view
    for (const t of p.tiles ?? []) this.install(t)
    const sheetId = this.vp?.sheetId
    this.vp = null
    if (first) {
      this.markReady()
      // The placeholder is already the doc store's workbook: just refresh it.
      this.publishAll(view)
    } else {
      const filePath = this.filePathForNextReset
      this.filePathForNextReset = undefined
      this.hooks.reset(view, { replaced: !!p.replaced, filePath })
      this.markReady()
    }
    void sheetId
  }

  private publishAll(view: ViewWorkbook): void {
    const cs: ChangeSet = {
      origin: 'system', cells: new Map(), layout: new Set(view.sheets.map((s) => s.id)), sheetProps: new Set(view.sheets.map((s) => s.id)),
      sheetList: true, names: true, structural: []
    }
    view.publish(cs)
  }

  private commit(p: Extract<HostPush, { push: 'commit' }>): void {
    if (p.cmdId !== undefined) this.echoes.delete(p.cmdId)
    this.revision = p.revision
    const view = this.view
    view.applyMeta(p.meta as MetaDelta)
    // Structural edits move every cell: drop off-screen tiles of those sheets (visible ones come
    // with this commit, so the visible area swaps in one frame).
    if (p.structural.length) {
      const structural = new Set(p.structural)
      for (const id of structural) this.sheetMinRev.set(id, p.revision)
      for (const [key, rec] of [...this.tiles]) {
        if (!structural.has(rec.sheetId)) continue
        if (!view.getSheet(rec.sheetId)) { this.tiles.delete(key); continue }
        if (this.visible(rec) || this.pins.has(key)) rec.stale = true
        else this.drop(key, rec)
      }
    }
    for (const key of p.stale) {
      const rec = this.tiles.get(key)
      if (rec) { rec.stale = true; rec.minRev = p.revision }
    }
    for (const t of p.tiles) this.install(t)
    // Tiles of removed sheets.
    if (p.meta.order) for (const [key, rec] of [...this.tiles]) if (!view.getSheet(rec.sheetId)) this.tiles.delete(key)
    this.pump()
    const ch = p.change
    if (ch || p.origin !== 'system') {
      const cs: ChangeSet = {
        origin: p.origin, label: p.label,
        cells: new Map((ch?.cells ?? []).map(([id, keys]) => [id, new Set(keys)])),
        layout: new Set(ch?.layout ?? []), sheetProps: new Set(ch?.sheetProps ?? []),
        sheetList: ch?.sheetList ?? false, names: ch?.names ?? false, links: ch?.links, structural: ch?.structural ?? [], rolledBack: p.rolledBack, ...(p.trial ? { trial: true } : {})
      }
      if (p.journal !== undefined) setJournalText(cs, p.journal, p.journalGen)
      view.publish(cs)
    } else this.scheduleChanged()
  }

  private scheduleChanged(): void {
    if (this.changedScheduled) return
    this.changedScheduled = true
    const run = () => {
      this.changedScheduled = false
      this.hooks.changed(null)
    }
    frame(run)
  }

  /** Test helper: tiles currently installed. */
  get tileCount(): number {
    return this.tiles.size
  }

  /** Keys installed for a tile (tests). */
  tileCells(sheetId: string, tr: number, tc: number): number[] | undefined {
    return this.tiles.get(tileKey(sheetId, tr, tc))?.keys
  }
}

export { tileKeys }

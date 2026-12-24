/**
 * AutoRecover (renderer side). While the workbook has unsaved changes it keeps a recovery copy in
 * the app's data folder (never at the workbook's own path). A clean save (or opening a clean
 * file) clears it.
 *
 * With the io-host bridge (normal app):
 * - Every committed transaction's cell changes go to an append-only JOURNAL (src/core/io/journal),
 *   flushed about once a second and fsynced by main. A workbook that was clean when it became
 *   dirty journals onto its own saved file (main records the file's SHA-256 and replays only onto
 *   exactly that file); otherwise onto a recovery snapshot.
 * - Snapshots are the incremental background save (io-host, cached blocks): taken when a change
 *   cannot be journaled (structural edits, sheet/props changes), when the journal grows large
 *   (compaction), and every N minutes (File › Options › Save). No UI stall: the snapshot is the
 *   same O(dirty blocks) capture as Ctrl+S.
 * Without it (older bridge / tests): the whole workbook is exported every N minutes when idle.
 *
 * - Saves, journal batches and clears run one at a time, in order, so a clear can never be
 *   overtaken by a save that started earlier, and a save that finishes after the document became
 *   clean removes its copy.
 * - A recovered workbook takes over its recovery entry (main: recovery:adopt), so the copy it came
 *   from survives until the workbook is saved normally or closed with Don't Save.
 */
import type { Workbook } from '@core/model/workbook'
import { cachedValuesTrusted, exportXlsx, importXlsx } from '@core/io/xlsx'
import { setLoadHint } from '@core/engine'
import { applyJournal, decodeJournal, encodeRecords, journalRecords, JournalStyles, JOURNAL_BUFFER_CHARS } from '@core/io/journal'
import { beginHostSave } from '@core/io/save/prepare'
import { mirrorFor, withSaveLock } from '../files/backgroundSave'
import { onDocChange, useDoc } from '../state/doc'
import { templateName } from '../files/fidelity'
import { isForeign } from '../files/foreign'
import { stripExtension, WORKBOOK } from '../../../shared/fileTypes'
import { useUi } from '../state/ui'
import { useSettings } from '../state/settings'
import { hostClient, hostFor, isStaleReplica, journalGenOf, journalTextOf } from '../host/current'
import { openInHost } from '../host/session'
import { saveViaHostPort, type PortBridge } from '../host/ioRoute'
import { ViewSheet } from '../host/viewWorkbook'
import { isDocumentLoading } from '../files/loadingState'
import { lockArg, setLock, unlock } from '../files/lock'
import { showAsSaved } from '../windows/fileWindows'

type Meta = { path: string | null; title: string }
export interface RecoveryBridge {
  /** `lock` (here and below) for encrypted documents: files/lock.ts. */
  save(bytes: Uint8Array, meta: Meta, lock?: string): Promise<{ savedAt: number }>
  clear(): Promise<void>
  read(id: string): Promise<{ info: Meta; bytes: Uint8Array; journal?: string }>
  adopt(id: string): Promise<void>
  /** Incremental snapshot through the io-host. */
  saveHost?(request: unknown, meta: Meta, lock?: string): Promise<{ savedAt?: number; error?: { code: string; message: string } | null }>
  /**
   * Token for an AutoRecover snapshot over the io-host port (destination: this window's entry);
   * main's store finalises the snapshot and drops the journal when the io-host reports it done.
   */
  approveSnapshot?(meta: Meta, lock?: string): Promise<{ token: string } | null>
  /**
   * The io-host reported the port snapshot saved: main finalises it and deletes the old journal.
   * Journal batches must wait for this (changes after the capture stay buffered until then).
   */
  snapshotDone?(token: string): Promise<{ savedAt: number } | { error: { code: string; message: string } }>
  /** Journal batch; `fileBase` starts a journal on the saved file at that path. */
  journal?(text: string, meta: Meta, fileBase?: string, lock?: string): Promise<{ savedAt: number }>
}
let bridgeOverride: RecoveryBridge | null = null
/** Tests only. */
export function setRecoveryBridgeForTest(b: RecoveryBridge | null): void { bridgeOverride = b; resetForTest() }
const bridge = (): RecoveryBridge | undefined => bridgeOverride ?? (globalThis as unknown as { api?: { recovery?: RecoveryBridge } }).api?.recovery

/** Recovered workbooks: their original title and location (Save As suggestion only). */
const recovered = new WeakMap<Workbook, { title: string; path: string | null }>()
export function recoveredName(wb: Workbook): string | null {
  const r = recovered.get(wb)
  return r ? `${stripExtension(r.title)} (Recovered)` : null
}
/** Name shown for a document without a file, when it has a better one than Book1. */
export const untitledName = (wb: Workbook): string | null => recoveredName(wb) ?? templateName(wb)
export function recoverySuggestedPath(wb: Workbook): string | undefined {
  return recovered.get(wb)?.path ?? undefined
}

const baseName = (p: string | null) => (p ? p.split(/[\\/]/).at(-1) ?? p : null)
const STATUS = 'Saving AutoRecover information…'
/** Journal bytes after which a snapshot compacts it. */
export const JOURNAL_COMPACT_BYTES = 8 * 1024 * 1024

let lastSaved: { wb: Workbook; version: number } | null = null
let hasCopy = false
let chain: Promise<unknown> = Promise.resolve()
let lastDurationMs = 0
let backoffUntil = 0
let lastSavedAt = 0
let lastInputAt = 0

/** Journal state for the current document. */
interface JournalState {
  wb: Workbook
  styles: JournalStyles
  /** Definitions acknowledged by main; speculative buffered definitions are not durable. */
  acknowledgedStyles: Set<number>
  buffer: string
  /** The entry has a base this journal continues (file or snapshot). */
  based: boolean
  /** Base for the next flush when none yet: the saved file (workbook was clean when it became dirty). */
  fileBase: string | null
  needSnapshot: boolean
  snapshotting: boolean
  bytes: number
  /**
   * DocumentHost: journal text that arrived while a snapshot was being captured, with its host
   * journal generation. When the snapshot reports its generation, older text (already in the
   * snapshot) is dropped and the rest joins the buffer.
   */
  held: { gen: number; text: string | null }[] | null
  /** DocumentHost: text from an older generation than the last snapshot is already in it. */
  minGen: number
}
let journal: JournalState | null = null

function resetForTest(): void {
  lastSaved = null; hasCopy = false; chain = Promise.resolve(); lastDurationMs = 0; backoffUntil = 0; lastSavedAt = 0; lastInputAt = 0; journal = null
}

/** Run recovery work strictly in order (save, clear, save, …). */
function serial<T>(work: () => Promise<T>): Promise<T> {
  const next = chain.catch(() => {}).then(work)
  chain = next
  return next
}

/** How long to wait after an export that took `ms` before the next one (slow exports back off). */
export function backoffAfter(ms: number, intervalMs: number): number {
  return ms > 250 ? Math.max(intervalMs, ms * 30) : intervalMs
}

export interface AutoSaveState {
  enabled: boolean
  dirty: boolean
  changedSinceCopy: boolean
  editing: boolean
  now: number
  lastSavedAt: number
  intervalMs: number
  lastInputAt: number
  backoffUntil: number
}
/** Whether to take a recovery copy now (pure; exported for tests). */
export function autoSaveDecision(s: AutoSaveState): 'save' | 'wait' {
  if (!s.enabled || !s.dirty || !s.changedSinceCopy) return 'wait'
  // Never snapshot mid-edit, and only once the user has paused (the export blocks input).
  if (s.editing || s.now - s.lastInputAt < 2000) return 'wait'
  if (s.now - s.lastSavedAt < s.intervalMs || s.now < s.backoffUntil) return 'wait'
  return 'save'
}

function setStatus(on: boolean): void {
  const ui = useUi.getState()
  if (on) ui.set({ status: STATUS })
  else if (ui.status === STATUS) ui.set({ status: null })
}

const metaFor = (wb: Workbook): Meta => {
  const r = recovered.get(wb)
  const cur = useDoc.getState()
  return { path: cur.filePath ?? r?.path ?? null, title: baseName(cur.filePath) ?? r?.title ?? templateName(wb) ?? 'Book1' }
}

/** Incremental snapshot through the io-host; restarts the journal from it. */
async function hostSnapshot(api: RecoveryBridge, wb: Workbook, version: number): Promise<boolean> {
  // A replaced document's replica: nothing of it to keep (and never the partial replica itself).
  if (isStaleReplica(wb)) return false
  const docHost = hostFor(wb)
  const files = (globalThis as { api?: { files?: PortBridge } }).api?.files
  if (docHost && api.approveSnapshot && api.snapshotDone && files?.ioPort) {
    // The snapshot goes from the worker straight to the io-host (no 20 MB clone on this thread).
    const viaPort = await withSaveLock(wb, async () => {
      const j = journal?.wb === wb ? journal : null
      if (j) { j.buffer = ''; j.needSnapshot = false; j.snapshotting = true; j.bytes = 0; j.based = false; j.fileBase = null; j.held = [] }
      try {
        // null approval: no io-host for this window -> the saveHost path below.
        const r = await saveViaHostPort(docHost, files, () => api.approveSnapshot!(metaFor(wb), ...lockArg(wb)), { journalReset: true, nullApprovalFallsBack: true })
        if (r.kind !== 'saved') {
          if (j) { releaseHeld(j, null); j.snapshotting = false; j.needSnapshot = true }
          return r.kind === 'cancelled' ? false : null
        }
        if (j) releaseHeld(j, r.journalGen)
        // Main finalises the snapshot and deletes the old journal; batches stay buffered until then.
        const done = await api.snapshotDone!(r.destToken)
        if ('error' in done) {
          if (j) { j.snapshotting = false; j.needSnapshot = true; j.buffer = '' }
          throw new Error(done.error.message || 'AutoRecover could not save a copy')
        }
        if (j) { j.based = true; j.snapshotting = false }
        hasCopy = true
        lastSaved = { wb, version }
        lastSavedAt = done.savedAt || Date.now()
        // Diagnostics (bench/dochost): which route the last recovery snapshot took.
        ;(globalThis as { __cellarLastArRoute?: string }).__cellarLastArRoute = 'worker-port'
        return true
      } catch (error) {
        if (j) { j.held = null; j.snapshotting = false; j.needSnapshot = true }
        throw error
      }
    })
    if (viaPort !== null) return viaPort
  }
  if (docHost) return withSaveLock(wb, async () => {
    for (let attempt = 0; attempt < 2; attempt++) {
      const j = journal?.wb === wb ? journal : null
      if (j) { j.buffer = ''; j.needSnapshot = false; j.snapshotting = true; j.bytes = 0; j.based = false; j.fileBase = null; j.held = [] }
      let snap: Awaited<ReturnType<typeof docHost.saveSnapshot>> | null = null
      try {
        snap = await docHost.saveSnapshot({ journalReset: true })
        if (j) releaseHeld(j, snap.journalGen)
        ;(globalThis as { __cellarLastArRoute?: string }).__cellarLastArRoute = 'ipc'
        const res = await api.saveHost!(snap.request, metaFor(wb), ...lockArg(wb))
        if (res.savedAt !== undefined) {
          await docHost.saveDone(snap.jobId, true, { epoch: snap.epoch })
          if (j) { j.based = true; j.snapshotting = false }
          hasCopy = true
          lastSaved = { wb, version }
          lastSavedAt = Date.now()
          return true
        }
        await docHost.saveDone(snap.jobId, false, { epoch: snap.epoch, invalidate: true })
        if (j) { j.snapshotting = false; j.needSnapshot = true }
        if (attempt) throw new Error(res.error?.message ?? 'AutoRecover could not save a copy')
      } catch (error) {
        if (snap) await docHost.saveDone(snap.jobId, false, { epoch: snap.epoch }).catch(() => {})
        if (j) { j.held = null; j.snapshotting = false; j.needSnapshot = true }
        throw error
      }
    }
    return false
  })
  return withSaveLock(wb, async () => {
    for (let attempt = 0; attempt < 2; attempt++) {
      const mirror = mirrorFor(wb)
      performance.mark('cellar-ar-snapshot-start')
      const job = beginHostSave(wb, mirror)
      performance.mark('cellar-ar-snapshot-sync')
      // Changes from here on belong to the journal that starts at this snapshot.
      const j = journal?.wb === wb ? journal : null
      if (j) { j.buffer = ''; j.styles = new JournalStyles(); j.acknowledgedStyles = new Set([0]); j.needSnapshot = false; j.snapshotting = true; j.bytes = 0; j.based = false; j.fileBase = null }
      try {
        const res = await api.saveHost!(await job.request(), metaFor(wb), ...lockArg(wb))
        if (res.savedAt !== undefined) {
          job.commit()
          performance.mark('cellar-ar-snapshot-done')
          if (j) { j.based = true; j.snapshotting = false }
          hasCopy = true
          lastSaved = { wb, version }
          lastSavedAt = Date.now()
          return true
        }
        job.abandon()
        mirror.invalidate()
        if (attempt) throw new Error(res.error?.message ?? 'AutoRecover could not save a copy')
      } catch (error) {
        job.abandon()
        if (j) { j.snapshotting = false; j.needSnapshot = true }
        throw error
      }
    }
    return false
  })
}

/**
 * Save a recovery copy if there are changes since the last copy. Resolves true when a copy was
 * written, false when there was nothing to do; rejects when the copy could not be written.
 */
export function saveRecoveryNow(force = false): Promise<boolean> {
  return serial(async () => {
    const api = bridge()
    const st = useDoc.getState()
    if (!api || !st.dirty) return false
    if (!force && lastSaved && lastSaved.wb === st.workbook && lastSaved.version === st.version) return false
    const wb = st.workbook, version = st.version
    if (api.saveHost) {
      await hostSnapshot(api, wb, version)
      const after = useDoc.getState()
      if (!after.dirty || after.workbook !== wb) { await api.clear(); hasCopy = false; lastSaved = null }
      return true
    }
    const slow = lastDurationMs > 250 || wb.sheets.reduce((n, s) => n + (s instanceof ViewSheet ? s.cellCount : s.cells.size), 0) > 50_000
    if (slow) { setStatus(true); await new Promise((r) => setTimeout(r, 30)) } // let the note paint first
    const t0 = performance.now()
    try {
      // DocumentHost: the export runs there (the replica holds only visible tiles).
      if (isStaleReplica(wb)) return false
      const docHost = hostFor(wb)
      const bytes = docHost ? await docHost.query<Uint8Array>('exportXlsx', undefined, undefined, docHost.epoch) : await exportXlsx(wb)
      lastDurationMs = performance.now() - t0
      // Saved (or replaced) while exporting: don't create a copy for a clean document.
      if (!useDoc.getState().dirty || useDoc.getState().workbook !== wb) return false
      await api.save(bytes, metaFor(wb), ...lockArg(wb))
      hasCopy = true
      lastSaved = { wb, version }
      lastSavedAt = Date.now()
      // Became clean (saved) while the copy was being written: remove it again.
      const after = useDoc.getState()
      if (!after.dirty || after.workbook !== wb) { await api.clear(); hasCopy = false; lastSaved = null }
      return true
    } finally {
      if (slow) setStatus(false)
    }
  })
}

const journalFor = (wb: Workbook): JournalState => {
  if (!journal || journal.wb !== wb) journal = { wb, styles: new JournalStyles(), acknowledgedStyles: new Set([0]), buffer: '', based: false, fileBase: null, needSnapshot: false, snapshotting: false, bytes: 0, held: null, minGen: 0 }
  return journal
}

/** The host snapshot started at generation `gen` (null: it failed): keep only what came after it. */
function releaseHeld(j: JournalState, gen: number | null): void {
  const held = j.held ?? []
  j.held = null
  if (gen === null) return
  j.minGen = gen
  for (const h of held) {
    if (h.gen < gen) continue
    if (h.text === null) { j.needSnapshot = true; j.buffer = ''; return }
    j.buffer += h.text
  }
  if (j.buffer.length > JOURNAL_BUFFER_CHARS) { j.needSnapshot = true; j.buffer = '' }
}

/** Journal one committed change set of the current document (doc change hook). */
export function recordChange(cs: Parameters<Parameters<typeof onDocChange>[0]>[0], wb: Workbook): void {
  const api = bridge()
  // A document still opening is the file on disk (its own loads are not edits, and it is read-only).
  if (!api?.journal || !useSettings.getState().autoRecover || isDocumentLoading()) return
  const j = journalFor(wb)
  if (!useDoc.getState().dirty || j.needSnapshot) return
  let text: string
  if (hostFor(wb)) {
    // DocumentHost: journal.ts ran in the worker on the authoritative change set.
    const hosted = journalTextOf(cs)
    if (hosted === undefined) return
    const gen = journalGenOf(cs)
    // A snapshot is being captured: whether this change is in it is known when it reports back.
    if (j.held) { j.held.push({ gen, text: hosted }); return }
    if (gen < j.minGen) return
    if (hosted === null) { j.needSnapshot = true; j.buffer = ''; return }
    text = hosted
  } else {
    const records = journalRecords(wb, cs, j.styles)
    if (records === null) { j.needSnapshot = true; j.buffer = ''; return }
    text = encodeRecords(records)
  }
  // Unsent text stays bounded (a batch main would reject, or a long IPC copy): snapshot instead.
  if (j.buffer.length + text.length > JOURNAL_BUFFER_CHARS) { j.needSnapshot = true; j.buffer = ''; return }
  j.buffer += text
}

/** Clean -> dirty with a saved workbook on disk: the journal can replay onto that file. */
export function noteDirtyTransition(wb: Workbook, filePath: string | null): void {
  const j = journalFor(wb)
  j.fileBase = !j.based && !recovered.has(wb) && filePath && WORKBOOK.test(filePath) && !isForeign(wb) ? filePath : null
}

/** `wb` is about to be shown with contents that are in no file: its recovery copy cannot start from the file at its path. */
export function needsFreshCopy(wb: Workbook): void {
  if (!bridge()?.journal) return
  journalFor(wb).needSnapshot = true
  // Clearing the copy of the document before it may still wait, and forgets this.
  void serial(async () => { if (useDoc.getState().workbook === wb) journalFor(wb).needSnapshot = true })
}

/** Whether the current document's journal needs a snapshot to continue (tests / status). */
export const journalNeedsSnapshot = (): boolean => !!journal?.needSnapshot

/** Send buffered journal records (≈ once a second). */
export function flushJournal(): Promise<void> {
  return serial(async () => {
    const api = bridge(), j = journal
    if (!api?.journal || !j || j.snapshotting || j.needSnapshot || !j.buffer || isDocumentLoading()) return
    const st = useDoc.getState()
    if (st.workbook !== j.wb || !st.dirty) return
    if (!j.based && !j.fileBase) { j.needSnapshot = true; return }
    const text = j.buffer
    const sentStyles = new Set(j.styles.written)
    j.buffer = ''
    performance.mark('cellar-ar-journal-start')
    try {
      await api.journal(text, metaFor(j.wb), j.based ? undefined : j.fileBase!, ...lockArg(j.wb))
    } catch (error) {
      // An append can have written only a prefix (including half a JSON line). Never append
      // after that prefix or assume its style definitions arrived. A fresh snapshot includes
      // both the failed edits and edits buffered while IPC was in flight.
      j.needSnapshot = true
      j.buffer = ''
      j.styles.written.clear()
      for (const id of j.acknowledgedStyles) j.styles.written.add(id)
      hasCopy = true // main may have created a partial entry; a later clean save must clear it
      throw error
    }
    j.acknowledgedStyles = sentStyles
    performance.mark('cellar-ar-journal-done')
    j.based = true
    j.fileBase = null
    j.bytes += text.length
    hasCopy = true
    if (j.bytes > JOURNAL_COMPACT_BYTES) j.needSnapshot = true
  })
}

/** The document is clean: drop its recovery copy (after any save already queued). */
export function clearRecoveryCopy(): Promise<void> {
  return serial(async () => {
    lastSaved = null
    if (journal) { journal.buffer = ''; journal.based = false; journal.needSnapshot = false; journal.styles = new JournalStyles(); journal.acknowledgedStyles = new Set([0]); journal.bytes = 0 }
    // DocumentHost: its journal styles restart with the next base too.
    hostClient()?.journal('reset')
    if (!hasCopy) return
    hasCopy = false
    await bridge()?.clear().catch(() => {})
  })
}

/** The document's password was set, changed or taken away: replace what was written before. */
export async function renewRecoveryCopy(wb: Workbook): Promise<void> {
  await clearRecoveryCopy()
  if (!bridge() || !useSettings.getState().autoRecover || useDoc.getState().workbook !== wb) return
  journalFor(wb).needSnapshot = true
  await saveRecoveryNow(true)
}

/** Test hook: wait for queued recovery work. */
export function recoveryIdle(): Promise<unknown> { return chain.catch(() => {}) }

let started = false
/** Start AutoRecover (once per window). */
export function startAutoRecover(): void {
  if (started || typeof window === 'undefined' || !bridge()) return
  started = true
  // DocumentHost: journal records are produced in the worker (only while AutoRecover is on).
  const docHost = hostClient()
  if (docHost && bridge()?.journal) {
    docHost.journal(useSettings.getState().autoRecover ? 'enable' : 'disable')
    useSettings.subscribe((s, prev) => { if (s.autoRecover !== prev.autoRecover) docHost.journal(s.autoRecover ? 'enable' : 'disable') })
  }
  const input = () => { lastInputAt = Date.now() }
  window.addEventListener('keydown', input, true)
  window.addEventListener('pointerdown', input, true)
  window.addEventListener('wheel', input, { capture: true, passive: true })
  let failedAt = 0
  const fail = (error: unknown) => {
    failedAt = Date.now()
    console.warn('AutoRecover could not save a copy', error)
    // Not silent: the user should know their unsaved work has no fresh recovery copy.
    useUi.getState().set({ status: "AutoRecover couldn't save a recovery copy — save your work" })
  }
  // Journal every committed change of the current document.
  onDocChange(recordChange)
  setInterval(() => { void flushJournal().catch(fail) }, 1000)
  const tick = () => {
    const s = useSettings.getState(), st = useDoc.getState()
    if (!s.autoRecover) { if (hasCopy) void clearRecoveryCopy(); return }
    if (isDocumentLoading()) return
    const intervalMs = s.autoRecoverMinutes * 60_000
    const api = bridge()
    // Journaled documents: snapshot when the journal cannot continue (2 s after the last input).
    const j = journal
    if (api?.saveHost && j && j.wb === st.workbook && j.needSnapshot && st.dirty && !j.snapshotting && Date.now() - lastInputAt > 2000 && Date.now() - failedAt > 30_000) {
      void saveRecoveryNow(true).catch(fail)
      return
    }
    const decision = autoSaveDecision({
      enabled: s.autoRecover, dirty: st.dirty, editing: !!useUi.getState().editing, now: Date.now(),
      changedSinceCopy: !lastSaved || lastSaved.wb !== st.workbook || lastSaved.version !== st.version,
      lastSavedAt: Math.max(lastSavedAt, failedAt), intervalMs, lastInputAt, backoffUntil
    })
    if (decision !== 'save') return
    void saveRecoveryNow().then(
      (saved) => { if (saved) backoffUntil = Date.now() + backoffAfter(lastDurationMs, intervalMs) - intervalMs },
      fail
    )
  }
  useDoc.subscribe((s, prev) => {
    if (s.dirty && !prev.dirty && !hasCopy && !isDocumentLoading()) {
      lastSavedAt = Date.now()
      noteDirtyTransition(s.workbook, s.filePath)
    }
    // Saved cleanly, or a different clean workbook was opened: the copy is no longer needed.
    if (!s.dirty && (prev.dirty || s.workbook !== prev.workbook)) void clearRecoveryCopy()
  })
  if (useDoc.getState().dirty) lastSavedAt = Date.now()
  setInterval(tick, 2000)
}

/**
 * Load a recovered copy into this window: unsaved, no file path, owning the recovery entry. False
 * when it is encrypted and the user did not give the password (it stays recoverable).
 */
export async function loadRecovered(id: string): Promise<boolean> {
  const api = bridge()
  if (!api) return false
  const { info, ...raw } = await api.read(id), open = await unlock(raw.bytes, info.title || 'Book1', raw.journal)
  if (!open) return false
  const { bytes, journal: text, lock } = open
  if (hostClient()) {
    // DocumentHost: import and replay the journal there; adopt the entry only once it opened.
    let done = false
    await serial(async () => {
      const opened = await openInHost('xlsx', bytes, { name: info.title || 'Book1', filePath: '', journal: text || undefined })
      if (!opened) return
      await api.adopt(id)
      hasCopy = true
      done = true
      const view = useDoc.getState().workbook
      setLock(view, lock)
      recovered.set(view, { title: info.title || 'Book1', path: info.path })
      useDoc.getState().setWorkbook(view, null, { unsaved: true })
      showAsSaved(view)
      lastSaved = { wb: view, version: useDoc.getState().version }
      lastSavedAt = Date.now()
      if (api.journal) journalFor(view).needSnapshot = true
    })
    return done
  }
  const wb = await importXlsx(bytes)
  setLock(wb, lock)
  if (text) applyJournal(wb, decodeJournal(text))
  // Replayed edits leave dependents' caches stale: trust the file's values only without a journal.
  else if (cachedValuesTrusted(wb)) setLoadHint(wb, { trustCachedValues: true })
  // Take over the entry only once the copy has opened, so a damaged file is never lost.
  await serial(async () => {
    await api.adopt(id)
    hasCopy = true
    recovered.set(wb, { title: info.title || 'Book1', path: info.path })
    useDoc.getState().setWorkbook(wb, null, { unsaved: true })
    showAsSaved(wb)
    lastSaved = { wb, version: useDoc.getState().version }
    lastSavedAt = Date.now()
    // New journal records need a base of their own: the next tick snapshots the adopted entry.
    if (api.journal) journalFor(wb).needSnapshot = true
  })
  return true
}

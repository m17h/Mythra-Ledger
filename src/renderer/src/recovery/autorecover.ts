/**
 * AutoRecover (renderer side). While the workbook has unsaved changes, every N minutes
 * (File › Options › Save) its xlsx bytes go to the main process, which keeps them in the app's
 * data folder, never at the workbook's own path. A clean save (or opening a clean file) clears them.
 *
 * - Saves and clears run one at a time, in order, so a clear can never be overtaken by a save that
 *   started earlier, and a save that finishes after the document became clean removes its copy.
 * - Exporting a big workbook blocks the UI, so a copy is only taken when the user is idle and not
 *   editing a cell; slow exports push the next one further out; a status-bar note shows while saving.
 * - A recovered workbook takes over its recovery entry (main: recovery:adopt), so the copy it came
 *   from survives until the workbook is saved normally or closed with Don't Save.
 */
import type { Workbook } from '@core/model/workbook'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { useSettings } from '../state/settings'

export interface RecoveryBridge {
  save(bytes: Uint8Array, meta: { path: string | null; title: string }): Promise<{ savedAt: number }>
  clear(): Promise<void>
  read(id: string): Promise<{ info: { path: string | null; title: string }; bytes: Uint8Array }>
  adopt(id: string): Promise<void>
}
let bridgeOverride: RecoveryBridge | null = null
/** Tests only. */
export function setRecoveryBridgeForTest(b: RecoveryBridge | null): void { bridgeOverride = b; resetForTest() }
const bridge = (): RecoveryBridge | undefined => bridgeOverride ?? (globalThis as unknown as { api?: { recovery?: RecoveryBridge } }).api?.recovery

/** Recovered workbooks: their original title and location (Save As suggestion only). */
const recovered = new WeakMap<Workbook, { title: string; path: string | null }>()
export function recoveredName(wb: Workbook): string | null {
  const r = recovered.get(wb)
  return r ? `${r.title.replace(/\.xlsx$/i, '')} (Recovered)` : null
}
export function recoverySuggestedPath(wb: Workbook): string | undefined {
  return recovered.get(wb)?.path ?? undefined
}

const baseName = (p: string | null) => (p ? p.split(/[\\/]/).at(-1) ?? p : null)
const STATUS = 'Saving AutoRecover information…'

let lastSaved: { wb: Workbook; version: number } | null = null
let hasCopy = false
let chain: Promise<unknown> = Promise.resolve()
let lastDurationMs = 0
let backoffUntil = 0
let lastSavedAt = 0
let lastInputAt = 0

function resetForTest(): void {
  lastSaved = null; hasCopy = false; chain = Promise.resolve(); lastDurationMs = 0; backoffUntil = 0; lastSavedAt = 0; lastInputAt = 0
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
    const slow = lastDurationMs > 250 || wb.sheets.reduce((n, s) => n + s.cells.size, 0) > 50_000
    if (slow) { setStatus(true); await new Promise((r) => setTimeout(r, 30)) } // let the note paint first
    const t0 = performance.now()
    try {
      const bytes = await exportXlsx(wb)
      lastDurationMs = performance.now() - t0
      // Saved (or replaced) while exporting: don't create a copy for a clean document.
      if (!useDoc.getState().dirty || useDoc.getState().workbook !== wb) return false
      const r = recovered.get(wb)
      const cur = useDoc.getState()
      await api.save(bytes, { path: cur.filePath ?? r?.path ?? null, title: baseName(cur.filePath) ?? r?.title ?? 'Book1' })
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

/** The document is clean: drop its recovery copy (after any save already queued). */
export function clearRecoveryCopy(): Promise<void> {
  return serial(async () => {
    lastSaved = null
    if (!hasCopy) return
    hasCopy = false
    await bridge()?.clear().catch(() => {})
  })
}

/** Test hook: wait for queued recovery work. */
export function recoveryIdle(): Promise<unknown> { return chain.catch(() => {}) }

let started = false
/** Start AutoRecover (once per window). */
export function startAutoRecover(): void {
  if (started || typeof window === 'undefined' || !bridge()) return
  started = true
  const input = () => { lastInputAt = Date.now() }
  window.addEventListener('keydown', input, true)
  window.addEventListener('pointerdown', input, true)
  window.addEventListener('wheel', input, { capture: true, passive: true })
  let failedAt = 0
  const tick = () => {
    const s = useSettings.getState(), st = useDoc.getState()
    if (!s.autoRecover) { if (hasCopy) void clearRecoveryCopy(); return }
    const intervalMs = s.autoRecoverMinutes * 60_000
    const decision = autoSaveDecision({
      enabled: s.autoRecover, dirty: st.dirty, editing: !!useUi.getState().editing, now: Date.now(),
      changedSinceCopy: !lastSaved || lastSaved.wb !== st.workbook || lastSaved.version !== st.version,
      lastSavedAt: Math.max(lastSavedAt, failedAt), intervalMs, lastInputAt, backoffUntil
    })
    if (decision !== 'save') return
    void saveRecoveryNow().then(
      (saved) => { if (saved) backoffUntil = Date.now() + backoffAfter(lastDurationMs, intervalMs) - intervalMs },
      (error) => {
        failedAt = Date.now()
        console.warn('AutoRecover could not save a copy', error)
        // Not silent: the user should know their unsaved work has no fresh recovery copy.
        useUi.getState().set({ status: "AutoRecover couldn't save a recovery copy — save your work" })
      }
    )
  }
  // The first copy is due one interval after the first unsaved change.
  useDoc.subscribe((s, prev) => {
    if (s.dirty && !prev.dirty && !hasCopy) lastSavedAt = Date.now()
    // Saved cleanly, or a different clean workbook was opened: the copy is no longer needed.
    if (!s.dirty && (prev.dirty || s.workbook !== prev.workbook)) void clearRecoveryCopy()
  })
  if (useDoc.getState().dirty) lastSavedAt = Date.now()
  setInterval(tick, 5000)
}

/** Load a recovered copy into this window: unsaved, no file path, owning the recovery entry. */
export async function loadRecovered(id: string): Promise<void> {
  const api = bridge()
  if (!api) return
  const { info, bytes } = await api.read(id)
  const wb = await importXlsx(bytes)
  // Take over the entry only once the copy has opened, so a damaged file is never lost.
  await serial(async () => {
    await api.adopt(id)
    hasCopy = true
    recovered.set(wb, { title: info.title || 'Book1', path: info.path })
    useDoc.getState().setWorkbook(wb, null, { unsaved: true })
    lastSaved = { wb, version: useDoc.getState().version }
    lastSavedAt = Date.now()
  })
}

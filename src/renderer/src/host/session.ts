/**
 * The window's DocumentHost session (flag on only): starts the worker, connects the client to the
 * doc store and exposes it to the UI. See docs/PERFORMANCE_PLAN.md, "DocumentHost".
 *
 * Without Workers (vitest with CELLAR_DOCHOST=1) the host runs in-process with a synchronous
 * transport and a full-mirror replica, so the renderer suite exercises every host route.
 */
import type { StoreApi, UseBoundStore } from 'zustand'
import type { Workbook } from '@core/model/workbook'
import { newId } from '@core/model/workbook'
import { exportXlsx } from '@core/io/xlsx'
import { region, US } from '@core/locale/region'
import type { DocState } from '../state/doc'
import { useUi } from '../state/ui'
import { createWorker } from '../workers/isolation'
import { DocClient, inProcessTransport, workerTransport, type Transport } from './client'
import { hostClient, setHostClient } from './current'
import { handleHostFailure } from './failure'
import { isClipRef } from './modules'
import { HostCore } from './hostCore'
import { loadingStatus, setLoadingStatusSink, setOpenState } from '../files/loadingState'
import { carryLock } from '../files/lock'
import { carryAccess } from '../data/access'
import { setOpenCanceller } from '../files/openWorkbook'
import { connection, isAttached } from '../windows/attached'
import { isWindowView } from '../windows/viewState'
import { portTransport } from './views'
import type { OwnViews } from './viewWorkbook'

export { hostClient, hostFor } from './current'

type Store = () => UseBoundStore<StoreApi<DocState>>
let storeRef: Store | null = null
/** setWorkbook options for the next document reset (adopted / recovered documents). */
let pendingReset: { from: Workbook; filePath: string | null; opts?: { unsaved?: boolean } } | null = null

/** Start the host and return the first (placeholder) replica for the doc store. */
export function startHost(getStore: Store): Workbook {
  const running = hostClient()
  if (running) return running.view
  storeRef = getStore

  const attached = isAttached(), own: OwnViews | undefined = attached ? new Map() : undefined
  const inProcess = !attached && typeof Worker === 'undefined'
  let transport: Transport
  if (attached) transport = portTransport(connection.port.then((port) => {
    // The sheets are shown as in the window this one was opened from, from the first time on.
    if (isWindowView(connection.state)) for (const [id, v] of Object.entries(connection.state.sheets)) own!.set(id, v)
    return port
  }))
  else if (inProcess) transport = inProcessTransport((post) => new HostCore({ post: (m) => post(m) }, { fullSync: true }))
  else transport = workerTransport(createWorker(() => new Worker(new URL('./documentHost.worker.ts', import.meta.url), { type: 'module', name: 'cellar-document-host' })))
  let lastStatus: string | null = null
  const client = new DocClient(transport, {
    reset: (view, info) => {
      // The host dropped the old document's clipboard snapshots: paste the system text instead.
      const clip = useUi.getState().clip
      if (info.replaced !== false && clip && isClipRef(clip.data)) useUi.getState().set({ clip: null })
      const doc = getStore().getState()
      const p = pendingReset
      pendingReset = null
      // A cancelled open brings the old document back as a new replica: still encrypted.
      const from = p?.from ?? (info.replaced ? null : doc.workbook)
      if (from) { carryLock(from, view); carryAccess(from, view) }
      if (p) doc.setWorkbook(view, p.filePath, p.opts)
      else doc.setWorkbook(view, info.filePath !== undefined ? info.filePath : info.replaced ? null : doc.filePath)
    },
    changed: () => getStore().setState((s) => ({ version: s.version + 1 })),
    progress: (loaded, total, name) => {
      // The document is read-only while it streams in (same rules as the in-renderer open).
      if (total < 0) {
        setOpenState({ progress: null, name: null })
        setOpenCanceller(null)
        setLoadingStatusSink(null)
        if (useUi.getState().status?.startsWith('Opening ')) useUi.getState().set({ status: null })
        return
      }
      const p = Math.min(0.99, total ? loaded / total : 0)
      setLoadingStatusSink((text) => useUi.getState().set({ status: text }))
      setOpenCanceller(() => client.cancelLoad())
      setOpenState({ progress: p, name })
      loadingStatus(`Opening ${name ?? 'workbook'}… ${Math.round(p * 100)}% · read-only until loaded · Esc to cancel`)
    },
    status: (text) => {
      const ui = useUi.getState()
      if (text) ui.set({ status: text })
      else if (ui.status === lastStatus) ui.set({ status: null })
      lastStatus = text
    },
    error: (message) => { void useUi.getState().showMessage('Mythra Ledger', message) },
    // The worker failed, or stopped answering: AutoRecover keeps the document; main offers recovery.
    fatal: (reason) => { if (!attached) void handleHostFailure(client, reason, false) },
    hung: (on) => { if (on && !attached) void handleHostFailure(client, 'not responding', true) },
    context: () => {
      const s = getStore().getState()
      return { sheetId: s.activeSheetId, selection: s.selection }
    }
  }, newId('sheet'), { fullMirror: inProcess, attach: own })
  setHostClient(client)
  if (!attached && region() !== US) client.setRegion(region())
  // Diagnostics / perf harnesses (read-only use expected).
  ;(globalThis as { __cellarDocHost?: DocClient }).__cellarDocHost = client
  return client.view
}

/**
 * Open a file in the host (first screen first, the rest streams in read-only). Resolves true when
 * opened, false when cancelled (the previous document, path and dirty state come back).
 */
export async function openInHost(kind: 'xlsx' | 'csv', bytes: Uint8Array, opts: { name: string; filePath: string; sheetName?: string; delimiter?: string; journal?: string }): Promise<boolean> {
  const client = hostClient()
  if (!client) throw new Error('No document host')
  const store = storeRef
  const before = store?.().getState()
  const prev = before ? { path: before.filePath, dirty: before.dirty } : null
  try {
    await client.load(kind, bytes, opts)
    return true
  } catch (e) {
    if (e instanceof Error && /cancel/i.test(e.message)) {
      const doc = store?.().getState()
      if (doc && prev) doc.setWorkbook(doc.workbook, prev.path, { unsaved: prev.dirty })
      return false
    }
    throw e
  }
}

/**
 * Make an ordinary Workbook (template, recovered file, test fixture) the current document: the
 * host takes it over (in-process) or loads a copy of it (worker). Resolves when it is installed.
 */
export function adoptWorkbook(wb: Workbook, filePath: string | null, opts?: { unsaved?: boolean }): Promise<unknown> {
  const client = hostClient()
  if (!client) throw new Error('No document host')
  pendingReset = { from: wb, filePath, opts }
  if (client.fullMirror) return client.adopt(wb, { filePath })
  return exportXlsx(wb).then((bytes) => client.load('xlsx', bytes, { filePath }))
}

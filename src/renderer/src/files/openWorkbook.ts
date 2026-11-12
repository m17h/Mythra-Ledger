/**
 * Progressive xlsx open (renderer).
 *
 * The fast importer scans the file in a Web Worker; the first rows of the first sheet become the
 * visible document within a frame or two, and the rest streams in while the document is READ-ONLY
 * (edits are rejected with a clear message), with progress in the status bar. Then the engine
 * builds its graph cooperatively (short slices, engine.whenReady), still read-only, with
 * "Calculating… n%" progress. Esc, cancelOpen() or opening another file cancels either phase
 * (the build is stopped): the previous document comes back. Any fast-path error falls back to the
 * classic importer, which reads the whole file before showing it.
 */
import type { Workbook } from '@core/model/workbook'
import type { CellAddress } from '@core/model/address'
import { importXlsx } from '@core/io/xlsx'
import { importXlsxFast, ImportCancelled, inlineScan, type ScanRunner } from '@core/io/fastImport'
import type { ScanMessage } from '@core/io/fast/scanPackage'
import { ZipError } from '@core/io/fast/zipReader'
import { createEngine, setLoadHint } from '@core/engine'
import type { FormulaEngine } from '@core/engine/engine'
import { cachedValuesTrusted } from '@core/io/xlsx'
import { translateFormulaText } from '@core/engine/adjust'
import { createWorker } from '@renderer/workers/isolation'
import { blockIfLoading, loadingStatus, setLoadingStatusSink, setOpenState } from './loadingState'

/** Worker runner; falls back to an inline scan where Workers are unavailable. */
export const workerScan: ScanRunner = (bytes, onMessage) => {
  if (typeof Worker === 'undefined') return inlineScan(bytes, onMessage)
  const worker = createWorker(() => new Worker(new URL('./importWorker.ts', import.meta.url), { type: 'module' }))
  let finished = false
  const stop = () => { if (!finished) { finished = true; worker.terminate() } }
  worker.onmessage = (e: MessageEvent<ScanMessage>) => {
    const m = e.data
    onMessage(m)
    if (m.type === 'done' || m.type === 'error') stop()
  }
  worker.onerror = (e) => { onMessage({ type: 'error', message: e.message || 'Import worker failed' }); stop() }
  worker.postMessage({ bytes }, [bytes.buffer as ArrayBuffer])
  return { cancel: stop }
}

/** Stand-in engine while cells stream in: the real engine is built once, at the end. */
function loadingEngine(): NonNullable<Workbook['engine']> {
  return {
    onChange() {}, rebuild() {}, recalculate() {},
    adjustFormula: (f: string) => f,
    translateFormula: (f: string, from: CellAddress, to: CellAddress) => translateFormulaText(f, from, to),
    evaluate: () => ({ type: 'error', code: '#BUSY!' as never }),
    validate: () => null
  } as unknown as NonNullable<Workbook['engine']>
}

export { getOpenState, onOpenState, isDocumentLoading, type OpenState } from './loadingState'
let cancelCurrent: (() => void) | null = null
const setState = setOpenState

/** Cancel the open in progress (no-op otherwise). */
export function cancelOpen(): void { cancelCurrent?.() }
/** Opens running elsewhere (the DocumentHost worker) register their cancel here. */
export function setOpenCanceller(fn: (() => void) | null): void { cancelCurrent = fn }

export class DocumentLoadingError extends Error {
  constructor() { super('The workbook is still opening. Editing is available once it has finished loading (press Esc to cancel opening).') }
}

/**
 * Read-only while loading: user/Claude transactions on the loading workbook are rejected; the
 * importer's own (origin 'import') loads go through.
 */
function guard(wb: Workbook): () => void {
  const original = wb.transact
  const guarded = function (this: Workbook, label: string, fn: () => unknown, origin?: string) {
    if (origin !== 'import' && origin !== 'system') { blockIfLoading(); throw new DocumentLoadingError() }
    return original.call(this, label, fn as () => never, origin as never)
  }
  ;(wb as { transact: unknown }).transact = guarded
  return () => { if ((wb as { transact: unknown }).transact === guarded) delete (wb as { transact?: unknown }).transact }
}

export interface ProgressiveOpenHooks {
  /** Show the partially loaded workbook (called once). */
  show(wb: Workbook): void
  /** Re-render after more cells arrived (cheap: bump the doc store version). */
  refresh(wb: Workbook): void
  /** The load finished: the document is complete and editable (engine attached). */
  complete(wb: Workbook): void
  /** Cancelled or failed after `show`: restore the previous document. */
  restore(): void
  status(text: string | null): void
}

/**
 * Open xlsx bytes progressively. Resolves with the final workbook, or null when cancelled.
 * Falls back to the classic importer on any fast-path failure (before or after first screen).
 */
export async function openXlsxProgressive(bytes: Uint8Array, name: string, hooks: ProgressiveOpenHooks, scan: ScanRunner = workerScan): Promise<Workbook | null> {
  const controller = new AbortController(), signal = controller.signal
  cancelCurrent = () => controller.abort()
  let shown: Workbook | null = null
  let unguard = () => {}
  let lastPaint = 0
  let engine: FormulaEngine | null = null
  setState({ progress: 0, name })
  setLoadingStatusSink(hooks.status)
  hooks.status(`Opening ${name}…`)
  try {
    const wb = await importXlsxFast(bytes, {
      scan,
      signal,
      onFirstScreen: (w) => {
        w.engine = loadingEngine()
        unguard = guard(w)
        shown = w
        hooks.show(w)
      },
      onProgress: (loaded, total) => {
        const now = performance.now()
        if (now - lastPaint < 100) return
        lastPaint = now
        const p = Math.min(0.99, total ? loaded / total : 0)
        setState({ progress: p, name })
        loadingStatus(`Opening ${name}… ${Math.round(p * 100)}% · read-only until loaded · Esc to cancel`)
        if (shown) hooks.refresh(shown)
      }
    })
    // Cells are all in. The engine builds its graph in short slices (cooperative load hint) while
    // the document stays read-only; trusted caches recalculate only volatile / uncached formulas.
    if (signal.aborted) throw new ImportCancelled()
    let lastCalc = 0, calcShown = 0
    setState({ progress: 0.99, name })
    setLoadHint(wb, {
      trustCachedValues: cachedValuesTrusted(wb),
      cooperative: true,
      onProgress: (p) => {
        if (p.phase === 'done' || signal.aborted) return
        const now = performance.now()
        if (now - lastCalc < 100) return
        lastCalc = now
        // scan, then graph (each counts from 0): one forward-moving figure across both
        const f = p.total ? Math.min(1, p.done / p.total) : 0
        calcShown = Math.max(calcShown, Math.min(0.99, p.phase === 'scan' ? f * 0.3 : 0.3 + f * 0.7))
        loadingStatus(`Calculating ${name}… ${Math.round(calcShown * 100)}% · read-only until loaded · Esc to cancel`)
      }
    })
    performance.mark('cellar-open-calc-start')
    engine = createEngine(wb)
    const building = engine
    await new Promise<void>((resolve, reject) => {
      cancelCurrent = () => { controller.abort(); building.cancelBuild(); reject(new ImportCancelled()) }
      building.whenReady.then(resolve, reject)
      loadingStatus(`Calculating ${name}… · read-only until loaded · Esc to cancel`)
    })
    if (signal.aborted) throw new ImportCancelled()
    // Diagnostics (benches): how many formula groups the build formed.
    performance.mark('cellar-open-engine-ready', { detail: { groups: building.groupCount } })
    unguard()
    hooks.complete(wb)
    return wb
  } catch (error) {
    unguard()
    engine?.cancelBuild()
    if (signal.aborted || error instanceof ImportCancelled) {
      if (shown) hooks.restore()
      return null
    }
    if (error instanceof ZipError) { if (shown) hooks.restore(); throw error }
    console.warn('Fast open failed; using the classic importer', error)
    if (shown) hooks.restore()
    hooks.status(`Opening ${name}…`)
    const wb = await importXlsx(bytes)
    if (signal.aborted) return null
    if (cachedValuesTrusted(wb)) setLoadHint(wb, { trustCachedValues: true })
    return wb
  } finally {
    cancelCurrent = null
    setState({ progress: null, name: null })
    hooks.status(null)
    setLoadingStatusSink(null)
  }
}

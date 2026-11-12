/**
 * The xlsx paths the app actually uses (live core only; the frozen v1 core has just the classic
 * ExcelJS exporter/importer, which therefore is v1's app path):
 *
 *  - Save: renderer `beginHostSave` (lean package writer when supported, else exportXlsxParts with
 *    host sheets) -> io-host `runHostSave` (bounded block XML/parallel deflate pipeline) ->
 *    `atomicWrite`. Same calls as src/renderer/src/files/backgroundSave.ts + main/io/ioHost/hostCore.ts,
 *    in one process. Block XML is rendered inline unless BENCH_IO_POOL=1, which uses the io-host's
 *    worker_threads pool from the built out/main/ioXmlWorker.js (run `npm run build` first).
 *  - Open: `importXlsxFast` (inline scan; the app scans in a worker) -> trusted-cache load hint ->
 *    `createEngine`, as in src/renderer/src/files/openWorkbook.ts.
 */
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Workbook } from '../../src/core/model/workbook'

export interface AppSave {
  bytes: Uint8Array
  /** Synchronous Ctrl+S snapshot (blocks the UI). */
  snapshotMs: number
  /** Renderer-side async work (encode dirty blocks + package skeleton; yields to the event loop). */
  rendererMs: number
  /** io-host work (assemble + deflate + atomic write). */
  hostMs: number
  lean: boolean
  renderer: 'inline' | 'pool'
}

export interface AppOpen {
  wb: Workbook
  firstScreenMs: number
  parseMs: number
  engineMs: number
}

export async function appSave(wb: Workbook): Promise<AppSave> {
  const [{ SaveMirror }, { beginHostSave }, { HostState, runHostSave }, { leanUnsupported }] = await Promise.all([
    import('../../src/core/io/save/mirror'),
    import('../../src/core/io/save/prepare'),
    import('../../src/main/io/ioHost/hostCore'),
    import('../../src/core/io/save/leanPackage')
  ])
  const workerScript = resolve(import.meta.dirname, '../../out/main/ioXmlWorker.js')
  const usePool = process.env.BENCH_IO_POOL === '1' && existsSync(workerScript)
  const pool = usePool ? new (await import('../../src/main/io/ioHost/xmlPool')).XmlPool(workerScript) : null
  const dir = mkdtempSync(join(tmpdir(), 'cellar-bench-save-'))
  const mirror = new SaveMirror(wb)
  try {
    const state = new HostState(pool?.render)
    let t = performance.now()
    const job = beginHostSave(wb, mirror)
    const snapshotMs = performance.now() - t
    t = performance.now()
    const req = await job.request()
    const rendererMs = performance.now() - t
    t = performance.now()
    const path = join(dir, 'Book.xlsx')
    await runHostSave({ ...req, path }, state)
    const hostMs = performance.now() - t
    job.commit()
    // Read after the save timer; the application itself does not retain the output bytes.
    return { bytes: readFileSync(path), snapshotMs, rendererMs, hostMs, lean: leanUnsupported(wb) === null, renderer: pool ? 'pool' : 'inline' }
  } finally {
    mirror.dispose()
    await pool?.close()
    rmSync(dir, { recursive: true, force: true })
  }
}

export async function appOpen(bytes: Uint8Array): Promise<AppOpen> {
  const [{ importXlsxFast }, { cachedValuesTrusted }, { createEngine, setLoadHint }] = await Promise.all([
    import('../../src/core/io/fastImport'),
    import('../../src/core/io/xlsx'),
    import('../../src/core/engine')
  ])
  const t0 = performance.now()
  let firstScreenMs = 0
  const wb = await importXlsxFast(bytes, { onFirstScreen: () => (firstScreenMs = performance.now() - t0) })
  const parseMs = performance.now() - t0
  const t1 = performance.now()
  if (cachedValuesTrusted(wb)) setLoadHint(wb, { trustCachedValues: true })
  createEngine(wb)
  return { wb, firstScreenMs, parseMs, engineMs: performance.now() - t1 }
}

export interface SaveSession {
  /** One Ctrl+S through the same mirror and io-host state (incremental after the first). */
  save(): Promise<AppSave & { blocks: number; reused: number }>
  /** Heap used by the io-host XML workers (MB), when the pool is in use. */
  workerHeapMB(): Promise<number | undefined>
  close(): Promise<void>
}

/**
 * A persistent save session: one SaveMirror and one io-host HostState (block caches) across saves,
 * as in a running app. The first save is full; later ones re-encode only blocks changed since.
 */
export async function appSaveSession(wb: Workbook): Promise<SaveSession> {
  const [{ SaveMirror }, { beginHostSave }, { HostState, runHostSave }, { leanUnsupported }] = await Promise.all([
    import('../../src/core/io/save/mirror'),
    import('../../src/core/io/save/prepare'),
    import('../../src/main/io/ioHost/hostCore'),
    import('../../src/core/io/save/leanPackage')
  ])
  const workerScript = resolve(import.meta.dirname, '../../out/main/ioXmlWorker.js')
  const usePool = process.env.BENCH_IO_POOL === '1' && existsSync(workerScript)
  const pool = usePool ? new (await import('../../src/main/io/ioHost/xmlPool')).XmlPool(workerScript) : null
  const dir = mkdtempSync(join(tmpdir(), 'cellar-bench-session-'))
  const mirror = new SaveMirror(wb)
  const state = new HostState(pool?.render)
  const path = join(dir, 'Book.xlsx')
  return {
    async save() {
      let t = performance.now()
      const job = beginHostSave(wb, mirror)
      const snapshotMs = performance.now() - t
      t = performance.now()
      const req = await job.request()
      const rendererMs = performance.now() - t
      t = performance.now()
      const res = await runHostSave({ ...req, path }, state)
      const hostMs = performance.now() - t
      job.commit()
      return { bytes: readFileSync(path), snapshotMs, rendererMs, hostMs, lean: leanUnsupported(wb) === null, renderer: pool ? 'pool' : 'inline', blocks: res.blocks, reused: res.reusedBlocks }
    },
    async workerHeapMB() {
      const workers = (pool as unknown as { workers?: { getHeapStatistics?: () => Promise<{ used_heap_size: number }> }[] } | null)?.workers ?? []
      if (!workers.length) return undefined
      let used = 0
      for (const w of workers) used += (await w.getHeapStatistics?.())?.used_heap_size ?? 0
      return used / 2 ** 20
    },
    async close() {
      mirror.dispose()
      await pool?.close()
      rmSync(dir, { recursive: true, force: true })
    }
  }
}

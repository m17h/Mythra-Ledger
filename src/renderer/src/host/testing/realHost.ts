/**
 * Test harness: the REAL DocumentHost worker (documentHost.worker.ts, bundled with the app's
 * aliases) on a Node worker_threads thread, driven by the production workerTransport + DocClient
 * with a PARTIAL replica (viewport, tiles, eviction; not the in-process full-mirror test mode).
 * Messages are structured-cloned across threads with transfer lists, and replies, pushes and other
 * requests interleave as they do in the app. Node only (vitest).
 */
import { Worker as NodeWorker } from 'node:worker_threads'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { afterAll } from 'vitest'
import { DocClient, workerTransport, type ClientHooks } from '../client'
import type { DocContext } from '../protocol'
import type { ViewWorkbook } from '../viewWorkbook'
import type { ChangeSet } from '@core/model/workbook'
import { parseRange } from '@core/model/address'

let bundled: Promise<string> | null = null
let folder: string | null = null
afterAll(() => { if (folder) rmSync(folder, { recursive: true, force: true }) })

/** Bundle the worker entry once per test process. */
export function bundleHostWorker(): Promise<string> {
  bundled ??= (async () => {
    const { rolldown } = await import('rolldown')
    const root = process.cwd()
    folder = mkdtempSync(join(tmpdir(), 'cellar-hostw-'))
    const out = join(folder, 'documentHost.mjs')
    const bundle = await rolldown({
      input: resolve(root, 'src/renderer/src/host/documentHost.worker.ts'),
      platform: 'node',
      resolve: { alias: { '@core': resolve(root, 'src/core'), '@renderer': resolve(root, 'src/renderer/src') } },
      logLevel: 'silent'
    })
    await bundle.write({ file: out, format: 'esm', codeSplitting: false })
    await bundle.close()
    return out
  })()
  return bundled
}

/** Worker-global shim: the bundle sees postMessage / addEventListener('message') like a web worker. */
const BOOT = `
const { parentPort, workerData } = require('node:worker_threads')
const listeners = new Set()
parentPort.on('message', (data) => { const ev = { data }; for (const l of [...listeners]) l(ev) })
globalThis.self = globalThis
globalThis.postMessage = (m, t) => parentPort.postMessage(m, t)
globalThis.addEventListener = (type, l) => { if (type === 'message') listeners.add(l) }
globalThis.removeEventListener = (type, l) => { listeners.delete(l) }
import(workerData.url).catch((e) => { setTimeout(() => { throw e }) })
`

type Listener = (ev: { data?: unknown; message?: string }) => void

/** A browser-Worker-shaped adapter over a Node worker (what workerTransport expects). */
class NodeWorkerAdapter {
  private listeners = new Map<string, Set<Listener>>()
  terminated = false
  constructor(readonly worker: NodeWorker) {
    worker.on('message', (data) => this.emit('message', { data }))
    worker.on('error', (e) => this.emit('error', { message: e instanceof Error ? e.message : String(e) }))
    worker.on('messageerror', () => this.emit('messageerror', {}))
    worker.on('exit', () => { this.terminated = true; this.emit('error', { message: 'worker exited' }) })
  }
  private emit(type: string, ev: { data?: unknown; message?: string }): void {
    for (const l of [...(this.listeners.get(type) ?? [])]) l(ev)
  }
  postMessage(message: unknown, transfer: Transferable[] = []): void {
    this.worker.postMessage(message, transfer as never)
  }
  addEventListener(type: string, l: Listener): void {
    let set = this.listeners.get(type)
    if (!set) this.listeners.set(type, (set = new Set()))
    set.add(l)
  }
  removeEventListener(type: string, l: Listener): void {
    this.listeners.get(type)?.delete(l)
  }
  terminate(): void {
    if (this.terminated) return
    this.terminated = true
    void this.worker.terminate()
  }
}

export interface RealHost {
  client: DocClient
  worker: NodeWorkerAdapter
  changes: (ChangeSet | null)[]
  errors: string[]
  resets: ViewWorkbook[]
  /** Hooks' context (sheet + selection sent with commands). */
  ctx: { value: DocContext | null }
  close(): Promise<void>
}

/** Start the real worker and a partial-replica client; resolves when the first document is live. */
export async function startRealHost(opts: { hooks?: Partial<ClientHooks> } = {}): Promise<RealHost> {
  const url = pathToFileURL(await bundleHostWorker()).href
  const node = new NodeWorker(BOOT, { eval: true, workerData: { url } })
  const worker = new NodeWorkerAdapter(node)
  const state = { changes: [] as (ChangeSet | null)[], errors: [] as string[], resets: [] as ViewWorkbook[], ctx: { value: null as DocContext | null } }
  // eslint-disable-next-line prefer-const
  let client: DocClient
  const hooks: ClientHooks = {
    reset: (view) => state.resets.push(view),
    changed: (cs) => state.changes.push(cs),
    status: () => {},
    error: (m) => state.errors.push(m),
    context: () => state.ctx.value ?? { sheetId: client.view.sheets[0].id, selection: { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] } },
    ...opts.hooks
  }
  client = new DocClient(workerTransport(worker as unknown as Worker), hooks, 'sheet-real')
  await client.ready
  return {
    client, worker, ...state,
    close: async () => { worker.terminate() }
  }
}

/** Wait until `pred` holds (polling the event loop), or throw after `ms`. */
export async function until(pred: () => boolean, ms = 10_000, what = 'condition'): Promise<void> {
  const t0 = Date.now()
  while (!pred()) {
    if (Date.now() - t0 > ms) throw new Error(`timed out waiting for ${what}`)
    await new Promise((r) => setTimeout(r, 5))
  }
}

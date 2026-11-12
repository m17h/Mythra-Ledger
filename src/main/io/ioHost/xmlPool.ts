/**
 * worker_threads pool for block XML generation in the io-host. Jobs are split into contiguous
 * groups (one per worker, balanced by cell count) so a first save of a big sheet renders on every
 * core. If the worker script is missing or a worker dies, rendering falls back to the calling
 * thread (same code), so a save never fails because of the pool.
 */
import { Worker } from 'node:worker_threads'
import { existsSync } from 'node:fs'
import { availableParallelism } from 'node:os'
import { toFileFormula } from '../../../core/engine/fileformat'
import { inlineRenderer, type BlockRenderer, type RenderJob, type RenderResult } from '../../../core/io/save/assemble'

interface Pending { resolve: (r: RenderResult[]) => void; reject: (e: Error) => void }

export class XmlPool {
  private workers: Worker[] = []
  private pending = new Map<number, Pending>()
  private nextId = 1
  private broken = false
  private closing = false
  private workerJobs = 0
  private fallbackReason: string | undefined
  private readonly inline = inlineRenderer(toFileFormula)

  constructor(private script: string, private size = Math.max(1, Math.min(8, availableParallelism() - 1))) {}
  get diagnostics(): { xmlWorkers: number; xmlWorkerJobs: number; xmlFallback?: string } {
    return { xmlWorkers: this.workers.length, xmlWorkerJobs: this.workerJobs, ...(this.fallbackReason ? { xmlFallback: this.fallbackReason } : {}) }
  }
  private warn(reason: string): void {
    if (!this.fallbackReason) console.warn(`[io-host] XML worker pool unavailable; rendering inline: ${reason}`)
    this.fallbackReason = reason
  }

  private ensure(): Worker[] {
    if (this.broken) return []
    if (this.workers.length) return this.workers
    if (!existsSync(this.script)) { this.broken = true; this.warn(`missing script ${this.script}`); return [] }
    for (let i = 0; i < this.size; i++) {
      let w: Worker
      try { w = new Worker(this.script) } catch (e) { this.warn(String(e)); this.fail(); return [] }
      w.on('message', (m: { id: number; results?: RenderResult[]; error?: string }) => {
        const p = this.pending.get(m.id)
        if (!p) return
        this.pending.delete(m.id)
        if (m.results) p.resolve(m.results)
        else p.reject(new Error(m.error ?? 'XML worker failed'))
      })
      w.on('error', e => { this.warn(e.message); this.fail() })
      w.on('exit', code => { if (!this.closing) { this.warn(`worker exited (${code})`); this.fail() } })
      w.unref()
      this.workers.push(w)
    }
    return this.workers
  }

  private fail(): void {
    this.broken = true
    for (const w of this.workers) void w.terminate()
    this.workers = []
    for (const [id, p] of this.pending) { this.pending.delete(id); p.reject(new Error('XML worker stopped')) }
  }

  readonly render: BlockRenderer = async (jobs: RenderJob[]) => {
    const cells = jobs.reduce((n, j) => n + j.block.n, 0)
    // Small saves: not worth a round trip.
    if (jobs.length < 2 || cells < 20_000) return this.inline(jobs)
    const workers = this.ensure()
    if (!workers.length) return this.inline(jobs)
    const groups: RenderJob[][] = workers.map(() => [])
    const target = cells / workers.length
    let g = 0, acc = 0
    for (const j of jobs) {
      if (acc >= target && g < groups.length - 1) { g++; acc = 0 }
      groups[g].push(j)
      acc += j.block.n + 1
    }
    try {
      const parts = await Promise.all(groups.map((group, i) => group.length ? new Promise<RenderResult[]>((resolve, reject) => {
        const id = this.nextId++
        this.pending.set(id, { resolve, reject })
        workers[i].postMessage({ id, jobs: group })
      }) : Promise.resolve([])))
      this.workerJobs += jobs.length
      return parts.flat()
    } catch (e) {
      this.warn(e instanceof Error ? e.message : String(e))
      return this.inline(jobs)
    }
  }

  async close(): Promise<void> {
    this.closing = true
    await Promise.all(this.workers.map(w => w.terminate()))
    this.workers = []
  }
}

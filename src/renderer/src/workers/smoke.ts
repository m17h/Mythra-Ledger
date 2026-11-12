import { createWorker, isolation, requireSharedMemory } from './isolation'
import { createWorkerRpc } from './rpc'
import type { SmokeRequest, SmokeResponse } from './smokeProtocol'

/** Explicit diagnostic, never runs during normal startup. Times include the
 * asynchronous acknowledgement (not just synchronous postMessage enqueue). */
export async function runWorkerSmoke(iterations = 100, bytes = 1024 * 1024) {
  requireSharedMemory()
  if (!Number.isInteger(iterations) || iterations < 1 || iterations > 10_000) throw new Error('Invalid iterations')
  if (!Number.isInteger(bytes) || bytes < 4 || bytes > 64 * 1024 * 1024) throw new Error('Invalid buffer size')
  const start = performance.now()
  const worker = createWorker(() => new Worker(new URL('./smoke.worker.ts', import.meta.url), { type: 'module' }), true)
  const rpc = createWorkerRpc<SmokeRequest, SmokeResponse>(worker)
  try {
    const ready = await rpc.request({ type: 'ping' })
    if (!ready.crossOriginIsolated) throw new Error('Worker is not isolated')
    const startupMs = performance.now() - start
    for (let i = 0; i < 10; i++) await rpc.request({ type: 'ping' })
    const samples = async (request: () => Promise<unknown>) => {
      const times: number[] = []
      for (let i = 0; i < iterations; i++) {
        const t = performance.now(); await request(); times.push(performance.now() - t)
      }
      times.sort((a, b) => a - b)
      return { medianMs: times[Math.floor(times.length / 2)], p95Ms: times[Math.min(times.length - 1, Math.floor(times.length * 0.95))] }
    }
    const postMessage = await samples(() => rpc.request({ type: 'ping' }))
    const shared = new SharedArrayBuffer(bytes)
    const view = new Int32Array(shared, 0, 1)
    Atomics.store(view, 0, 41)
    const response = await rpc.request({ type: 'shared', buffer: shared })
    if (response.value !== 42 || Atomics.load(view, 0) !== 42) throw new Error('SAB was not shared')
    const sabHandoff = await samples(() => rpc.request({ type: 'shared', buffer: shared }))
    let buffer = new ArrayBuffer(bytes)
    const transferRoundTrip = await samples(async () => {
      const promise = rpc.request({ type: 'transfer', buffer }, [buffer])
      if (buffer.byteLength !== 0) throw new Error('ArrayBuffer was not transferred')
      buffer = (await promise).buffer!
      if (buffer.byteLength !== bytes) throw new Error('Transfer response size mismatch')
    })
    return { ...isolation(), workerIsolated: ready.crossOriginIsolated, atomicsValue: Atomics.load(view, 0), iterations, bytes, startupMs, postMessage, sabHandoff, transferRoundTrip }
  } finally { rpc.dispose() }
}

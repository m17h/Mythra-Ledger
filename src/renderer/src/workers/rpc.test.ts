import { describe, expect, it, vi } from 'vitest'
import { createWorkerRpc, serveWorkerRpc, type WorkerEndpoint } from './rpc'
import { createWorker, isolation, requireSharedMemory } from './isolation'

class TestWorker extends EventTarget {
  other!: TestWorker
  terminate = vi.fn()
  postMessage(value: unknown, transfer: Transferable[] = []) {
    const data = structuredClone(value, { transfer })
    queueMicrotask(() => this.other.dispatchEvent(new MessageEvent('message', { data })))
  }
}
function pair() {
  const a = new TestWorker(), b = new TestWorker(); a.other = b; b.other = a
  return { worker: a as unknown as Worker, endpoint: b as unknown as WorkerEndpoint, a, b }
}
describe('typed dedicated-worker RPC', () => {
  it('matches concurrent calls and transfers buffers in both directions', async () => {
    const { worker, endpoint } = pair()
    const stop = serveWorkerRpc<ArrayBuffer, ArrayBuffer>(endpoint, async buffer => ({ value: buffer, transfer: [buffer] }))
    const rpc = createWorkerRpc<ArrayBuffer, ArrayBuffer>(worker)
    const input = new ArrayBuffer(32)
    const response = rpc.request(input, [input])
    expect(input.byteLength).toBe(0)
    expect((await response).byteLength).toBe(32)
    expect((await Promise.all([rpc.request(new ArrayBuffer(8)), rpc.request(new ArrayBuffer(16))])).map(b => b.byteLength)).toEqual([8, 16])
    rpc.dispose(); stop()
  })
  it('shares SAB memory and observes Atomics rather than copying', async () => {
    const { worker, endpoint } = pair()
    const stop = serveWorkerRpc<SharedArrayBuffer, number>(endpoint, buffer => ({ value: Atomics.add(new Int32Array(buffer), 0, 1) + 1 }))
    const rpc = createWorkerRpc<SharedArrayBuffer, number>(worker)
    const buffer = new SharedArrayBuffer(4), view = new Int32Array(buffer)
    Atomics.store(view, 0, 41)
    expect(await rpc.request(buffer)).toBe(42)
    expect(Atomics.load(view, 0)).toBe(42)
    rpc.dispose(); stop()
  })
  it('propagates handler/clone errors and can continue afterwards', async () => {
    const { worker, endpoint } = pair()
    const stop = serveWorkerRpc<number, number>(endpoint, n => { if (n < 0) throw new Error('bad request'); return { value: n } })
    const rpc = createWorkerRpc<number, number>(worker)
    await expect(rpc.request(-1)).rejects.toThrow('bad request')
    await expect(rpc.request((() => {}) as unknown as number)).rejects.toThrow()
    expect(await rpc.request(2)).toBe(2)
    rpc.dispose(); stop()
  })
  it('rejects pending requests on worker failure/disposal and bounds waits', async () => {
    const { worker, a } = pair()
    const rpc = createWorkerRpc<number, number>(worker, 5)
    await expect(rpc.request(1)).rejects.toThrow('timed out')
    const pending = rpc.request(2)
    a.dispatchEvent(new Event('error'))
    await expect(pending).rejects.toThrow('Worker failed')
    await expect(rpc.request(3)).rejects.toThrow('disposed')
    rpc.dispose(); expect(a.terminate).toHaveBeenCalledTimes(1)
  })
  it('requires real isolation only for shared-memory workers', () => {
    vi.stubGlobal('crossOriginIsolated', false)
    try {
      expect(isolation().crossOriginIsolated).toBe(false)
      expect(requireSharedMemory).toThrow('Shared memory requires')
      const factory = vi.fn(() => ({} as Worker))
      expect(() => createWorker(factory, true)).toThrow()
      expect(factory).not.toHaveBeenCalled()
      createWorker(factory); expect(factory).toHaveBeenCalledTimes(1)
    } finally { vi.unstubAllGlobals() }
  })
})

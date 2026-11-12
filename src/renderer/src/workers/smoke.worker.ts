import { isolation } from './isolation'
import { serveWorkerRpc, type WorkerEndpoint } from './rpc'
import type { SmokeRequest, SmokeResponse } from './smokeProtocol'

serveWorkerRpc<SmokeRequest, SmokeResponse>(globalThis as unknown as WorkerEndpoint, request => {
  const base = { crossOriginIsolated: isolation().crossOriginIsolated }
  if (request.type === 'shared') {
    const view = new Int32Array(request.buffer)
    const value = Atomics.add(view, 0, 1) + 1
    Atomics.notify(view, 0)
    return { value: { ...base, value } }
  }
  if (request.type === 'transfer') {
    return { value: { ...base, value: request.buffer.byteLength, buffer: request.buffer }, transfer: [request.buffer] }
  }
  return { value: { ...base, value: 0 } }
})

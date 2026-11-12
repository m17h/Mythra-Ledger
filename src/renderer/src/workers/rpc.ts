export interface RpcRequest<T> { id: number; value: T }
export type RpcResponse<T> = { id: number; ok: true; value: T } | { id: number; ok: false; error: string }
export interface RpcResult<T> { value: T; transfer?: Transferable[] }
export interface WorkerEndpoint {
  postMessage(message: unknown, transfer: Transferable[]): void
  addEventListener(type: 'message', listener: (event: MessageEvent) => void): void
  removeEventListener(type: 'message', listener: (event: MessageEvent) => void): void
}

/** One client per dedicated worker; owns its lifetime. SABs are shared in the
 * payload, never listed as transferables. ArrayBuffers may be transferred. */
export function createWorkerRpc<Request, Response>(worker: Worker, timeoutMs = 30_000) {
  let nextId = 0, closed = false
  const pending = new Map<number, { resolve: (value: Response) => void; reject: (error: Error) => void; timer: ReturnType<typeof setTimeout> }>()
  const onMessage = (event: MessageEvent<RpcResponse<Response>>) => {
    const message = event.data
    if (!message || typeof message !== 'object' || typeof message.id !== 'number' || typeof message.ok !== 'boolean') return
    const call = pending.get(message.id)
    if (!call) return
    pending.delete(message.id); clearTimeout(call.timer)
    if (message.ok) call.resolve(message.value)
    else call.reject(new Error(message.error))
  }
  const dispose = (error = new Error('Worker RPC disposed')) => {
    if (closed) return
    closed = true
    worker.removeEventListener('message', onMessage)
    worker.removeEventListener('error', onError)
    worker.removeEventListener('messageerror', onMessageError)
    worker.terminate()
    for (const call of pending.values()) { clearTimeout(call.timer); call.reject(error) }
    pending.clear()
  }
  const onError = (event: ErrorEvent) => dispose(new Error(event.message || 'Worker failed'))
  const onMessageError = () => dispose(new Error('Worker response could not be deserialized'))
  worker.addEventListener('message', onMessage)
  worker.addEventListener('error', onError)
  worker.addEventListener('messageerror', onMessageError)
  return {
    request(value: Request, transfer: Transferable[] = []): Promise<Response> {
      if (closed) return Promise.reject(new Error('Worker RPC disposed'))
      const id = ++nextId
      return new Promise<Response>((resolve, reject) => {
        const timer = setTimeout(() => { pending.delete(id); reject(new Error('Worker RPC timed out')) }, timeoutMs)
        pending.set(id, { resolve, reject, timer })
        try { worker.postMessage({ id, value } satisfies RpcRequest<Request>, transfer) }
        catch (error) { pending.delete(id); clearTimeout(timer); reject(error) }
      })
    },
    dispose
  }
}

/** Install in the worker. Handlers may return response-side transferables. */
export function serveWorkerRpc<Request, Response>(endpoint: WorkerEndpoint, handle: (value: Request) => RpcResult<Response> | Promise<RpcResult<Response>>): () => void {
  const onMessage = (event: MessageEvent<RpcRequest<Request>>) => {
    const message = event.data
    if (!message || typeof message !== 'object' || !Number.isSafeInteger(message.id) || !('value' in message)) return
    void (async () => {
      try {
        const result = await handle(message.value)
        endpoint.postMessage({ id: message.id, ok: true, value: result.value } satisfies RpcResponse<Response>, result.transfer ?? [])
      } catch (error) {
        endpoint.postMessage({ id: message.id, ok: false, error: error instanceof Error ? error.message : String(error) } satisfies RpcResponse<Response>, [])
      }
    })()
  }
  endpoint.addEventListener('message', onMessage)
  return () => endpoint.removeEventListener('message', onMessage)
}

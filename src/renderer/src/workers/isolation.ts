export function isolation() {
  return {
    crossOriginIsolated: globalThis.crossOriginIsolated === true,
    sharedArrayBuffer: typeof SharedArrayBuffer !== 'undefined'
  }
}

export function requireSharedMemory(): void {
  const state = isolation()
  if (!state.crossOriginIsolated || !state.sharedArrayBuffer) {
    throw new Error('Shared memory requires the isolated Mythra Ledger renderer (app://cellar or the Vite dev server).')
  }
}

/** Keep new Worker(new URL(..., import.meta.url), { type: 'module' }) inside
 * the factory so Vite can statically discover and bundle its entry point. */
export function createWorker(factory: () => Worker, sharedMemory = false): Worker {
  if (sharedMemory) requireSharedMemory()
  return factory()
}

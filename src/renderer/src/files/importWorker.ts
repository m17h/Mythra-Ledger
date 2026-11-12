/// <reference lib="webworker" />
/**
 * Web Worker: fast xlsx scan (native inflate + indexOf scanner). Posts ScanMessages; slab typed
 * arrays are transferred, never cloned. Message in: { bytes: Uint8Array } | { cancel: true }.
 */
import { scanPackage, type ScanMessage } from '@core/io/fast/scanPackage'
import { ZipError } from '@core/io/fast/zipReader'

const scope = self as unknown as DedicatedWorkerGlobalScope
const signal = { aborted: false }

scope.onmessage = (e: MessageEvent<{ bytes?: unknown; cancel?: boolean }>) => {
  const data = e.data
  if (data?.cancel) { signal.aborted = true; return }
  if (!(data?.bytes instanceof Uint8Array)) { scope.postMessage({ type: 'error', message: 'Expected workbook bytes' } satisfies ScanMessage); return }
  void scanPackage(data.bytes, (m, transfer) => scope.postMessage(m, transfer ?? []), signal)
    .catch(error => scope.postMessage({ type: 'error', message: error instanceof Error ? error.message : String(error), ...(error instanceof ZipError ? { code: 'zip' as const } : {}) } satisfies ScanMessage))
}

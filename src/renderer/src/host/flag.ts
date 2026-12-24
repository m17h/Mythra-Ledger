/**
 * DocumentHost feature flag (experimental, default OFF). Read once per window: the document never
 * switches between the in-renderer workbook and the background-thread host while it is open.
 *
 * On when any of: `?dochost=1` on the renderer URL (main adds it for env CELLAR_DOCHOST=1), or the
 * File › Options › Advanced setting "Run document in background thread (experimental)".
 * `?dochost=0` forces it off (tests, diagnostics). In Node (vitest), CELLAR_DOCHOST=1 / 0 decides.
 */
import { isAttached } from '../windows/attached'

const SETTINGS_KEY = 'cellar.settings'

let cached: boolean | null = null

function readFlag(): boolean {
  // A second window on a document always shows it through a replica (host/views.ts).
  if (isAttached()) return true
  // Test mode: CELLAR_DOCHOST=1 in the environment runs the renderer suite against an in-process host.
  const env = (globalThis as { process?: { env?: Record<string, string | undefined> } }).process?.env?.CELLAR_DOCHOST
  if (env === '1') return true
  if (env === '0') return false
  if (typeof window === 'undefined' || typeof Worker === 'undefined') return false
  try {
    const q = new URLSearchParams(globalThis.location?.search ?? '').get('dochost')
    if (q === '1' || q === 'true') return true
    if (q === '0' || q === 'false') return false
    const raw = JSON.parse(globalThis.localStorage?.getItem(SETTINGS_KEY) ?? '{}') as { docHost?: unknown }
    return raw?.docHost === true
  } catch {
    return false
  }
}

/** True when this window runs its document in the DocumentHost worker. */
export function docHostEnabled(): boolean {
  return (cached ??= readFlag())
}

/** Tests only. */
export function setDocHostEnabledForTest(on: boolean | null): void {
  cached = on
}

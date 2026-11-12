/** Keep the CSP in src/renderer/index.html in sync (also used by Vite dev). */
export const RENDERER_META_CSP = "default-src 'self'; script-src 'self'; worker-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; base-uri 'none'; object-src 'none'; form-action 'none'"
// frame-ancestors is a response-header directive (ignored in a meta policy).
export const RENDERER_CSP = RENDERER_META_CSP + "; frame-ancestors 'none'"

export const ISOLATION_HEADERS = {
  'Cross-Origin-Opener-Policy': 'same-origin',
  'Cross-Origin-Embedder-Policy': 'require-corp',
  'Cross-Origin-Resource-Policy': 'same-origin'
} as const

export const RENDERER_URL = 'app://cellar/index.html'

// Node's URL.origin is "null" for custom schemes, even standard Electron
// schemes. Never compare two custom-scheme origins using that property.
export function isAppOrigin(url: URL): boolean {
  return url.protocol === 'app:' && url.hostname === 'cellar' && !url.port && !url.username && !url.password
}

export function isRendererDocument(raw: string, dev?: string): boolean {
  try {
    const url = new URL(raw)
    if (url.username || url.password) return false
    if (dev) {
      const expected = new URL(dev)
      return ['http:', 'https:'].includes(expected.protocol) && url.origin === expected.origin && url.pathname === expected.pathname
    }
    return isAppOrigin(url) && url.pathname === '/index.html'
  } catch { return false }
}

import { readFile, realpath, stat } from 'node:fs/promises'
import { extname, isAbsolute, relative, resolve, sep } from 'node:path'
import { ISOLATION_HEADERS, isAppOrigin, RENDERER_CSP } from '../shared/rendererPolicy'

const MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8', '.svg': 'image/svg+xml',
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
  '.gif': 'image/gif', '.webp': 'image/webp', '.avif': 'image/avif', '.ico': 'image/x-icon',
  '.woff': 'font/woff', '.woff2': 'font/woff2', '.ttf': 'font/ttf', '.otf': 'font/otf',
  '.wasm': 'application/wasm', '.map': 'application/json'
}
const HEADERS = { ...ISOLATION_HEADERS, 'Content-Security-Policy': RENDERER_CSP, 'X-Content-Type-Options': 'nosniff' }

function contained(root: string, target: string): boolean {
  const path = relative(root, target)
  return !!path && path !== '..' && !path.startsWith('..' + sep) && !isAbsolute(path)
}

/** No SPA fallback, network proxy, directories, Windows ADS, or symlink escapes. */
export function rendererFilePath(raw: string, root: string): string | null {
  try {
    const url = new URL(raw)
    if (!isAppOrigin(url)) return null
    const path = decodeURIComponent(url.pathname)
    if (!path.startsWith('/') || /[\\\u0000:]/.test(path) || path.split('/').some(p => p === '..' || p === '.')) return null
    const target = resolve(root, '.' + path)
    return contained(resolve(root), target) ? target : null
  } catch { return null }
}

/** fs is Electron's asar-aware implementation; root stays beside out/main on both OSes. */
export function createRendererHandler(root: string) {
  return async (request: { url: string; method: string }): Promise<Response> => {
    const fail = (status: number) => new Response(null, { status, headers: HEADERS })
    if (request.method !== 'GET' && request.method !== 'HEAD') return fail(405)
    const path = rendererFilePath(request.url, root)
    if (!path) return fail(403)
    try {
      const [base, target] = await Promise.all([realpath(root), realpath(path)])
      if (!contained(base, target)) return fail(403)
      if (!(await stat(target)).isFile()) return fail(404)
      const data = request.method === 'HEAD' ? null : new Uint8Array(await readFile(target))
      return new Response(data, { headers: { ...HEADERS, 'Content-Type': MIME[extname(target).toLowerCase()] ?? 'application/octet-stream' } })
    } catch { return fail(404) }
  }
}

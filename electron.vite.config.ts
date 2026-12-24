import { createHash } from 'node:crypto'
import { resolve } from 'node:path'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'
import type { Plugin } from 'vite'
import react from '@vitejs/plugin-react'
import { ISOLATION_HEADERS, RENDERER_CSP } from './src/shared/rendererPolicy'

const alias = { '@core': resolve(import.meta.dirname, 'src/core') }

/**
 * Dev server only: Vite and @vitejs/plugin-react inject an inline module script (the React Refresh
 * preamble) into index.html. The strict CSP (script-src 'self', sent as a header AND in the page's
 * <meta> tag) blocks it, React never starts and the window stays blank. Allow exactly the inline
 * scripts of the served page by their sha256 hash in both policies, so the dev CSP stays as strict
 * as the packaged one (no 'unsafe-inline').
 */
function devInlineScriptHashes(): Plugin {
  let hashes: string[] = []
  return {
    name: 'cellar-dev-inline-script-hashes',
    apply: 'serve',
    configureServer(server) {
      server.middlewares.use((_req, res, next) => {
        const setHeader = res.setHeader.bind(res)
        res.setHeader = (name, value) =>
          setHeader(name, String(name).toLowerCase() === 'content-security-policy' && hashes.length ? String(value).replace("script-src 'self'", `script-src 'self' ${hashes.join(' ')}`) : value)
        next()
      })
    },
    transformIndexHtml: {
      order: 'post',
      handler(html) {
        hashes = [...html.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/g)].map((m) => `'sha256-${createHash('sha256').update(m[1]).digest('base64')}'`)
        // the page's <meta> CSP applies too (both policies must allow a script)
        return hashes.length ? html.replace(/(<meta http-equiv="Content-Security-Policy" content="[^"]*?)script-src 'self'/, `$1script-src 'self' ${hashes.join(' ')}`) : html
      }
    }
  }
}

export default defineConfig({
  main: {
    plugins: [externalizeDepsPlugin()],
    resolve: { alias },
    // ioHost.js: the background-save utility process (src/main/io/ioHost), forked by main;
    // ioXmlWorker.js: its worker_threads XML renderer; sqliteHost.js: reads SQLite databases.
    build: { rollupOptions: { input: { index: resolve(import.meta.dirname, 'src/main/index.ts'), ioHost: resolve(import.meta.dirname, 'src/main/io/ioHost/host.ts'), ioXmlWorker: resolve(import.meta.dirname, 'src/main/io/ioHost/xmlWorker.ts'), sqliteHost: resolve(import.meta.dirname, 'src/main/data/sqliteHost.ts') } } }
  },
  preload: { plugins: [externalizeDepsPlugin()], resolve: { alias } },
  renderer: {
    server: { headers: { ...ISOLATION_HEADERS, 'Content-Security-Policy': RENDERER_CSP } },
    worker: { format: 'es' },
    resolve: { alias: { ...alias, '@renderer': resolve(import.meta.dirname, 'src/renderer/src') } },
    plugins: [react(), devInlineScriptHashes()]
  }
})

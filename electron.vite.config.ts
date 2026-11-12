import { resolve } from 'node:path'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'
import react from '@vitejs/plugin-react'
import { ISOLATION_HEADERS, RENDERER_CSP } from './src/shared/rendererPolicy'

const alias = { '@core': resolve(import.meta.dirname, 'src/core') }

export default defineConfig({
  main: {
    plugins: [externalizeDepsPlugin()],
    resolve: { alias },
    // ioHost.js: the background-save utility process (src/main/io/ioHost), forked by main;
    // ioXmlWorker.js: its worker_threads XML renderer.
    build: { rollupOptions: { input: { index: resolve(import.meta.dirname, 'src/main/index.ts'), ioHost: resolve(import.meta.dirname, 'src/main/io/ioHost/host.ts'), ioXmlWorker: resolve(import.meta.dirname, 'src/main/io/ioHost/xmlWorker.ts') } } }
  },
  preload: { plugins: [externalizeDepsPlugin()], resolve: { alias } },
  renderer: {
    server: { headers: { ...ISOLATION_HEADERS, 'Content-Security-Policy': RENDERER_CSP } },
    worker: { format: 'es' },
    resolve: { alias: { ...alias, '@renderer': resolve(import.meta.dirname, 'src/renderer/src') } },
    plugins: [react()]
  }
})

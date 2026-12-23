import { resolve } from 'node:path'
import { defineConfig } from 'vitest/config'

// The renderer suite with the DocumentHost on (in-process host, full-mirror replica): every UI
// command and query goes through the host routes. `npm run test:dochost`.
export default defineConfig({
  resolve: { alias: { '@core': resolve(import.meta.dirname, 'src/core'), '@renderer': resolve(import.meta.dirname, 'src/renderer/src') } },
  test: { testTimeout: 30_000, maxWorkers: Number(process.env.CELLAR_TEST_WORKERS) || 4, include: ['src/renderer/**/*.test.ts', 'src/renderer/**/*.test.tsx'], environment: 'node', setupFiles: ['src/core/io/fast/diffSetup.ts'], env: { CELLAR_DOCHOST: '1' } }
})

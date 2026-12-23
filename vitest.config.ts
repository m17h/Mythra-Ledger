import { resolve } from 'node:path'
import { defineConfig } from 'vitest/config'

export default defineConfig({
  resolve: { alias: { '@core': resolve(import.meta.dirname, 'src/core'), '@renderer': resolve(import.meta.dirname, 'src/renderer/src') } },
  test: { testTimeout: 30_000, maxWorkers: Number(process.env.CELLAR_TEST_WORKERS) || 4, include: ['src/**/*.test.ts', 'src/**/*.test.tsx'], environment: 'node', setupFiles: ['src/core/io/fast/diffSetup.ts'] }
})

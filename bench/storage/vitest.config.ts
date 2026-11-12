import { resolve } from 'node:path'
import { defineConfig } from 'vitest/config'

// Storage-agent micro benchmarks (not part of `npm test`):
//   npx vitest run --config bench/storage/vitest.config.ts
// CELLAR_BENCH_ROWS overrides the row count (default 200k x 20, 800k formulas).
const root = resolve(import.meta.dirname, '../..')
export default defineConfig({
  root,
  resolve: { alias: { '@core': resolve(root, 'src/core'), '@renderer': resolve(root, 'src/renderer/src') } },
  test: {
    include: ['bench/storage/**/*.bench.test.ts'],
    environment: 'node',
    testTimeout: 600_000,
    hookTimeout: 600_000,
    pool: 'forks',
    fileParallelism: false,
    maxWorkers: 1,
    execArgv: ['--expose-gc', '--max-old-space-size=6144']
  }
})

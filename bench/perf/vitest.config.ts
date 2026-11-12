import { resolve } from 'node:path'
import { defineConfig } from 'vitest/config'

// Cellar perf suite (not part of `npm test`):
//   npm run bench         200k rows x 20 cols
//   npm run bench:quick   40k rows
// BENCH_ROWS / BENCH_SCENARIOS / BENCH_SKIP_IO override (see bench/perf/perf.bench.test.ts).
const root = resolve(import.meta.dirname, '../..')
export const benchConfig = (env: Record<string, string> = {}) =>
  defineConfig({
    root,
    resolve: { alias: { '@core': resolve(root, 'src/core'), '@renderer': resolve(root, 'src/renderer/src') } },
    test: {
      include: ['bench/perf/**/*.bench.test.ts'],
      environment: 'node',
      testTimeout: 3_600_000,
      hookTimeout: 600_000,
      pool: 'forks',
      fileParallelism: false,
      execArgv: ['--expose-gc', '--max-old-space-size=6144'],
      env,
      silent: false
    }
  })

export default benchConfig()

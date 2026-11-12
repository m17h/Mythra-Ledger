import { resolve } from 'node:path'
import { defineConfig } from 'vitest/config'
const root = resolve(import.meta.dirname, '../..')
export default defineConfig({
  root,
  resolve: { alias: { '@core': resolve(root, 'src/core'), '@renderer': resolve(root, 'src/renderer/src') } },
  test: { include: ['bench/dochost/*.test.ts'], environment: 'node', testTimeout: 3_600_000, pool: 'forks', fileParallelism: false, maxWorkers: 1, execArgv: ['--max-old-space-size=6144'], silent: false }
})

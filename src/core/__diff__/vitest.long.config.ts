import { resolve } from 'node:path'
import { defineConfig } from 'vitest/config'

// Long differential tier (`npm run test:diff:long`): DIFF_LONG=1 without shell-specific env syntax.
const root = resolve(import.meta.dirname, '../../..')
export default defineConfig({
  root,
  resolve: { alias: { '@core': resolve(root, 'src/core'), '@renderer': resolve(root, 'src/renderer/src') } },
  test: { maxWorkers: Number(process.env.CELLAR_TEST_WORKERS) || 4, include: ['src/core/__diff__/**/*.test.ts'], environment: 'node', env: { DIFF_LONG: '1' }, testTimeout: 3_600_000 }
})

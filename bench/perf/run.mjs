#!/usr/bin/env node
// Cross-platform launcher for the perf suite (sets env vars without shell-specific syntax).
//
//   npm run bench                  200k rows x 20 cols, live core, results saved to bench/results/
//   npm run bench -- --quick       40k rows
//   npm run bench -- --status      40k rows, no xlsx, one run per op, not saved (~1 min; run often)
//   npm run bench -- --baseline    frozen v1 core (src/reference/v1/core); combine with --quick
//   options: --rows N  --scenarios perf,mixed  --no-io  --io-only  --io-pool  --no-save
import { spawnSync } from 'node:child_process'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..')
const args = process.argv.slice(2)
const has = (f) => args.includes(f)
const val = (f) => {
  const i = args.indexOf(f)
  return i >= 0 ? args[i + 1] : undefined
}
const env = { ...process.env }
if (has('--quick') || has('--status')) env.BENCH_ROWS = '40000'
if (has('--status')) Object.assign(env, { BENCH_SKIP_IO: '1', BENCH_MAX_RUNS: '1', BENCH_NO_SAVE: '1' })
if (has('--baseline')) env.BENCH_CORE = 'ref'
if (val('--rows')) env.BENCH_ROWS = val('--rows')
if (val('--scenarios')) env.BENCH_SCENARIOS = val('--scenarios')
if (has('--no-io')) env.BENCH_SKIP_IO = '1'
if (has('--no-save')) env.BENCH_NO_SAVE = '1'
if (has('--io-only')) env.BENCH_ONLY_IO = '1'
if (has('--io-pool')) env.BENCH_IO_POOL = '1'

const vitest = resolve(root, 'node_modules/vitest/vitest.mjs')
const r = spawnSync(process.execPath, [vitest, 'run', '--config', 'bench/perf/vitest.config.ts'], { cwd: root, env, stdio: 'inherit' })
process.exit(r.status ?? 1)

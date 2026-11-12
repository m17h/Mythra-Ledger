import { it } from 'vitest'
import { writeFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { loadCore } from '../../bench/perf/core'
import { buildPerf } from '../../bench/perf/scenarios'

it('generate', async () => {
  const rows = Number(process.env.GEN_ROWS ?? 200000)
  const core = await loadCore('live')
  const t0 = performance.now()
  const { wb } = buildPerf(core, rows)
  core.createEngine(wb)
  const t1 = performance.now()
  const bytes = await core.exportXlsx(wb)
  writeFileSync(resolve(process.env.GEN_OUT ?? import.meta.dirname, `big-${rows}.xlsx`), bytes)
  console.log('built', Math.round(t1 - t0), 'ms; exported', Math.round(performance.now() - t1), 'ms;', bytes.byteLength, 'bytes')
}, 3_600_000)

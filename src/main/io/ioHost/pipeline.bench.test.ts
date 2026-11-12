/** Opt-in, identical before/after pipeline harness. Outputs only under .tmp/io-fixes. */
import { it } from 'vitest'
import { mkdir, writeFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { Workbook } from '../../../core/model/workbook'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { HostState, runHostSave } from './hostCore'
import { XmlPool } from './xmlPool'

it.skipIf(!process.env.CELLAR_IO_PIPELINE_BENCH)('measures save first/resave/one-edit at a fixed workload', async () => {
  const rows = Number(process.env.CELLAR_IO_PIPELINE_ROWS ?? 200000), label = process.env.CELLAR_IO_PIPELINE_LABEL ?? 'before'
  const wb = new Workbook(), sheet = wb.sheets[0]
  for (let start = 0; start < rows; start += 4096) {
    const keys: number[] = [], cells: { value: number; formula?: string }[] = []
    for (let r = start; r < Math.min(rows, start + 4096); r++) for (let c = 0; c < 20; c++) {
      keys.push(r * 16384 + c)
      cells.push(c < 16 ? { value: (r * 31 + c * 7) % 1000 } : { value: 2 * ((r * 31 + (c - 16) * 7) % 1000), formula: `${String.fromCharCode(65 + c - 16)}${r + 1}*2` })
    }
    sheet.loadCells(keys, cells)
  }
  const dir = resolve('.tmp/io-fixes'), path = resolve(dir, `pipeline-${rows}-café-😀.xlsx`)
  await mkdir(dir, { recursive: true })
  const mirror = new SaveMirror(wb), pool = new XmlPool(resolve('out/main/ioXmlWorker.js')), state = new HostState(pool.render, () => pool.diagnostics)
  const results: unknown[] = []
  try {
    for (const kind of ['first', 'resave', 'one-edit']) {
      if (kind === 'one-edit') wb.setCell(sheet.id, 12345, 3, { value: 777 })
      let peak = process.memoryUsage().rss
      const sample = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 2)
      const start = performance.now(), job = beginHostSave(wb, mirror), captured = performance.now()
      try {
        const { Session } = await import('node:inspector/promises')
        const profile = process.env.CELLAR_IO_PROFILE_ENCODE && kind === 'first' ? new Session() : null
        if (profile) { profile.connect(); await profile.post('Profiler.enable'); await profile.post('Profiler.setSamplingInterval', { interval: 1000 }); await profile.post('Profiler.start') }
        const cpu = process.cpuUsage(), encodingStart = performance.now()
        const req = await job.request(), encoded = performance.now()
        const used = process.cpuUsage(cpu)
        if (profile) {
          const { profile: data } = await profile.post('Profiler.stop')
          profile.disconnect()
          const self = new Map<number, number>()
          for (let i = 0; i < (data.samples?.length ?? 0); i++) self.set(data.samples![i], (self.get(data.samples![i]) ?? 0) + (data.timeDeltas?.[i] ?? 0))
          const top = data.nodes.map(n => ({ name: n.callFrame.functionName || '(anonymous)', file: n.callFrame.url, line: n.callFrame.lineNumber + 1, selfMs: Math.round((self.get(n.id) ?? 0) / 1000) })).sort((a, b) => b.selfMs - a.selfMs).slice(0, 25)
          const summary = { rows, wallMs: Math.round(encoded - encodingStart), userCpuMs: Math.round(used.user / 1000), systemCpuMs: Math.round(used.system / 1000), top }
          process.stdout.write('ENCODE-PROFILE ' + JSON.stringify(summary) + '\n')
          await writeFile(resolve(dir, `encode-profile-${rows}.json`), JSON.stringify(summary, null, 2))
          await writeFile(resolve(dir, `encode-${rows}.cpuprofile`), JSON.stringify(data))
        }
        const result = await runHostSave({ ...req, path }, state)
        job.commit()
        peak = Math.max(peak, process.memoryUsage().rss)
        const row = { label, rows, kind, ms: Math.round(performance.now() - start), captureMs: Math.round(captured - start), encodeMs: Math.round(encoded - captured), hostMs: Math.round(result.ms), peakRssMiB: Math.round(peak / 2 ** 20), bytes: result.bytes, reused: result.reusedBlocks, blocks: result.blocks, workers: result.xmlWorkers }
        results.push(row); process.stdout.write(JSON.stringify(row) + '\n')
      } finally { clearInterval(sample) }
    }
    await writeFile(resolve(dir, `${label}-${rows}.json`), JSON.stringify(results, null, 2))
  } finally { mirror.dispose(); await pool.close() }
}, 600000)

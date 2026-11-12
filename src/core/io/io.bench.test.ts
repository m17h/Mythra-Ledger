/**
 * IO benchmark (200k × 20, 800k formulas). Opt-in: CELLAR_IO_BENCH=1 (and a big heap):
 *   NODE_OPTIONS=--max-old-space-size=8192 CELLAR_IO_BENCH=1 npx vitest run src/core/io/io.bench.test.ts
 * Prints timings, the longest event-loop stall and peak RSS for each phase.
 */
import { describe, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { exportXlsxParts, importXlsx } from './xlsx'
import { exportXlsx as refExport } from '../../reference/v1/core/io/xlsx'
import { BlockCache, buildZip } from '../../main/io/zipWriter'
import { importXlsxFast } from './fastImport'
import { scanPackage } from './fast/scanPackage'
import { SaveMirror } from './save/mirror'
import { beginHostSave } from './save/prepare'
import { HostState, runHostSave } from '../../main/io/ioHost/hostCore'
import { createEngine } from '../engine'
import { applyJournal, decodeJournal, encodeRecords, journalRecords, JournalStyles } from './journal'
import { existsSync, mkdtempSync } from 'node:fs'
import { XmlPool } from '../../main/io/ioHost/xmlPool'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

const ROWS = Number(process.env.CELLAR_IO_BENCH_ROWS ?? 200_000)

export function bigWorkbook(rows = ROWS): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.loadWithoutRollback(() => {
    for (let r = 0; r < rows; r++) {
      const n = r + 1
      for (let c = 0; c < 12; c++) wb.setCell(s.id, r, c, { value: (r * 31 + c * 7) % 1000 })
      for (let c = 12; c < 16; c++) wb.setCell(s.id, r, c, { value: `item ${r % 5000} ${c}` })
      wb.setCell(s.id, r, 16, { value: 0, formula: `A${n}*2` })
      wb.setCell(s.id, r, 17, { value: 0, formula: `SUM(A${n}:D${n})` })
      wb.setCell(s.id, r, 18, { value: 0, formula: `B${n}+C${n}` })
      wb.setCell(s.id, r, 19, { value: 0, formula: `IF(A${n}>500,1,0)` })
    }
  })
  return wb
}

/** Measure wall time, longest event-loop block and peak RSS of an async phase. */
export async function measure<T>(label: string, fn: () => Promise<T>): Promise<T> {
  let last = performance.now(), longest = 0, peak = process.memoryUsage().rss, on = true
  const probe = () => {
    const now = performance.now()
    longest = Math.max(longest, now - last)
    last = now
    peak = Math.max(peak, process.memoryUsage().rss)
    if (on) setTimeout(probe, 1)
  }
  setTimeout(probe, 1)
  const t0 = performance.now()
  const out = await fn()
  const ms = performance.now() - t0
  on = false
  longest = Math.max(longest, performance.now() - last)
  process.stderr.write(`[io-bench] ${label}: ${ms.toFixed(0)} ms, longest block ${longest.toFixed(0)} ms, peak RSS ${(peak / 2 ** 20).toFixed(0)} MB
`)
  return out
}

const concat = (chunks: Uint8Array[]) => Buffer.concat(chunks.map(c => Buffer.from(c.buffer, c.byteOffset, c.length)))

describe.skipIf(!process.env.CELLAR_IO_BENCH_WRITE)('io bench file', () => {
  it('writes the 200k x 20 benchmark workbook', async () => {
    const wb = bigWorkbook()
    createEngine(wb)
    const zip = await buildZip(await exportXlsxParts(wb))
    const { writeFileSync } = await import('node:fs')
    writeFileSync(process.env.CELLAR_IO_BENCH_WRITE!, concat(zip.chunks))
  }, 600_000)
})

describe.skipIf(!process.env.CELLAR_IO_BENCH)('io bench', () => {
  it('journal', async () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    let text = ''
    let ms = 0
    const styles = new JournalStyles()
    wb.on(cs => { const t0 = performance.now(); text += encodeRecords(journalRecords(wb, cs, styles)!); ms += performance.now() - t0 })
    wb.transact('fill', () => { for (let r = 0; r < 200_000; r++) wb.setCell(s.id, r, 0, { value: r * 3 }) })
    process.stderr.write(`[io-bench] journal: 200k-cell fill recorded in ${ms.toFixed(0)} ms, ${(text.length / 2 ** 20).toFixed(1)} MB\n`)
    let single = ''
    const one = new Workbook()
    one.on(cs => { single += encodeRecords(journalRecords(one, cs, new JournalStyles())!) })
    one.setCell(one.sheets[0].id, 10, 2, { value: 42 })
    process.stderr.write(`[io-bench] journal: single-edit record ${single.length} bytes\n`)
    const target = new Workbook()
    await measure('journal replay of the 200k fill', async () => applyJournal(target, decodeJournal(text)))
  }, 600_000)

  it('background save', async () => {
    const wb = bigWorkbook()
    createEngine(wb)
    // The real io-host renders block XML on its worker pool (built by npm run build).
    const workerScript = join(process.cwd(), 'out', 'main', 'ioXmlWorker.js')
    const pool = existsSync(workerScript) ? new XmlPool(workerScript) : null
    process.stderr.write(`[io-bench] XML rendering: ${pool ? 'worker_threads pool' : 'inline (run npm run build for the pool)'}
`)
    const mirror = new SaveMirror(wb), state = new HostState(pool?.render)
    const path = join(mkdtempSync(join(tmpdir(), 'cellar-bench-')), 'Book.xlsx')
    const once = async (label: string) => {
      const t0 = performance.now()
      const job = beginHostSave(wb, mirror)
      const sync = performance.now() - t0
      const req = await measure(label + ': renderer work (encode + skeleton)', () => job.request())
      const res = await measure(label + ': io-host (assemble + deflate + atomic write)', () => runHostSave({ ...req, path }, state))
      job.commit()
      process.stderr.write(`[io-bench] ${label}: Ctrl+S synchronous snapshot ${sync.toFixed(1)} ms; blocks ${res.blocks}, reused ${res.reusedBlocks}; file ${(res.bytes / 2 ** 20).toFixed(1)} MB
`)
    }
    await once('first save')
    await once('unchanged resave')
    wb.setCell(wb.sheets[0].id, 123_456, 3, { value: 7 })
    await once('one-cell edit')
  }, 600_000)

  it('save', async () => {
    const wb = await measure(`build ${ROWS}×20`, async () => bigWorkbook())
    if (process.env.CELLAR_IO_BENCH_REF) await measure('old save (reference exportXlsx, JSZip DEFLATE)', () => refExport(wb as never))
    const parts = await measure('new: exportXlsxParts (renderer work)', () => exportXlsxParts(wb))
    const cache = new BlockCache(1 << 30)
    const zip = await measure('new: buildZip level 6 (native, parallel)', () => buildZip(parts, { cache }))
    process.stderr.write(`[io-bench] file ${(zip.bytes / 2 ** 20).toFixed(1)} MB
`)
    await measure('new: buildZip unchanged resave (cache)', () => buildZip(parts, { cache }))
    const bytes = concat(zip.chunks)
    await measure('fast open: scan only (worker work)', async () => { let cells = 0; await scanPackage(bytes, m => { if (m.type === 'slab') cells += m.slab.n }); return cells })
    let t0 = 0, first = 0
    const fast = await measure('fast open: importXlsxFast inline (scan + apply + skeleton, one thread)', () => { t0 = performance.now(); return importXlsxFast(bytes, { onFirstScreen: () => { first = performance.now() - t0 } }) })
    process.stderr.write(`[io-bench] fast open first screen after ${first.toFixed(0)} ms; cells ${fast.sheets[0].cells.size}
`)
    if (process.env.CELLAR_IO_BENCH_OPEN) await measure('old open (importXlsx)', () => importXlsx(bytes))
  }, 600_000)
})

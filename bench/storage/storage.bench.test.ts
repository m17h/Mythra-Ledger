/**
 * Storage benchmarks on the perf-plan sheet: 200k rows x 20 cols, 16 value columns + 4 formula
 * columns (800k formulas). Prints one line per measurement; asserts nothing beyond sanity.
 */
import { writeFileSync } from 'node:fs'
import { it } from 'vitest'
import { Workbook } from '../../src/core/model/workbook'
import * as cmd from '../../src/core/commands'
import { createEngine } from '../../src/core/engine'

const ROWS = Number(process.env.CELLAR_BENCH_ROWS ?? 200_000)
const WITH_ENGINE = process.env.CELLAR_BENCH_ENGINE !== '0'

const gc = () => (globalThis as { gc?: () => void }).gc?.()
const heap = () => {
  gc(); gc()
  return process.memoryUsage().heapUsed / 2 ** 20
}
const time = (fn: () => void) => {
  const t0 = performance.now()
  fn()
  return performance.now() - t0
}
const out: string[] = []
const log = (name: string, ms: number, extra = '') => {
  const line = `${name.padEnd(42)} ${ms.toFixed(2).padStart(10)} ms ${extra}`
  out.push(line)
  console.log(line)
}

function build(rows: number): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < 16; c++) wb.setCell(s.id, r, c, { value: (r * 7 + c) % 1000 })
      const n = r + 1
      wb.setCell(s.id, r, 16, { value: null, formula: `A${n}+B${n}` })
      wb.setCell(s.id, r, 17, { value: null, formula: `Q${n}*2` })
      wb.setCell(s.id, r, 18, { value: null, formula: `SUM(A${n}:D${n})` })
      wb.setCell(s.id, r, 19, { value: null, formula: r === 0 ? 'Q1' : `T${r}+Q${n}` })
    }
  })
  return wb
}

it(`storage bench ${ROWS}x20`, () => {
  const h0 = heap()
  let wb!: Workbook
  log('build (setCell x 4M, no history)', time(() => (wb = build(ROWS))))
  const s = wb.sheets[0]
  log('model heap after build', 0, `${(heap() - h0).toFixed(0)} MB`)

  // ---- reads
  let acc = 0
  log('random getCell x 1M', time(() => {
    let x = 12345
    for (let i = 0; i < 1_000_000; i++) {
      x = (x * 1103515245 + 12345) & 0x7fffffff
      const v = s.getCell(x % ROWS, x % 20)?.value
      if (typeof v === 'number') acc += v
    }
  }))
  log('viewport 50x20 getCell x 1000 frames', time(() => {
    for (let f = 0; f < 1000; f++) {
      const top = (f * 997) % (ROWS - 50)
      for (let r = top; r < top + 50; r++) for (let c = 0; c < 20; c++) {
        const v = s.getCell(r, c)?.value
        if (typeof v === 'number') acc += v
      }
    }
  }))
  log('column scan (getValue col 3, all rows)', time(() => {
    for (let r = 0; r < ROWS; r++) {
      const v = s.getValue(r, 3)
      if (typeof v === 'number') acc += v
    }
  }))
  log('iterate sheet.cells (all)', time(() => {
    for (const [k, c] of s.cells) if (typeof c.value === 'number') acc += k & 1
  }))
  log('usedRange()', time(() => s.usedRange()))

  // ---- structural, model only (no engine): formula text adjust is skipped without an engine
  const structuralOps = (tag: string) => {
    const hb = heap()
    log(`${tag} insertRows(100, 1)`, time(() => cmd.insertRows(wb, s.id, 100, 1)), `undo bytes ~${(heap() - hb).toFixed(1)} MB`)
    log(`${tag} undo insert`, time(() => wb.undo()))
    log(`${tag} redo insert`, time(() => wb.redo()))
    log(`${tag} undo insert (2)`, time(() => wb.undo()))
    const hd = heap()
    log(`${tag} deleteRows(100, 1)`, time(() => cmd.deleteRows(wb, s.id, 100, 1)), `undo bytes ~${(heap() - hd).toFixed(1)} MB`)
    log(`${tag} undo delete`, time(() => wb.undo()))
    log(`${tag} insertCols(2, 1)`, time(() => cmd.insertCols(wb, s.id, 2, 1)))
    log(`${tag} undo insertCols`, time(() => wb.undo()))
    log(`${tag} deleteRows(0, 1000)`, time(() => cmd.deleteRows(wb, s.id, 0, 1000)))
    log(`${tag} undo deleteRows(0,1000)`, time(() => wb.undo()))
  }
  structuralOps('model')
  log('model sanity', 0, String(s.getCell(ROWS - 1, 19)?.formula))

  if (WITH_ENGINE) {
    log('createEngine (rebuild)', time(() => createEngine(wb)))
    structuralOps('engine')
    const hb = heap()
    log('engine heap delta', 0, `${(hb - h0).toFixed(0)} MB total`)
    log('sort 200k by col 3 (desc)', time(() => cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 15 } }, [{ col: 3, descending: true }])))
    log('undo sort', time(() => wb.undo()))
  }
  writeFileSync(process.env.CELLAR_BENCH_OUT ?? 'bench/storage/last.txt', out.join('\n') + `\n(acc ${acc})\n`)
})

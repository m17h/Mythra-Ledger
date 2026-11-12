import { writeFileSync } from 'node:fs'
import { it } from 'vitest'
import { Workbook } from '../../src/core/model/workbook'
import * as cmd from '../../src/core/commands'
const ROWS = 200_000
it('sort', () => {
  const wb = new Workbook(); const s = wb.sheets[0]
  wb.withoutHistory(() => { for (let r = 0; r < ROWS; r++) for (let c = 0; c < 20; c++) wb.setCell(s.id, r, c, { value: c === 4 ? `name ${(r * 7919) % 100000}` : (r * 7 + c * 13) % 1000 }) })
  const out: string[] = []
  let cs = 0
  wb.on((c) => { cs = [...c.cells.values()].reduce((n, x) => n + x.size, 0) })
  const t = (n: string, f: () => void) => { const t0 = performance.now(); f(); out.push(`${n}: ${(performance.now() - t0).toFixed(1)} ms (marked ${cs})`) }
  const all = { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 19 } }
  t('sort numeric 200k x 20 (model only)', () => cmd.sortRange(wb, s.id, all, [{ col: 3, descending: true }]))
  t('undo', () => wb.undo())
  t('redo', () => wb.redo())
  t('undo', () => wb.undo())
  t('sort text (collator) 200k x 20', () => cmd.sortRange(wb, s.id, all, [{ col: 4 }]))
  t('undo', () => wb.undo())
  t('re-sort already sorted (no-op)', () => { cmd.sortRange(wb, s.id, all, [{ col: 4 }]); cmd.sortRange(wb, s.id, all, [{ col: 4 }]) })
  writeFileSync('bench/storage/sort.txt', out.join('\n'))
})

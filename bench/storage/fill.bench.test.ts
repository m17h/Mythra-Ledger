import { writeFileSync } from 'node:fs'
import { it } from 'vitest'
import { Workbook } from '../../src/core/model/workbook'
import { createEngine } from '../../src/core/engine'
import { fillDown } from '../../src/core/commands/fill'
import { currentRegion } from '../../src/renderer/src/grid/selection'
const ROWS = Number(process.env.CELLAR_BENCH_ROWS ?? 200_000)
it('fill', () => {
  const wb = new Workbook(); const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < ROWS; r++) {
      for (let c = 0; c < 16; c++) wb.setCell(s.id, r, c, { value: (r * 7 + c) % 1000 })
      const n = r + 1
      wb.setCell(s.id, r, 16, { value: null, formula: `A${n}+B${n}` })
      wb.setCell(s.id, r, 17, { value: null, formula: `Q${n}*2` })
      wb.setCell(s.id, r, 18, { value: null, formula: `SUM(A${n}:D${n})` })
      wb.setCell(s.id, r, 19, { value: null, formula: r === 0 ? 'Q1' : `T${r}+Q${n}` })
    }
  })
  const out: string[] = []
  const t = (n: string, f: () => void) => { const t0 = performance.now(); f(); out.push(`${n}: ${(performance.now() - t0).toFixed(1)} ms`) }
  t('currentRegion A1 (no engine)', () => currentRegion(s, { row: 0, col: 0 }))
  t('currentRegion mid', () => currentRegion(s, { row: 100000, col: 10 }))
  createEngine(wb)
  const before = wb.canUndo
  t('fillDown Q1:S(all) unchanged (engine)', () => fillDown(wb, s.id, { start: { row: 0, col: 16 }, end: { row: ROWS - 1, col: 18 } }))
  out.push(`undo entry created: ${wb.canUndo !== before}`)
  t('translate x600k', () => { for (let r = 1; r < ROWS; r++) for (let c = 16; c < 19; c++) wb.engine!.translateFormula(s.getCell(0, c)!.formula!, { row: 0, col: c }, { row: r, col: c }) })
  writeFileSync('bench/storage/fill.txt', out.join('\n'))
})

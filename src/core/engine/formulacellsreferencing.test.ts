/**
 * formulaCellsReferencing lets cut/paste rewrite only the formulas that can change: the result must
 * be identical to the full scan.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine } from '.'
import { colLetters } from './tokenizer'
import { seeded } from './testutil'

const snapshot = (wb: Workbook) =>
  wb.sheets.map((s) => [...s.cells].filter(([, c]) => c.formula !== undefined).map(([k, c]) => `${k}:${c.formula}`).join('|')).join('#')

describe('formulaCellsReferencing', () => {
  it('cut/paste with the graph gives the same formulas as the full scan', () => {
    const rnd = seeded(5)
    const int = (n: number) => Math.floor(rnd() * n)
    const cell = () => `${rnd() < 0.3 ? '$' : ''}${colLetters(int(8))}${rnd() < 0.3 ? '$' : ''}${1 + int(16)}`
    const ref = () =>
      [
        cell(),
        `${cell()}:${cell()}`,
        `'Data'!${cell()}`,
        `ROW(${cell()})`,
        `OFFSET(${cell()},1,1)`,
        `SUM(${colLetters(int(8))}:${colLetters(int(8))})`,
        `INDEX(${cell()}:${cell()},1)`,
        `"${cell()}"`
      ][int(8)]
    const books = [0, 1].map(() => {
      const wb = new Workbook()
      cmd.addSheet(wb, 'Data')
      createEngine(wb)
      return wb
    })
    // the second book scans everything (no graph query)
    ;(books[1].engine as unknown as Record<string, unknown>).formulaCellsReferencing = undefined
    const each = (fn: (wb: Workbook) => void) => books.forEach(fn)
    const inputs: [number, number, number, string][] = []
    for (let i = 0; i < 80; i++) inputs.push([int(2), int(18), int(9), rnd() < 0.7 ? `=${ref()}+${ref()}` : String(int(50))])
    each((wb) => {
      for (const [s, r, c, v] of inputs) cmd.setCellInput(wb, wb.sheets[s].id, r, c, v)
    })
    for (let step = 0; step < 80; step++) {
      const s = int(2)
      const r = int(14)
      const c = int(7)
      const from = { start: { row: r, col: c }, end: { row: r + int(3), col: c + int(3) } }
      const toSheet = rnd() < 0.8 ? s : 1 - s
      const to = { row: int(16), col: int(8) }
      each((wb) => cmd.moveRange(wb, wb.sheets[s].id, from, wb.sheets[toSheet].id, to))
      expect(snapshot(books[0])).toBe(snapshot(books[1]))
      if (rnd() < 0.2) each((wb) => wb.undo())
      expect(snapshot(books[0])).toBe(snapshot(books[1]))
    }
  })
})

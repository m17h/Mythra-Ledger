/**
 * formulaCellsReferencing lets cut/paste rewrite only the formulas that can change: the result must
 * be identical to the full scan.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
import { engineFlags, type FormulaEngine } from './engine'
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

  for (const seed of [11, 12, 13, 14, 15]) it(`with formula groups (seed ${seed}): only the members a cut rewrites leave their group; text matches the full scan, values match groups off`, () => {
    const min = engineFlags.groupMin
    const on = engineFlags.groups
    engineFlags.groupMin = 2
    engineFlags.groups = true
    try {
      const rnd = seeded(seed)
      const int = (n: number) => Math.floor(rnd() * n)
      const ROWS = 40
      // groupable references into the data columns A:D only (relative, mixed and absolute rows;
      // another sheet fully absolute). No range turns around in a member (A5:B$3 below row 3):
      // groups render those differently from their text, a separate known issue.
      const cell = () => `${rnd() < 0.2 ? '$' : ''}${colLetters(int(4))}${rnd() < 0.3 ? '$' : ''}${1 + int(ROWS)}`
      const range = () => {
        const a = int(ROWS)
        const b = int(ROWS)
        const c = int(4)
        const fixed = [0, 1, 3][int(3)] // relative, absolute top only, both absolute
        return `SUM(${colLetters(c)}${fixed ? '$' : ''}${1 + Math.min(a, b)}:${colLetters(c + int(4 - c))}${fixed === 3 ? '$' : ''}${1 + Math.max(a, b)})`
      }
      const ref = () => [cell(), range(), `'Data'!$${colLetters(int(3))}$${1 + int(10)}`, String(int(9))][int(4)]
      // groups on (graph query), groups on with the full scan, groups off (the value reference)
      const books = [true, true, false].map((groups) => {
        const wb = new Workbook()
        cmd.addSheet(wb, 'Data')
        createEngine(wb, { groups })
        return wb
      })
      ;(books[1].engine as unknown as Record<string, unknown>).formulaCellsReferencing = undefined
      const each = (fn: (wb: Workbook) => void) => books.forEach(fn)
      const values = (wb: Workbook) => wb.sheets.map((s) => [...s.cells].map(([k, c]) => `${k}=${JSON.stringify(c.value)}`).join('|')).join('#')
      each((wb) => {
        const [s0, s1] = wb.sheets
        for (let r = 0; r < ROWS; r++) for (let c = 0; c < 4; c++) cmd.setCellInput(wb, s0.id, r, c, String((r * 7 + c * 3) % 17))
        for (let r = 0; r < 10; r++) for (let c = 0; c < 3; c++) cmd.setCellInput(wb, s1.id, r, c, String(r + c))
      })
      // formula columns E:J, each one formula filled down (a chain in some)
      const formulas: string[] = []
      for (let c = 4; c < 10; c++) formulas.push(rnd() < 0.3 ? `=${colLetters(c)}1+${ref()}` : `=${ref()}+${ref()}`)
      each((wb) => {
        const s0 = wb.sheets[0]
        formulas.forEach((f, i) => {
          const c = 4 + i
          const chain = f.startsWith(`=${colLetters(c)}1+`)
          cmd.setCellInput(wb, s0.id, 0, c, chain ? '=1' : f)
          if (chain) cmd.setCellInput(wb, s0.id, 1, c, f)
          fillDown(wb, s0.id, { start: { row: chain ? 1 : 0, col: c }, end: { row: ROWS - 1, col: c } })
        })
        wb.engine!.rebuild()
      })
      const eng = books[0].engine as unknown as FormulaEngine
      expect(eng.groupCount).toBeGreaterThan(0)
      expect((books[2].engine as unknown as FormulaEngine).groupCount).toBe(0)
      const same = (what: string) => {
        for (const i of [0, 1]) {
          expect(snapshot(books[i]), `${what}: text, book ${i}`).toBe(snapshot(books[2]))
          expect(values(books[i]), `${what}: values, book ${i}`).toBe(values(books[2]))
        }
      }
      same('setup')
      // Moves that cannot make a cycle (a separate known groups-on difference): data within A:D
      // (cells entering the ranges are numbers), or any block into the empty columns M:P (outside
      // every range; moved formulas keep their references).
      for (let step = 0; step < 60; step++) {
        const r = int(ROWS - 4)
        const data = rnd() < 0.5
        const c = data ? int(4) : int(10)
        const w = data ? int(4 - c) : int(2)
        const from = { start: { row: r, col: c }, end: { row: r + int(4), col: c + w } }
        const to = { row: int(ROWS), col: data && rnd() < 0.7 ? int(4 - w) : 12 + int(3) }
        each((wb) => cmd.moveRange(wb, wb.sheets[0].id, from, wb.sheets[0].id, to))
        same(`step ${step}`)
        const u = rnd()
        if (u < 0.3) each((wb) => wb.undo())
        if (u < 0.15) each((wb) => wb.redo())
        same(`step ${step} undo / redo`)
      }
      // the rebuilt engine agrees with the incremental one
      const before = values(books[0])
      books[0].engine!.rebuild()
      expect(values(books[0])).toBe(before)
    } finally {
      engineFlags.groupMin = min
      engineFlags.groups = on
    }
  })
})

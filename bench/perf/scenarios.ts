/**
 * Reproducible benchmark workbooks (no randomness: every value is a function of its position).
 *
 *  perf:  A:P numbers, Q = A+B, R = Q*2, S = SUM(A:D) (same row), T = running total of Q
 *         (T1 = Q1, Tn = T(n-1) + Qn) — the shape from the perf review (rows x 4 formulas).
 *  mixed: A:P numbers, Q = SUM(A:P), R = running total of Q, S = VLOOKUP(A, Lookup!A:B, 2, FALSE)
 *         into a 1000-row table, T = SUMIF(Lookup!A, "<"&B, Lookup!B) copied down, plus a
 *         column-totals row (SUM of each column) under the data. Sheet "Lookup" holds the table.
 */
import type { Workbook } from '../../src/core/model/workbook'
import type { Core } from './core'

export type ScenarioName = 'perf' | 'mixed'

export interface Built {
  wb: Workbook
  /** Data sheet id. */
  sid: string
  /** Lookup sheet id (mixed only). */
  lookupId?: string
  rows: number
}

const num = (r: number, c: number) => (r * 7 + c) % 1000

export function buildPerf(core: Core, rows: number): Built {
  const wb = new core.Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < 16; c++) wb.setCell(s.id, r, c, { value: num(r, c) })
      const n = r + 1
      wb.setCell(s.id, r, 16, { value: null, formula: `A${n}+B${n}` })
      wb.setCell(s.id, r, 17, { value: null, formula: `Q${n}*2` })
      wb.setCell(s.id, r, 18, { value: null, formula: `SUM(A${n}:D${n})` })
      wb.setCell(s.id, r, 19, { value: null, formula: r === 0 ? 'Q1' : `T${r}+Q${n}` })
    }
  })
  return { wb, sid: s.id, rows }
}

export const LOOKUP_ROWS = 1000

export function buildMixed(core: Core, rows: number): Built {
  const wb = new core.Workbook()
  const s = wb.sheets[0]
  let lookupId = ''
  wb.withoutHistory(() => {
    const lk = core.cmd.addSheet(wb, 'Lookup')
    lookupId = lk.id
    for (let r = 0; r < LOOKUP_ROWS; r++) {
      wb.setCell(lk.id, r, 0, { value: r })
      wb.setCell(lk.id, r, 1, { value: (r * 37) % 500 + 0.5 })
    }
    const L = `Lookup!$A$1:$B$${LOOKUP_ROWS}`
    const LA = `Lookup!$A$1:$A$${LOOKUP_ROWS}`
    const LB = `Lookup!$B$1:$B$${LOOKUP_ROWS}`
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < 16; c++) wb.setCell(s.id, r, c, { value: num(r, c) })
      const n = r + 1
      wb.setCell(s.id, r, 16, { value: null, formula: `SUM(A${n}:P${n})` })
      wb.setCell(s.id, r, 17, { value: null, formula: r === 0 ? 'Q1' : `R${r}+Q${n}` })
      wb.setCell(s.id, r, 18, { value: null, formula: `VLOOKUP(A${n},${L},2,FALSE)` })
      wb.setCell(s.id, r, 19, { value: null, formula: `SUMIF(${LA},"<"&B${n},${LB})` })
    }
    // Column totals under the data.
    for (let c = 0; c < 20; c++) {
      const col = String.fromCharCode(65 + c)
      wb.setCell(s.id, rows, c, { value: null, formula: `SUM(${col}1:${col}${rows})` })
    }
  })
  return { wb, sid: s.id, lookupId, rows }
}

export function build(core: Core, name: ScenarioName, rows: number): Built {
  return name === 'perf' ? buildPerf(core, rows) : buildMixed(core, rows)
}

/**
 * Mutation self-tests for the differential harness: each test injects one realistic live-core bug
 * (test-only wrappers around the live command / engine methods; nothing in src/core is changed)
 * and asserts the lockstep comparison KILLS it — a mismatch, not a pass and not an incomplete
 * sequence — both on a clean sequence and after earlier known-reference-bug hits (the prefix
 * A1=SORT(E7:H8), whose excused spill used to make later differences resync away), and after a
 * prefix that also pastes excused values into literal cells (excused provenance).
 *
 * These are the bugs a Sol reviewer found the old harness let through. Keep them all killed.
 */
import { describe, expect, it } from 'vitest'
import { isMismatch, runLockstep } from './harness'
import { LIVE, REF, type Impl, type WB } from './impl'
import type { Op } from './ops'

const MAX_COLS = 16_384
type Engine = Record<string, unknown> & { rangeCache: Record<string, unknown> }

/** A live implementation with patched commands and / or a patched engine (per workbook). */
function mutant(cmd: Partial<Record<keyof Impl['cmd'], (orig: (...a: never[]) => unknown) => (...a: never[]) => unknown>>, engine?: (e: Engine, wb: WB) => void): Impl {
  const patched: Record<string, unknown> = { ...LIVE.cmd }
  for (const [k, wrap] of Object.entries(cmd)) patched[k] = wrap!((LIVE.cmd as unknown as Record<string, (...a: never[]) => unknown>)[k])
  return {
    ...LIVE,
    cmd: patched as unknown as Impl['cmd'],
    createEngine: ((wb: WB) => {
      const e = LIVE.createEngine(wb)
      engine?.(e as unknown as Engine, wb)
      return e
    }) as Impl['createEngine']
  }
}

const sheetOf = (wb: WB, id: string) => wb.sheets.find((s) => s.id === id)!
/** Overwrite a stored cell value behind the engine's back (a corrupted / stale result). */
const poke = (wb: WB, sheetId: string, row: number, col: number, v: unknown) => {
  const cells = sheetOf(wb, sheetId).cells as unknown as { writeValue: (k: number, v: unknown) => void }
  cells.writeValue(row * MAX_COLS + col, v as never)
}
const set = (r: number, c: number, v: string): Op => ({ k: 'set', s: 0, r, c, v })

interface Mutation {
  name: string
  impl: Impl
  /** The scenario that exercises it (cells in J:Q, rows 10+, away from the prefixes). */
  ops: Op[]
}

const MUTATIONS: Mutation[] = [
  {
    name: 'insert row: formula text off by one',
    impl: mutant({
      insertRows: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId] = a as unknown as [WB, string]
        const sheet = sheetOf(wb, sheetId)
        const c = sheet.getCell(12, 10)
        if (c?.formula) wb.withoutHistory(() => wb.setCell(sheetId, 12, 10, { formula: c.formula!.replace(/(\d+)/, (m) => String(Number(m) + 1)), value: c.value }))
        return out
      }
    }),
    ops: [set(9, 9, '4'), set(10, 9, '6'), set(11, 10, '=J10+J11'), { k: 'ins', s: 0, axis: 'row', at: 5, n: 1 }]
  },
  {
    name: 'stale value after a delete',
    impl: mutant({
      deleteRows: (orig) => (...a: never[]) => {
        const [wb, sheetId] = a as unknown as [WB, string]
        const before = sheetOf(wb, sheetId).getValue(14, 10)
        const out = orig(...a)
        poke(wb, sheetId, 13, 10, before)
        return out
      }
    }),
    ops: [set(9, 9, '1'), set(10, 9, '2'), set(11, 9, '3'), set(14, 10, '=SUM(J10:J12)'), { k: 'del', s: 0, axis: 'row', at: 10, n: 1 }]
  },
  {
    name: 'missing dependent recalc',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const [wb, sheetId, row, col] = a as unknown as [WB, string, number, number]
        const before = sheetOf(wb, sheetId).getValue(10, 11)
        const out = orig(...a)
        if (row === 10 && col === 10) poke(wb, sheetId, 10, 11, before)
        return out
      }
    }),
    ops: [set(10, 10, '3'), set(10, 11, '=K11*2'), set(10, 10, '5')]
  },
  {
    name: 'wrong spill owner',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row, col] = a as unknown as [WB, string, number, number]
        if (row === 11 && col === 9) {
          // live hands the contested cell L12 to the newly entered anchor J12 (L11's spill keeps it)
          const c = sheetOf(wb, sheetId).getCell(11, 11)
          if (c?.spillParent) c.spillParent = { row: 11, col: 9 }
        }
        return out
      }
    }),
    ops: [set(10, 11, '=SEQUENCE(3)'), set(11, 9, '=SEQUENCE(1,3)')]
  },
  {
    name: 'unrelated literal changed to 777',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row] = a as unknown as [WB, string, number]
        if (row === 12) poke(wb, sheetId, 10, 14, 777)
        return out
      }
    }),
    ops: [set(10, 14, '5'), set(12, 9, '=1+1')]
  },
  {
    name: 'SUMIF cache invalidation disabled',
    impl: mutant({}, (e) => {
      e.rangeCache.invalidate = () => {}
    }),
    ops: [...Array.from({ length: 40 }, (_, i) => set(9 + i, 9, String(i % 7))), set(9, 10, '=SUMIF(J10:J49,">3")'), set(12, 9, '30')]
  },
  {
    name: 'criteria index: numeric tolerance 0',
    impl: mutant({}, (e, wb) => {
      const orig = (e.criteriaCandidates as (...a: unknown[]) => ArrayLike<number>).bind(e)
      e.criteriaCandidates = (area: { sheetId: string; r1: number; c1: number }, rows: number, cols: number, key: { kind: string; n?: number }) => {
        const out = orig(area, rows, cols, key)
        if (key.kind !== 'num') return out
        return Array.from(out).filter((p) => sheetOf(wb, area.sheetId).getValue(area.r1 + Math.floor(p / cols), area.c1 + (p % cols)) === key.n)
      }
    }),
    ops: [...Array.from({ length: 40 }, (_, i) => set(9 + i, 9, String(i))), set(20, 9, '=0.1+0.2'), set(9, 10, '=COUNTIF(J10:J49,0.3)')]
  },
  {
    name: 'criteria memo key collision',
    impl: mutant({}, (e) => {
      const orig = (e.memoResult as (...a: unknown[]) => unknown).bind(e)
      e.memoResult = (areas: unknown, k: string, compute: unknown) => orig(areas, k.replace(/[0-9]/g, ''), compute)
    }),
    ops: [...Array.from({ length: 40 }, (_, i) => set(9 + i, 9, String(i % 9))), set(9, 10, '=SUMIF(J10:J49,">5")'), set(10, 10, '=SUMIF(J10:J49,">3")')]
  },
  {
    name: 'SUM(J:J) corrupted to 987654 (open-ended class)',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row, col] = a as unknown as [WB, string, number, number]
        if (row === 9 && col === 11) poke(wb, sheetId, 9, 11, 987654)
        return out
      }
    }),
    ops: [set(9, 9, '1'), set(10, 9, '2'), set(9, 11, '=SUM(J:J)')]
  },
  {
    name: 'SUM(J10:J99) corrupted (explicit-range clipping class)',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row, col] = a as unknown as [WB, string, number, number]
        if (row === 9 && col === 11) poke(wb, sheetId, 9, 11, 42)
        return out
      }
    }),
    ops: [set(9, 9, '1'), set(10, 9, '2'), set(9, 11, '=SUM(J10:J99)')]
  },
  {
    name: 'unrelated INDIRECT("J"&10) corrupted',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row, col] = a as unknown as [WB, string, number, number]
        if (row === 11 && col === 11) poke(wb, sheetId, 11, 11, 13)
        return out
      }
    }),
    ops: [set(9, 9, '7'), set(11, 11, '=INDIRECT("J"&10)')]
  },
  {
    // Downstream of the prefix's excused spill A1:D2: excused by closure only if live holds the
    // corrected result there.
    name: 'corrupted reader of an excused spill',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row] = a as unknown as [WB, string, number]
        if (row === 30) poke(wb, sheetId, 19, 10, 99)
        return out
      }
    }),
    ops: [set(19, 10, '=SUM(A1:D2)+COUNT(A1:D2)'), set(30, 9, '1')]
  },
  {
    // Downstream of literal copies of excused values (provenance): resync only with the corrected result.
    name: 'corrupted reader of pasted excused values',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row] = a as unknown as [WB, string, number]
        if (row === 30) poke(wb, sheetId, 26, 0, 99)
        return out
      }
    }),
    ops: [set(26, 0, '=SUM(A21:D22)+COUNT(A21:D22)'), set(30, 9, '1')]
  },
  {
    name: 'whole formula cell deleted',
    impl: mutant({
      setCellInput: (orig) => (...a: never[]) => {
        const out = orig(...a)
        const [wb, sheetId, row] = a as unknown as [WB, string, number]
        if (row === 13) wb.withoutHistory(() => wb.setCell(sheetId, 12, 12, undefined))
        return out
      }
    }),
    ops: [set(9, 9, '7'), set(12, 12, '=J10*3'), set(13, 9, '1')]
  }
]

const PREFIXES: [string, Op[]][] = [
  ['clean', []],
  ['after A1=SORT(E7:H8)', [set(0, 0, '=SORT(E7:H8)')]],
  // Excused spill values pasted into literal cells (excused provenance, resync path).
  ['after pasting excused values', [set(0, 0, '=SORT(E7:H8)'), { k: 'copy', s: 0, a: [0, 0, 1, 3], ts: -1, d: [20, 0, 20, 0], mode: 'values' }, set(25, 0, '=SUM(A21:D22)')]]
]

describe('harness mutation self-tests: every injected live bug is killed', () => {
  it('the prefixes themselves pass (and hit known bugs)', () => {
    for (const [name, pre] of PREFIXES) {
      const r = runLockstep(pre)
      expect(r.ok, name).toBe(true)
      if (pre.length) expect(r.ok && r.knownBugs.length > 0, name).toBe(true)
    }
  })
  it('each scenario passes with the real live core', () => {
    for (const m of MUTATIONS) for (const [name, pre] of PREFIXES) expect(runLockstep([...pre, ...m.ops]).ok, `${m.name} / ${name}`).toBe(true)
  })
  for (const m of MUTATIONS)
    for (const [name, pre] of PREFIXES)
      it(`kills: ${m.name} (${name})`, () => {
        const r = runLockstep([...pre, ...m.ops], { sides: [REF, m.impl] })
        expect(isMismatch(r), JSON.stringify(r).slice(0, 400)).toBe(true)
      })
})

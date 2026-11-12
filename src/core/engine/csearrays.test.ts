/**
 * Legacy (CSE) array formulas across band edits and their undo (Safety-net triage A). Every cell
 * of the array holds the formula and the arrayRange, as the xlsx importer creates them.
 *
 * 2026-11-11: band edits now move arrayRange with its cells, as Excel does (CellMap.syncArrayRanges),
 * and an insert strictly inside an array or a delete of part of it is refused. The frozen v1 core
 * keeps arrayRange positional, so v1 parity (expectSameBehaviour) no longer holds after a band edit
 * across an array; these tests assert the Excel-correct state directly instead: the range shifted
 * with its members, values recalculated, an engine rebuild agreeing with the incremental state,
 * and undo / redo restoring every state exactly. The first test (deleting the whole array) still
 * matches v1 and keeps its parity check.
 */
import { describe, expect, it } from 'vitest'
import { expectSameBehaviour } from '../__diff__/harness'
import { applyOp, newSide } from '../__diff__/apply'
import { LIVE } from '../__diff__/impl'
import type { Op } from '../__diff__/ops'
import { formatRange } from '../model/address'

type Side = ReturnType<typeof newSide>

/** Every cell of the first sheet: formula, value, array range (A1 text). */
function state(side: Side): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  for (const [k, c] of side.wb.sheets[0].cells) out[k] = { f: c.formula, v: c.value, ar: c.arrayRange ? formatRange(c.arrayRange) : undefined }
  return out
}

/** The members of the arrays on the first sheet: "row,col" → arrayRange, formula. */
function members(side: Side): Record<string, string> {
  const out: Record<string, string> = {}
  for (const [k, c] of side.wb.sheets[0].cells) if (c.arrayRange) out[`${Math.floor(k / 16384)},${k % 16384}`] = `${formatRange(c.arrayRange)} ${c.formula}`
  return out
}

const val = (side: Side, row: number, col: number) => side.wb.sheets[0].getValue(row, col)

/** Runs `ops`, each expected to succeed; after every op a rebuild must agree with the incremental state. */
function run(ops: Op[]): { side: Side; states: Record<string, unknown>[] } {
  const side = newSide(LIVE)
  const states: Record<string, unknown>[] = []
  ops.forEach((op, i) => {
    expect(applyOp(side, op), `step ${i} (${op.k})`).toBe('ok')
    const now = state(side)
    side.wb.engine!.rebuild()
    expect(state(side), `step ${i} (${op.k}): rebuild`).toEqual(now)
    states.push(now)
  })
  return { side, states }
}

describe('CSE arrays across insert / delete / undo', () => {
  it('deleting the array columns and undoing restores the member text exactly', () => {
    expectSameBehaviour([
      { k: 'cse', s: 0, a: [7, 3, 8, 3], f: 'D1:D2*2' },
      { k: 'del', s: 0, axis: 'col', at: 3, n: 2 },
      { k: 'undo' },
      { k: 'set', s: 0, r: 0, c: 3, v: '5' },
      { k: 'redo' }
    ] as never)
  })

  it('undoing a row delete that shrank the referenced range restores it in every member', () => {
    const { side, states } = run([
      { k: 'cse', s: 0, a: [4, 2, 5, 2], f: 'C1:C2*2' },
      { k: 'del', s: 0, axis: 'row', at: 1, n: 1 },
      { k: 'undo' },
      { k: 'set', s: 0, r: 1, c: 2, v: '4' },
      { k: 'redo' },
      { k: 'undo' }
    ] as Op[])
    // the delete above moves the array up a row and shrinks its reference
    expect(states[1]).not.toEqual(states[0])
    expect(Object.values(states[1]).map((c) => (c as { ar?: string }).ar)).toEqual(['C4:C5', 'C4:C5'])
    // undo gives back exactly the state before the delete, in every member
    expect(states[2]).toEqual(states[0])
    // C2 = 4 recalculates the array (C6 = C2 * 2); redo has nothing to redo after the edit
    expect(states[3]['81922']).toMatchObject({ f: 'C1:C2*2', v: 8, ar: 'C5:C6' })
    expect(states[4]).toEqual(states[3])
    expect(states[5]).toEqual(states[0])
    expect(members(side)).toEqual({ '4,2': 'C5:C6 C1:C2*2', '5,2': 'C5:C6 C1:C2*2' })
  })

  it('an insert above a moved array moves it again; its anchor stays at the top-left', () => {
    // Before arrayRange moved with band edits, this delete + insert put a member onto the stale
    // range's top-left (it became the anchor). Now the range follows its cells every time.
    const { side, states } = run([
      { k: 'cse', s: 0, a: [12, 1, 13, 1], f: 'B1:B2*2' },
      { k: 'del', s: 0, axis: 'row', at: 9, n: 2 },
      { k: 'ins', s: 0, axis: 'row', at: 3, n: 1 },
      { k: 'set', s: 0, r: 0, c: 1, v: '3' },
      { k: 'undo' },
      { k: 'undo' }
    ] as Op[])
    expect(Object.values(states[1]).map((c) => (c as { ar?: string }).ar)).toEqual(['B11:B12', 'B11:B12'])
    // after the insert the array is B12:B13 and reads B1:B2 (above the insert, unchanged)
    expect(Object.values(states[2]).map((c) => (c as { ar?: string }).ar)).toEqual(['B12:B13', 'B12:B13'])
    // B1 = 3 recalculates the array: B12 = B1 * 2, B13 = B2 * 2
    expect(states[3]['180225']).toMatchObject({ f: 'B1:B2*2', v: 6, ar: 'B12:B13' })
    expect(states[3]['196609']).toMatchObject({ f: 'B1:B2*2', v: 0, ar: 'B12:B13' })
    expect(states[4]).toEqual(states[2])
    expect(states[5]).toEqual(states[1])
    expect(members(side)).toEqual({ '10,1': 'B11:B12 B1:B2*2', '11,1': 'B11:B12 B1:B2*2' })
    expect(val(side, 10, 1)).toBe(0)
  })

  it('an insert strictly inside the array is refused with no state change; at its edges it moves or keeps it', () => {
    const { side } = run([
      { k: 'cse', s: 0, a: [12, 1, 13, 1], f: 'B1:B2*2' },
      { k: 'del', s: 0, axis: 'row', at: 9, n: 2 }
    ] as Op[])
    const before = state(side)
    const label = side.wb.undoLabel
    expect(applyOp(side, { k: 'ins', s: 0, axis: 'row', at: 11, n: 1 } as Op)).toBe("err: You can't change part of an array.")
    expect(state(side)).toEqual(before)
    expect(side.wb.undoLabel).toBe(label)
    // at the top edge: the whole array moves down
    expect(applyOp(side, { k: 'ins', s: 0, axis: 'row', at: 10, n: 1 } as Op)).toBe('ok')
    expect(members(side)).toEqual({ '11,1': 'B12:B13 B1:B2*2', '12,1': 'B12:B13 B1:B2*2' })
    // just below the bottom edge: unchanged
    expect(applyOp(side, { k: 'ins', s: 0, axis: 'row', at: 13, n: 1 } as Op)).toBe('ok')
    expect(members(side)).toEqual({ '11,1': 'B12:B13 B1:B2*2', '12,1': 'B12:B13 B1:B2*2' })
    side.wb.undo()
    side.wb.undo()
    expect(state(side)).toEqual(before)
  })

  it('the array recalculates after an insert column + undo', () => {
    const { side, states } = run([
      { k: 'cse', s: 0, a: [5, 1, 6, 1], f: 'B1:B2*2' },
      { k: 'ins', s: 0, axis: 'col', at: 1, n: 2 },
      { k: 'undo' },
      { k: 'set', s: 0, r: 0, c: 1, v: '1e3' },
      { k: 'set', s: 0, r: 1, c: 1, v: '7' }
    ] as Op[])
    // the insert moves the array and its precedents two columns right
    expect(Object.values(states[1]).map((c) => (c as { f?: string; ar?: string }).ar)).toEqual(['D6:D7', 'D6:D7'])
    expect(Object.values(states[1]).map((c) => (c as { f?: string }).f)).toEqual(['D1:D2*2', 'D1:D2*2'])
    expect(states[2]).toEqual(states[0])
    expect(members(side)).toEqual({ '5,1': 'B6:B7 B1:B2*2', '6,1': 'B6:B7 B1:B2*2' })
    expect(val(side, 5, 1)).toBe(2000)
    expect(val(side, 6, 1)).toBe(14)
  })
})

describe('a formula of its own inside an array box (seed 134)', () => {
  it('keeps its own value when the anchor recalculates, as a rebuild computes it', () => {
    const side = newSide(LIVE)
    applyOp(side, { k: 'cse', s: 0, a: [5, 5, 6, 5], f: 'F1:F2*2' } as Op)
    const wb = side.wb
    const id = wb.sheets[0].id
    // F7 is no longer a member (commands refuse this edit now; a file or another path may not)
    wb.transact('Edit', () => wb.setCell(id, 6, 5, { value: null, formula: 'LEN(COLUMN())' }))
    expect(val(side, 6, 5)).toBe(1)
    // the anchor recalculates: F7 keeps its own result
    applyOp(side, { k: 'set', s: 0, r: 0, c: 5, v: '4' } as Op)
    expect(val(side, 5, 5)).toBe(8)
    expect(val(side, 6, 5)).toBe(1)
    const st = state(side)
    wb.engine!.rebuild()
    expect(state(side)).toEqual(st)
  })
})

describe('a rebuild evaluates readers of CSE members after the array (long diff tier triage)', () => {
  // writeArray did not re-run readers of member cells it newly covered (writeSpill does), so a
  // rebuild (file open, band-edit fallback) that ordered a reader before the anchor kept the
  // reader's pre-write value. Seeds 102704, 104901 (incremental state != rebuild).
  it('readers above and beside the array get the members, whatever the cell order', async () => {
    const { Workbook } = await import('../model/workbook')
    const { createEngine } = await import('.')
    const wb = new Workbook()
    const s = wb.sheets[0]
    const ar = { start: { row: 7, col: 0 }, end: { row: 8, col: 0 } }
    wb.withoutHistory(() => {
      wb.setCell(s.id, 0, 1, { value: 1 })
      wb.setCell(s.id, 1, 1, { value: 2 })
      wb.setCell(s.id, 0, 2, { value: null, formula: 'A9*10' }) // C1, before the anchor in row order
      wb.setCell(s.id, 8, 2, { value: null, formula: 'ISBLANK(A9)' }) // C9, beside the last member
      wb.setCell(s.id, 9, 2, { value: null, formula: 'A9&"x"' })
      for (const r of [7, 8]) wb.setCell(s.id, r, 0, { value: null, formula: 'B1:B2*2', arrayRange: ar })
    })
    createEngine(wb)
    expect([s.getValue(7, 0), s.getValue(8, 0)]).toEqual([2, 4])
    expect(s.getValue(0, 2)).toBe(40)
    expect(s.getValue(8, 2)).toBe(false)
    expect(s.getValue(9, 2)).toBe('4x')
  })
})

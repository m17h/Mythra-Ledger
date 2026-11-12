/**
 * Workbook.permuteRows on typed slots: the result, undo and redo must equal per-cell setCell of
 * toCellData(moved cell) (translated formulas) at every destination, with formula objects kept.
 */
import { describe, expect, it } from 'vitest'
import { Workbook, toCellData, type ChangeSet } from './workbook'
import { cellKey } from './address'
import type { Cell, CellData } from './types'
import { LIVE } from '../__diff__/impl'
import { applyOp, newSide } from '../__diff__/apply'
import type { Op } from '../__diff__/ops'
import { diffSnapshots, snapshot } from '../__diff__/snapshot'
import { OLD } from '../commands/testutil'

const R = 40
const C = 5

/** Deterministic mixed content: numbers, text, '', booleans, NaN, errors, styles, formulas, spills, gaps. */
function fill(wb: Workbook, seed: number) {
  const s = wb.sheets[0]
  let x = seed
  const rnd = () => ((x = (x * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff)
  const bold = wb.styles.intern({ font: { bold: true } })
  wb.withoutHistory(() => {
    for (let r = 0; r < R; r++)
      for (let c = 0; c < C; c++) {
        const k = rnd()
        const styleId = rnd() < 0.2 ? bold : undefined
        if (k < 0.15) continue
        else if (k < 0.45) wb.setCell(s.id, r, c, { value: Math.floor(rnd() * 5), styleId })
        else if (k < 0.55) wb.setCell(s.id, r, c, { value: rnd() < 0.5 ? 'a' : 'b', styleId })
        else if (k < 0.6) wb.setCell(s.id, r, c, { value: '', styleId: bold })
        else if (k < 0.65) wb.setCell(s.id, r, c, { value: rnd() < 0.5, styleId })
        else if (k < 0.68) wb.setCell(s.id, r, c, { value: NaN })
        else if (k < 0.72) wb.setCell(s.id, r, c, { value: { type: 'error', code: '#N/A' }, styleId })
        else if (k < 0.75) wb.setCell(s.id, r, c, { value: null, styleId: bold })
        else wb.setCell(s.id, r, c, { value: null, formula: `A${r + 1}+${c}`, styleId })
      }
    // engine-style spill cells (computed, not user data)
    for (let r = 0; r < R; r += 7) s.cells.set(cellKey(r, 4), { value: 9, spillParent: { row: 0, col: 3 } })
  })
  wb.clearHistory()
  return s
}

const translate = (f: string, from: number, to: number) => f.replace(/A(\d+)/, (_, n) => `A${Number(n) + to - from}`)

function dataGrid(wb: Workbook): (CellData | null)[][] {
  const s = wb.sheets[0]
  const out: (CellData | null)[][] = []
  for (let r = 0; r < R; r++) {
    const row: (CellData | null)[] = []
    for (let c = 0; c < C; c++) {
      const cell = s.cells.peek(cellKey(r, c))
      row.push(cell ? JSON.parse(JSON.stringify(toCellData(cell), (_k, v) => (typeof v === 'number' && !Number.isFinite(v) ? String(v) : v))) : null)
    }
    out.push(row)
  }
  return out
}

/** The reference: setCell(toCellData(moved)) at every destination, in row-major order. */
function perCell(wb: Workbook, perm: Int32Array) {
  const s = wb.sheets[0]
  const src: (Cell | undefined)[][] = []
  for (let r = 0; r < R; r++) {
    src.push([])
    for (let c = 0; c < C; c++) src[r].push(s.cells.peek(cellKey(r, c)))
  }
  wb.transact('Sort', () => {
    for (let i = 0; i < R; i++)
      for (let c = 0; c < C; c++) {
        const cell = src[perm[i]][c]
        const d = cell ? toCellData(cell) : undefined
        if (d?.formula !== undefined && perm[i] !== i) d.formula = translate(d.formula, perm[i], i)
        wb.setCell(s.id, i, c, d)
      }
  })
}

const changed = (wb: Workbook) => {
  let keys: number[] = []
  const off = wb.on((cs: ChangeSet) => (keys = [...(cs.cells.get(wb.sheets[0].id) ?? [])]))
  return { keys: () => keys, off }
}

describe('permuteRows on typed slots', () => {
  for (const seed of [1, 2, 3, 4, 5, 6, 7, 8]) {
    it(`matches per-cell setCell, undo and redo (seed ${seed})`, () => {
      const perm = new Int32Array(R).map((_, i) => i)
      let x = seed * 7
      for (let i = R - 1; i > 0; i--) {
        x = (x * 1103515245 + 12345) & 0x7fffffff
        const j = x % (i + 1)
        ;[perm[i], perm[j]] = [perm[j], perm[i]]
      }
      const a = new Workbook()
      const b = new Workbook()
      fill(a, seed)
      fill(b, seed)
      const before = dataGrid(a)
      const ca = changed(a)
      const cb = changed(b)
      a.transact('Sort', () => a.permuteRows(a.sheets[0].id, 0, 0, C - 1, perm, translate))
      perCell(b, perm)
      expect(dataGrid(a)).toEqual(dataGrid(b))
      expect(new Set(ca.keys())).toEqual(new Set(cb.keys()))
      a.undo()
      b.undo()
      expect(dataGrid(a)).toEqual(before)
      expect(ca.keys()).toEqual(cb.keys())
      a.redo()
      b.redo()
      expect(dataGrid(a)).toEqual(dataGrid(b))
      a.undo()
      expect(dataGrid(a)).toEqual(before)
    })
  }

  it('keeps formula cells as their own objects and stamps their new text as current', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    let rev = 3
    const asked: number[] = []
    wb.setFormulaProvider({ revision: () => rev, text: (_s, k, raw) => (asked.push(k), raw) })
    wb.withoutHistory(() => {
      for (let r = 0; r < 10; r++) {
        wb.setCell(s.id, r, 0, { value: 10 - r })
        wb.setCell(s.id, r, 1, { value: null, formula: `A${r + 1}*2+${r}` })
      }
    })
    const obj = s.getCell(9, 1)!
    rev = 4 // stale stamps everywhere: the sort reads (and refreshes) them first
    const perm = Int32Array.from({ length: 10 }, (_, i) => 9 - i)
    wb.transact('Sort', () => wb.permuteRows(s.id, 0, 0, 1, perm, translate))
    expect(s.getCell(0, 1)).toBe(obj)
    expect(obj.formula).toBe('A1*2+9')
    asked.length = 0
    s.cells.peek(cellKey(0, 1))
    expect(asked).toEqual([]) // stamped at the current revision: no replay of older steps
    wb.undo()
    expect(s.getCell(9, 1)).toBe(obj)
    expect(obj.formula).toBe('A10*2+9')
  })

  it('history keeps flags, not the scratch buffers or the moved values', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const n = 50_000
    wb.withoutHistory(() => {
      for (let r = 0; r < n; r++) for (let c = 0; c < 4; c++) wb.setCell(s.id, r, c, { value: n - r + c })
    })
    wb.clearHistory()
    const perm = Int32Array.from({ length: n }, (_, i) => n - 1 - i)
    wb.transact('Sort', () => wb.permuteRows(s.id, 0, 0, 3, perm))
    expect(wb.historySize).toBeLessThan(n * 20)
    expect(s.getValue(0, 0)).toBe(1)
    let objs = 0
    s.cells.forEachObject(() => objs++)
    expect(objs).toBe(0)
  })

  it('rejects a block outside the sheet or a non-permutation before changing anything', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.setCell(s.id, 0, 0, { value: 1 })
    wb.setCell(s.id, 1, 0, { value: 2 })
    expect(() => wb.permuteRows(s.id, 0, 0, 0, Int32Array.from([0, 0]))).toThrow(RangeError)
    expect(() => wb.permuteRows(s.id, -1, 0, 0, Int32Array.from([1, 0]))).toThrow(RangeError)
    expect(s.getValue(0, 0)).toBe(1)
  })
})

/**
 * Shrunk sortParity repros (with the engine). Every step must equal the per-cell reference sort
 * (OLD: setCell of toCellData at every destination) in lockstep, and undo / redo of a sort must
 * give back the state before it and after it. A slot that moves as itself is not copied into
 * history, so these cover what the engine can rewrite in place between the sort and its undo / redo.
 */
describe('permuteRows undo / redo with the engine', () => {
  type Snap = ReturnType<typeof snapshot>
  /** Runs `ops` on the live core and on OLD side by side; they must agree after every step. */
  const run = (ops: Op[]) => {
    const side = newSide(LIVE)
    const ref = newSide(OLD)
    const states: { op: Op; snap: Snap; outcome: string }[] = []
    ops.forEach((op, i) => {
      const outcome = applyOp(side, op)
      expect(outcome === 'ok' || outcome === "err: You can't change part of an array.", `step ${i} (${op.k}): ${outcome}`).toBe(true)
      expect(applyOp(ref, op), `step ${i} (${op.k}), reference`).toBe(outcome)
      const snap = snapshot(side.wb)
      expect(diffSnapshots(snapshot(ref.wb), snap), `step ${i} (${op.k}) against the per-cell sort`).toEqual([])
      states.push({ op, snap, outcome })
    })
    return { side, states }
  }
  /**
   * After each undo / redo, the state equals the one that step returns to, undo side of the history
   * included. The redo side is left out: an undo always leaves a redo available, which the state
   * that step returns to did not have.
   */
  const docDiff = (a: Snap, b: Snap) =>
    diffSnapshots(a, b).filter((d) => !d.startsWith('$.history.canRedo') && !d.startsWith('$.history.redoLabel'))
  /** `notBack`: undo / redo steps where the per-cell sort itself does not return to the earlier state. */
  const roundTrips = (ops: Op[], notBack: number[] = []) => {
    const { side, states } = run(ops)
    // Indexes of the steps whose state is current (done) and of those undone (redo order).
    const done: number[] = []
    const undone: number[] = []
    states.forEach(({ op, snap, outcome }, i) => {
      if (outcome !== 'ok') return // refused: no history step, nothing changed (checked against OLD)
      if (op.k === 'undo') undone.push(done.pop()!)
      else if (op.k === 'redo') done.push(undone.pop()!)
      else {
        done.push(i)
        undone.length = 0
        return
      }
      const back = done[done.length - 1]
      if (back !== undefined && !notBack.includes(i)) expect(docDiff(states[back].snap, snap), `step ${i} (${op.k})`).toEqual([])
    })
    return { side, states }
  }
  const cell = (side: ReturnType<typeof newSide>, a1: string) => side.wb.sheets[0].cells.peek(cellKey(Number(a1.slice(1)) - 1, a1.charCodeAt(0) - 65))

  it('a value sorted into a CSE array is not moved back as the array cell the engine made of it', () => {
    // C9 = 'a' moves into C6 (part of {=C1:C2*2} in C5:C6); the engine writes the array value over it.
    const { side } = roundTrips([
      { k: 'set', s: 0, r: 8, c: 2, v: 'a' },
      { k: 'del', s: 0, axis: 'row', at: 3, n: 1 },
      { k: 'cse', s: 0, a: [4, 2, 5, 2], f: 'C1:C2*2' },
      { k: 'sort', s: 0, a: [5, 2, 7, 4], keys: [{ col: 2, desc: true }] },
      { k: 'undo' }
    ])
    expect(cell(side, 'C8')?.value).toBe('a')
    expect(cell(side, 'C8')?.spillParent).toBeUndefined()
  })

  it('a value set inside a CSE array is redone from history', () => {
    // A set into part of {=B1:B2*2} (B7:B8), which Excel would refuse, then a sort over it. Until
    // the engine fix for Safety-net triage A4 (2026-11-12), the delete + undo left the array
    // without its anchor node, so B8 = 4 stayed unconverted; the anchor now recalculates and
    // writes the array value over it at once, as v1 does. The undo / redo round trips must still hold.
    // Since band edits move arrayRange (2026-11-11), the sort over the whole array would move its
    // rows and is refused, as in Excel (v1 sorts it: no longer compared with v1 here). Since
    // 2026-11-12 the set into part of the array is refused too (Excel); the undo then takes back
    // the array itself, and the redo makes it again.
    const ops: Op[] = [
      { k: 'cse', s: 0, a: [6, 1, 7, 1], f: 'B1:B2*2' },
      { k: 'del', s: 0, axis: 'col', at: 0, n: 1 },
      { k: 'undo' },
      { k: 'set', s: 0, r: 7, c: 1, v: '4' },
      { k: 'sort', s: 0, a: [0, 0, 8, 2], keys: [{ col: 1, desc: true }] },
      { k: 'undo' },
      { k: 'redo' }
    ]
    const { side, states } = roundTrips(ops, [5])
    expect(states[3].outcome).toBe("err: You can't change part of an array.")
    expect(states[3].snap.sheets[0].cells.B8).toMatchObject({ v: 0, f: 'B1:B2*2' })
    expect(states[4].outcome).toBe("err: You can't change part of an array.")
    expect(states[5].snap.sheets[0].cells.B8).toBeUndefined()
    expect(states[6].snap.sheets[0].cells.B8).toMatchObject({ v: 0, f: 'B1:B2*2' })
    expect(cell(side, 'B7')?.formula).toBe('B1:B2*2')
    expect(cell(side, 'B7')?.arrayRange).toEqual({ start: { row: 6, col: 1 }, end: { row: 7, col: 1 } })
    expect(cell(side, 'B1')).toBeUndefined()
  })

  it('undo restoring a formula over a moved formula of the same text keeps its value', () => {
    // E9 = IF(B9>5,B9,0) is restored over the moved E7 formula, which redo translated to the same
    // text: setCell's undo keeps the cached value (compared before the moved formula gets its old text back).
    const { side } = roundTrips([
      { k: 'set', s: 0, r: 7, c: 1, v: '17' },
      { k: 'cse', s: 0, a: [8, 3, 9, 3], f: 'D1:D2*2' },
      { k: 'set', s: 0, r: 0, c: 4, v: '=IF(B1>5,B1,0)' },
      { k: 'fill', s: 0, a: [0, 4, 10, 4], dir: 'down' },
      { k: 'ins', s: 0, axis: 'row', at: 2, n: 2 },
      { k: 'sort', s: 0, a: [1, 0, 10, 3], keys: [{ col: 3, desc: true }] },
      { k: 'set', s: 0, r: 9, c: 4, v: '=5' },
      { k: 'lineFmt', s: 0, axis: 'col', i: 4, p: 0 },
      { k: 'restore', s: 0, a: [5, 4, 7, 4], how: 'clearFormats' },
      { k: 'sort', s: 0, a: [5, 2, 11, 5], keys: [{ col: 4, desc: true }] },
      { k: 'undo' }
    ])
    expect(cell(side, 'E9')?.formula).toBe('IF(B9>5,B9,0)')
    expect(cell(side, 'E9')?.value).toBe(0)
  })

  it('style-only and empty-text cells are kept as data, not moved as themselves', () => {
    // A later spill may cover them in place; they must come back from history unchanged.
    const wb = new Workbook()
    const s = wb.sheets[0]
    const bold = wb.styles.intern({ font: { bold: true } })
    wb.setCell(s.id, 0, 0, { value: null, styleId: bold })
    wb.setCell(s.id, 1, 0, { value: '' })
    wb.setCell(s.id, 2, 0, { value: 3 })
    wb.transact('Sort', () => wb.permuteRows(s.id, 0, 0, 0, Int32Array.from([2, 0, 1])))
    // overwrite the moved slots in place, as a spill would
    for (const r of [1, 2]) {
      const c = s.cells.get(cellKey(r, 0))!
      c.value = 99
      c.spillParent = { row: 9, col: 9 }
    }
    wb.undo()
    expect(toCellData(s.cells.peek(cellKey(0, 0))!)).toEqual({ value: null, styleId: bold })
    expect(toCellData(s.cells.peek(cellKey(1, 0))!)).toEqual({ value: '' })
    expect(s.getValue(2, 0)).toBe(3)
  })
})

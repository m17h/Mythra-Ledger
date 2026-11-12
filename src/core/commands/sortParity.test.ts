/**
 * Lockstep parity of the permutation sort (Workbook.permuteRows) against the previous per-cell
 * sort (setCell of toCellData for every destination), both on the live core: random op sequences
 * from the differential generator, with extra sorts, undo and redo mixed in.
 */
import { describe, expect, it } from 'vitest'
import { LIVE } from '../__diff__/impl'
import { applyOp, newSide } from '../__diff__/apply'
import { generate, rng, type Op } from '../__diff__/ops'
import { diffSnapshots, snapshot } from '../__diff__/snapshot'
import { OLD } from './testutil'

function withSorts(seed: number): Op[] {
  const base = generate(seed, { steps: 30 })
  const rand = rng(seed * 7919 + 1)
  const out: Op[] = []
  for (const op of base) {
    out.push(op)
    if (rand() < 0.35) {
      const r1 = Math.floor(rand() * 8), c1 = Math.floor(rand() * 5)
      const a: [number, number, number, number] = [r1, c1, r1 + 2 + Math.floor(rand() * 10), c1 + Math.floor(rand() * 4)]
      out.push({ k: 'sort', s: 0, a, keys: [{ col: c1 + Math.floor(rand() * (a[3] - c1 + 1)), ...(rand() < 0.5 ? { desc: true } : {}) }], ...(rand() < 0.3 ? { header: true } : {}) })
      if (rand() < 0.3) out.push({ k: 'undo' } as Op)
      if (rand() < 0.2) out.push({ k: 'redo' } as Op)
    }
  }
  return out
}

describe('permutation sort matches the per-cell sort', () => {
  for (let batch = 0; batch < Number(process.env.SORT_PARITY_BATCHES ?? 4); batch++) {
    it(`seeds ${batch * 50 + 1}..${batch * 50 + 50}`, () => {
      for (let seed = batch * 50 + 1; seed <= batch * 50 + 50; seed++) {
        const ops = withSorts(seed)
        const a = newSide(OLD)
        const b = newSide(LIVE)
        ops.forEach((op, i) => {
          applyOp(a, op)
          applyOp(b, op)
          const d = diffSnapshots(snapshot(a.wb), snapshot(b.wb))
          if (d.length) expect.fail(`seed ${seed} step ${i} (${JSON.stringify(op)}):\n${d.join('\n')}`)
        })
      }
    })
  }
})

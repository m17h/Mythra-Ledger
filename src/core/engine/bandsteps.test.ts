/** Regressions of the id-keyed band steps (DIFF_LONG seeds). */
import { it } from 'vitest'
import { expectSameBehaviour } from '../__diff__/harness'

const cases: Record<string, unknown[]> = {
  // cut/paste without a rebuild: undo restores a #REF! made by the cut
  s211: [
    { k: 'set', s: 0, r: 8, c: 5, v: '=ROUND($D6,1)' },
    { k: 'move', s: 0, a: [8, 2, 9, 3], ts: -1, r: 5, c: 2 },
    { k: 'undo' }
  ],
  s105786: [
    { k: 'set', s: 0, r: 0, c: 3, v: '=2.58>=F4' },
    { k: 'set', s: 0, r: 1, c: 5, v: '=SEQUENCE(3,1)' },
    { k: 'del', s: 0, axis: 'row', at: 1, n: 1 }
  ],
  s106483: [
    { k: 'set', s: 1, r: 5, c: 8, v: 'x y' },
    { k: 'set', s: 0, r: 5, c: 6, v: '=TRANSPOSE(B4:B6)' },
    { k: 'del', s: 3, axis: 'row', at: 3, n: 1 }
  ],
  s105555: [
    { k: 'set', s: 0, r: 2, c: 8, v: '=SUMIF(I$7:$J8,$I$6,$H7:J10)' },
    { k: 'set', s: 0, r: 5, c: 8, v: '=SEQUENCE(3)' },
    { k: 'ins', s: 0, axis: 'row', at: 5, n: 1 },
    { k: 'set', s: 0, r: 10, c: 6, v: '=SUM($G$8:I10)' },
    { k: 'del', s: 0, axis: 'row', at: 1, n: 1 },
    { k: 'del', s: 0, axis: 'row', at: 5, n: 1 }
  ],
  s105112: [
    { k: 'set', s: 0, r: 6, c: 1, v: '=SUM(C$7:F10,14)' },
    { k: 'fmt', s: 0, a: [10, 3, 10, 5], p: 2 },
    { k: 'ins', s: 0, axis: 'row', at: 8, n: 2 },
    { k: 'set', s: 0, r: 11, c: 4, v: '12' },
    { k: 'del', s: 2, axis: 'row', at: 3, n: 2 },
    { k: 'del', s: 3, axis: 'row', at: 9, n: 3 },
    { k: 'renameSheet', s: 1, name: 'Data 2024' },
    { k: 'undo' },
    { k: 'undo' }
  ]
}
for (const [name, ops] of Object.entries(cases)) it(name, () => expectSameBehaviour(ops as never))

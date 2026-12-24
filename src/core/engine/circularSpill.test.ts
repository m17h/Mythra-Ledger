/** Circular references through the spill of a result: when the circle is broken, the result comes back whole. */
import { describe, expect, it } from 'vitest'
import * as core from '../commands'
import { Workbook } from '../model/workbook'
import { createEngine } from './index'

const TOTAL = '=SUM(OFFSET(H9,0,0,2,3))/UNIQUE(I:J)', SORT = '=SORT(D3:F6)'
const DATA = { full: [['3', 'c', '30'], ['1', 'a', '10'], ['4', 'd', '40'], ['2', 'b', '20']], gap: [['3', 'c', '30'], ['1', 'a', '10']], none: [] as string[][] }

describe('circular references through a spilled result', () => {
  for (const data of ['full', 'gap', 'none'] as const) for (const sortFirst of [true, false]) {
    it(`${data === 'none' ? 'no data' : `${data} data`}, ${sortFirst ? 'the spilled result' : 'its reader'} first`, () => {
      const wb = new Workbook()
      createEngine(wb)
      const s = wb.sheets[0], type = (r: number, c: number, t: string) => core.setCellInput(wb, s.id, r, c, t)
      const shown = () => Array.from({ length: 10 }, (_, i) => Array.from({ length: 9 }, (_, j) => s.getValue(2 + i, 2 + j)))
      /** What is shown is what a full calculation would show. */
      const settled = () => { const before = shown(); wb.engine!.rebuild(); expect(before).toEqual(shown()); return before }
      if (DATA[data].length) core.setRangeInputs(wb, s.id, { row: 2, col: 3 }, DATA[data])
      if (sortFirst) type(7, 7, SORT)
      type(4, 2, TOTAL)
      if (!sortFirst) type(7, 7, SORT)
      type(4, 2, '7')
      const free = settled()
      if (data === 'full') expect(free.slice(5, 9).map((r) => r.slice(5, 8))).toEqual([[1, 'a', 10], [2, 'b', 20], [3, 'c', 30], [4, 'd', 40]])
      // And again after undo, with the formula taken away, and with the other side of the circle changed.
      wb.undo(); wb.redo()
      expect(settled()).toEqual(free)
      wb.undo()
      core.clearRange(wb, s.id, { start: { row: 4, col: 2 }, end: { row: 4, col: 2 } }, 'contents')
      settled()
      wb.undo()
      type(7, 7, '5')
      settled()
    })
  }
})

import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { Workbook } from '../model'
import { formatAddress } from '../model/address'
import { createEngine } from './index'

/**
 * A deleted line that comes back with undo brings formulas whose ranges begin on it. Cells typed
 * into those ranges afterwards must reach them. (They did not for the first row: the formula kept
 * its old value.)
 */
describe('formulas on lines brought back by undo follow later edits', () => {
  for (const axis of ['rows', 'cols'] as const)
    for (const at of [0, 1, 1023, 1024, 1025]) // 1024: where the range index begins a new part
      for (const count of [1, 3])
        it(`${axis} ${at}, ${count}`, () => {
          const wb = new Workbook(), s = wb.sheets[0].id, sheet = wb.sheets[0]
          createEngine(wb)
          const rows = axis === 'rows'
          const put = (line: number, cross: number, v: string) => cmd.setCellInput(wb, s, rows ? line : cross, rows ? cross : line, v)
          const name = (line: number, cross: number) => formatAddress({ row: rows ? line : cross, col: rows ? cross : line })
          for (let i = 0; i < count; i++) put(at + i, 0, `=SUM(${name(at, 8)}:${name(at + 4, 8)})`)
          put(at + 5, 0, `=SUM(${name(at, 8)}:${name(at + 4, 8)})`) // stays on the sheet
          const values = () => [...Array(count).keys(), 5].map((i) => sheet.getValue(rows ? at + i : 0, rows ? 0 : at + i))
          if (rows) cmd.deleteRows(wb, s, at, count)
          else cmd.deleteCols(wb, s, at, count)
          wb.undo()
          put(at, 8, '9')
          expect(values()).toEqual(Array(count + 1).fill(9))
          put(at + 4, 8, '2')
          expect(values()).toEqual(Array(count + 1).fill(11))
          wb.undo(); wb.undo(); wb.redo()
          expect(values()).toEqual(Array(count + 1).fill(9))
        })
})


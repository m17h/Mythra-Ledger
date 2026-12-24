import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
import { book, err } from './testutil'

describe('the @ operator', () => {
  it('takes the cell in the row or column of the formula', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, A4: 4, C2: '=@A1:A4', D3: '=SUM(@A1:A4*2)', C9: '=@A1:A4', B6: '=@A4:D4', F1: '=@A1:B4', E2: '=@INDEX(A1:A4,0)' })
    expect([t.get('C2'), t.get('D3'), t.get('C9'), t.get('B6'), t.get('F1'), t.get('E2')]).toEqual([2, 6, err('#VALUE!'), 0, err('#VALUE!'), 2])
  })

  it('works across sheets by row and column', () => {
    const t = book({}, ['Data'])
    t.fill('Data!B1', [[10], [20], [30]])
    t.set('C2', '=@Data!B1:B3')
    expect(t.get('C2')).toBe(20)
    // rows of the two sheets move apart
    cmd.insertRows(t.wb, t.sheet('Data'), 0, 1)
    expect(t.get('C2')).toBe(10)
  })

  it('depends on that one cell only', () => {
    // each cell of column A reads the B above it: not a circle
    const t = book({ A1: 5, B1: '=@A:A*2', A2: '=@B1:B9+B1', B2: '=@A:A*2', A3: '=B2' })
    t.set('A2', '=B1+1')
    expect([t.get('B1'), t.get('A2'), t.get('B2'), t.get('A3')]).toEqual([10, 11, 22, 22])
    t.set('A1', 6)
    expect([t.get('B1'), t.get('A2'), t.get('B2'), t.get('A3')]).toEqual([12, 13, 26, 26])
  })

  it('follows names, and inserted and deleted rows', () => {
    const t = book({ A1: 1, A2: 2, A3: 3 })
    cmd.defineName(t.wb, { name: 'Col', formula: 'Sheet1!$A$1:$A$3' })
    t.set('C2', '=@Col*10')
    t.set('D3', '=@A1:A3')
    expect([t.get('C2'), t.get('D3')]).toEqual([20, 3])
    cmd.insertRows(t.wb, t.sheetId, 1, 1)
    expect([t.get('C3'), t.get('D4')]).toEqual([20, 3])
    t.set('A3', 7)
    expect(t.get('C3')).toBe(70)
    cmd.deleteRows(t.wb, t.sheetId, 0, 1)
    expect([t.get('C2'), t.get('D3')]).toEqual([70, 3])
  })

  it('goes along with filling', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, A4: 4, C1: '=SUM(@$A$1:$A$4*2)' })
    fillDown(t.wb, t.sheetId, { start: { row: 0, col: 2 }, end: { row: 3, col: 2 } })
    expect([t.get('C1'), t.get('C2'), t.get('C4'), t.wb.getSheet(t.sheetId)!.getCell(3, 2)!.formula]).toEqual([2, 4, 8, 'SUM(@$A$1:$A$4*2)'])
    cmd.setCellInput(t.wb, t.sheetId, 1, 4, '=@A1:A4')
    fillDown(t.wb, t.sheetId, { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } })
    expect([t.get('E3'), t.wb.getSheet(t.sheetId)!.getCell(2, 4)!.formula]).toEqual([3, '@A2:A5'])
  })
})

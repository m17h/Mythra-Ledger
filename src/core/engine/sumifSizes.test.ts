import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
import { Workbook } from '../model'
import { parseRange } from '../model/address'
import { createEngine } from './index'

function book(cells: Record<string, string>, sheets = 1): { wb: Workbook; put: (at: string, v: string, sheet?: number) => void; get: (at: string, sheet?: number) => unknown; volatile: () => number } {
  const wb = new Workbook()
  createEngine(wb)
  for (let i = 1; i < sheets; i++) cmd.addSheet(wb, `S${i + 1}`)
  const at = (a: string) => parseRange(a)!.start
  const put = (a: string, v: string, sheet = 0) => { cmd.setCellInput(wb, wb.sheets[sheet].id, at(a).row, at(a).col, v) }
  for (const [a, v] of Object.entries(cells)) put(a, v)
  return { wb, put, get: (a, sheet = 0) => wb.sheets[sheet].getValue(at(a).row, at(a).col), volatile: () => (wb.engine as unknown as { volatileCells(): unknown[] }).volatileCells().length }
}

/** Excel's shorthand: =SUMIF(A2:A5,">160",B2) adds B2:B5. */
describe('SUMIF and AVERAGEIF with a third range smaller than the first', () => {
  it.each(['=SUMIF(A1:A9,"x",B1)', '=SUMIF(A1:A9,"x",B1:B2)', '=SUMIF(A:A,"x",B1)', '=AVERAGEIF(A1:A9,"x",B1)', '=SUMIF(A1:A9,"x",INDEX(B:B,1))'])('%s follows the cells it really reads', (f) => {
    const t = book({ A5: 'x', D1: f })
    t.put('B5', '7')
    expect(t.get('D1')).toBe(7)
    cmd.deleteRows(t.wb, t.wb.sheets[0].id, 2, 1)
    t.put('B4', '8')
    expect(t.get('D1')).toBe(8)
    t.wb.undo(); t.wb.undo()
    expect(t.get('D1')).toBe(7)
  })
  it('reads formulas there after they are calculated', () => {
    const t = book({ A5: 'x', D1: '=SUMIF(A1:A9,"x",B1)', B5: '=C5*2', C5: '=E5+1' })
    t.put('E5', '4')
    expect(t.get('D1')).toBe(10)
  })
  it('in many rows filled down', () => {
    const t = book({ A5: 'x', D1: '=SUMIF($A$1:$A$9,"x",$B$1)' })
    fillDown(t.wb, t.wb.sheets[0].id, parseRange('D1:D200')!)
    t.put('B5', '7')
    expect([t.get('D1'), t.get('D200')]).toEqual([7, 7])
  })
  it('that become so when a row is inserted on one of two sheets', () => {
    const t = book({ A5: 'x' }, 2)
    t.put('D1', '=SUMIF(Sheet1!A1:A5,"x",S2!B1:B5)')
    cmd.insertRows(t.wb, t.wb.sheets[0].id, 2, 1) // the x is in A6 now, S2!B1:B5 stays
    t.put('B6', '7', 1)
    expect(t.get('D1')).toBe(7)
    t.put('B6', '9', 1)
    expect(t.get('D1')).toBe(9)
  })
  it('ranges of the same size do not recalculate with every edit', () => {
    const t = book({ D1: '=SUMIF(A1:A9,"x",B1:B9)', D2: '=SUMIF(A:A,"x",B:B)', D3: '=SUMIF($A$1:A3,"x",$B$1:B3)', D4: '=SUMIF(A1:A9,"x",B1:C20)', D5: '=SUMIF(A1:A9,1)', D6: '=AVERAGEIF(S2!A1:A9,1,B1:B9)' }, 2)
    expect(t.volatile()).toBe(0)
  })
})

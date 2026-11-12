/**
 * References running to the sheet's last row / column follow inserts like the text path
 * (adjustFormulaText): a range ending at the sheet end stays anchored there, a cell pushed off the
 * end is #REF!, and undo restores the exact text (Safety-net seeds 619, 42).
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { adjustFormulaText, createEngine } from '.'
import { expectSameBehaviour } from '../__diff__/harness'

describe('ranges at the sheet end across inserts', () => {
  it('seed 619: =MAX(A2:A1048576) keeps its range after inserting rows', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 1, c: 9, v: '=MAX(A2:A1048576)' },
      { k: 'ins', s: 0, axis: 'row', at: 2, n: 2 }
    ] as never)
  })

  const cases: [string, boolean][] = [
    ['MAX(A2:A1048576)', false],
    ['SUM(A1048576)', false],
    ['SUM(A5:A1048575)', false],
    ['SUM(XFD1:XFD3)', true],
    ['SUM(B1:XFD1)', true],
    ['SUM(C1:XFC1)', true]
  ]
  for (const [f, cols] of cases) {
    it(`${f}: insert gives the text path's text, undo the original`, () => {
      const wb = new Workbook()
      const s = wb.sheets[0]
      createEngine(wb)
      cmd.setRangeInputs(wb, s.id, { row: 4, col: 0 }, [['3'], ['4']])
      cmd.setCellInput(wb, s.id, 1, 9, '=' + f)
      const change = { kind: cols ? 'insertCols' : 'insertRows', sheetId: s.id, at: 2, count: 2 } as const
      if (cols) cmd.insertCols(wb, s.id, 2, 2)
      else cmd.insertRows(wb, s.id, 2, 2)
      const at = cols ? s.getCell(1, 11) : s.getCell(1, 9)
      expect(at?.formula).toBe(adjustFormulaText(f, s.id, change as never, wb))
      wb.undo()
      expect(s.getCell(1, 9)?.formula).toBe(f)
      wb.redo()
      expect((cols ? s.getCell(1, 11) : s.getCell(1, 9))?.formula).toBe(adjustFormulaText(f, s.id, change as never, wb))
    })
  }
})

describe('a range written end-first keeps its text', () => {
  it('seed 221: VLOOKUP(1,G1:F16,2,TRUE) comes back exactly after insert + undo', () => {
    expectSameBehaviour([
      { k: 'set', s: 0, r: 13, c: 5, v: '=VLOOKUP(1,G1:F16,2,TRUE)' },
      { k: 'ins', s: 0, axis: 'col', at: 1, n: 1 },
      { k: 'undo' }
    ] as never)
  })
  it('reversed ranges evaluate like the normalised ones and survive row edits', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    createEngine(wb)
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['1', '2'], ['3', '4']])
    cmd.setCellInput(wb, s.id, 5, 5, '=SUM(B2:A1)')
    expect(s.getValue(5, 5)).toBe(10)
    cmd.insertRows(wb, s.id, 1, 1)
    expect(s.getValue(6, 5)).toBe(10)
    wb.undo()
    expect(s.getCell(5, 5)?.formula).toBe('SUM(B2:A1)')
    cmd.setCellInput(wb, s.id, 0, 0, '10')
    expect(s.getValue(5, 5)).toBe(19)
  })
})

/** Safety-net seed 100: a 3D reference does not follow a band edit on one sheet of its span. */
describe('3D references across a one-sheet band edit', () => {
  it('seed 100: SUM(Sheet1:Sheet2!A1:C5) keeps its cells when columns are inserted on Sheet1', () => {
    expectSameBehaviour([
      { k: 'addSheet', name: 'Sheet2' },
      { k: 'set', s: 0, r: 1, c: 0, v: '9' },
      { k: 'set', s: 0, r: 8, c: 5, v: '=SUM(Sheet1:Sheet2!A1:C5)' },
      { k: 'ins', s: 0, axis: 'col', at: 0, n: 3 },
      { k: 'set', s: 0, r: 0, c: 0, v: '5' },
      { k: 'set', s: 0, r: 2, c: 3, v: '7' },
      { k: 'set', s: 1, r: 4, c: 2, v: '2' },
      { k: 'undo' },
      { k: 'undo' },
      { k: 'undo' },
      { k: 'undo' },
      { k: 'set', s: 0, r: 2, c: 2, v: '4' },
      { k: 'del', s: 0, axis: 'row', at: 0, n: 1 },
      { k: 'set', s: 0, r: 0, c: 1, v: '1' }
    ] as never)
  })

  it('the fixed cells stay precedents after the edit', () => {
    const wb = new Workbook()
    createEngine(wb)
    cmd.addSheet(wb, 'Sheet2')
    const [s1, s2] = wb.sheets
    cmd.setCellInput(wb, s1.id, 1, 0, '9')
    cmd.setCellInput(wb, s1.id, 8, 5, '=SUM(Sheet1:Sheet2!A1:C5)')
    expect(s1.getValue(8, 5)).toBe(9)
    cmd.insertCols(wb, s1.id, 0, 3)
    expect(s1.getCell(8, 8)?.formula).toBe('SUM(Sheet1:Sheet2!A1:C5)')
    expect(s1.getValue(8, 8)).toBe(0)
    cmd.setCellInput(wb, s1.id, 0, 0, '5')
    expect(s1.getValue(8, 8)).toBe(5)
    cmd.setCellInput(wb, s1.id, 0, 3, '100') // D1: outside A1:C5 now
    expect(s1.getValue(8, 8)).toBe(5)
    cmd.setCellInput(wb, s2.id, 4, 2, '2')
    expect(s1.getValue(8, 8)).toBe(7)
    wb.undo()
    wb.undo()
    wb.undo()
    wb.undo()
    expect(s1.getValue(8, 5)).toBe(9)
  })
})

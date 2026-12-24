import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { Workbook } from '../model'
import { parseRange } from '../model/address'
import { createEngine } from './index'

/**
 * Edits after which formulas kept an old value, lost theirs, or lost a reference. Found by the long
 * differential tier (seeds in brackets). Every case also has to agree with a full recalculation.
 */
const R = (a: string) => parseRange(a)!
function book(cells: Record<string, string> = {}) {
  const wb = new Workbook(), sheet = wb.sheets[0], id = sheet.id
  createEngine(wb)
  const set = (a: string, v: string) => cmd.setCellInput(wb, id, R(a).start.row, R(a).start.col, v)
  for (const [a, v] of Object.entries(cells)) set(a, v)
  const get = (a: string) => { const v = sheet.getValue(R(a).start.row, R(a).start.col); return v && typeof v === 'object' ? (v as { code?: string }).code : v }
  const formula = (a: string) => sheet.getCell(R(a).start.row, R(a).start.col)?.formula
  const expectValues = (want: Record<string, unknown>) => {
    const now = () => Object.fromEntries(Object.keys(want).map((a) => [a, get(a)]))
    expect(now()).toEqual(want)
    wb.engine!.rebuild!()
    expect(now()).toEqual(want)
  }
  return { wb, id, set, formula, expectValues }
}

describe('ranges over all rows or columns of the sheet', () => {
  for (const f of ['A1:A1048576', 'A$1:A$1048576', 'A1:B1048576'])
    it(`${f} loses a row, not its reference, when the first row goes (101283)`, () => {
      const b = book({ J9: `=MAX(${f})`, A3: '7' })
      cmd.deleteRows(b.wb, b.id, 0, 1)
      expect(b.formula('J8')).toBe(`MAX(${f.replace('1048576', '1048575')})`)
      b.set('A5', '9')
      b.expectValues({ J8: 9 })
      b.wb.undo(); b.wb.undo()
      expect(b.formula('J9')).toBe(`MAX(${f})`)
      b.set('A1', '11')
      b.expectValues({ J9: 11 })
    })
  it('so do rows over all columns, and the last line', () => {
    const b = book({ J4: '=MAX(A1:XFD1)', K9: '=MAX(A1:A1048576)', C1: '5' })
    cmd.deleteCols(b.wb, b.id, 0, 1)
    expect(b.formula('I4')).toBe('MAX(A1:XFC1)')
    b.expectValues({ I4: 5 })
    const c = book({ K9: '=MAX(A1:A1048576)' })
    cmd.deleteRows(c.wb, c.id, 1048575, 1)
    expect(c.formula('K9')).toBe('MAX(A1:A1048575)')
  })
})

describe('cells cut onto cells with the same formula (103152)', () => {
  it('have their values', () => {
    const b = book({ A1: '5', D2: '=$A$1+1', E2: '=$A$1+1', D3: '=COLUMN()', E3: '=COLUMN()' })
    cmd.moveRange(b.wb, b.id, R('D2:E3'), b.id, R('E2').start)
    b.expectValues({ D2: null, E2: 6, F2: 6, E3: 5, F3: 6 })
    b.wb.undo()
    b.expectValues({ D2: 6, E2: 6, F2: null, D3: 4, E3: 5 })
  })
  it('also when cells are inserted or deleted before them', () => {
    const b = book({ A1: '5', C2: '=$A$1*2', C3: '=$A$1*2', C4: '=$A$1*2' })
    cmd.insertCells(b.wb, b.id, R('C2'), 'down')
    b.expectValues({ C2: null, C3: 10, C4: 10, C5: 10 })
    cmd.deleteCells(b.wb, b.id, R('C2'), 'up')
    b.expectValues({ C2: 10, C3: 10, C4: 10, C5: null })
  })
})

describe('readers of spilled cells', () => {
  for (const look of [{ fill: { color: '#C6EFCE' } }, { font: { bold: true } }])
    it(`keep their value when the row gets ${Object.keys(look)[0]} and a volatile formula reads them (104026)`, () => {
      const b = book({ D11: '=SEQUENCE(1,3)', F3: '=$E$11', G6: '=OFFSET(F3,0,0)', G7: '=SUM(E11:F11)', G8: '=INDIRECT("G7")' })
      cmd.formatRange(b.wb, b.id, R('A11:XFD11'), look)
      b.expectValues({ F3: 2, G6: 2, G7: 5, G8: 5 })
      cmd.clearRange(b.wb, b.id, R('E11:F11'), 'formats')
      b.expectValues({ F3: 2, G6: 2, G7: 5, G8: 5 })
    })
  it('follow when the name behind the spill loses its cells (101233)', () => {
    const b = book({ G7: '3', G8: '10', C2: '=$E$3' })
    cmd.defineName(b.wb, { name: 'Rate', formula: 'Sheet1!$G$7:$H$8' })
    b.set('E2', '=Rate')
    b.expectValues({ E2: 3, E3: 10, C2: 10 })
    cmd.deleteCols(b.wb, b.id, 6, 3)
    b.expectValues({ E2: '#REF!', E3: null, C2: 0 })
    b.wb.undo()
    b.expectValues({ E2: 3, E3: 10, C2: 10 })
  })
  it('follow when a cut of the formula behind it is undone (105015)', () => {
    const b = book({ H3: '=IF(B11>3,1,2)' })
    cmd.defineName(b.wb, { name: 'Gone', formula: "'Nowhere'!$A$1:$B$4" })
    b.set('B3', '=UNIQUE(I7:J11)<Gone')
    cmd.moveRange(b.wb, b.id, R('B3:B4'), b.id, R('A11').start)
    b.expectValues({ B11: '#REF!', H3: '#REF!' })
    b.wb.undo()
    b.expectValues({ B11: null, H3: 2 })
  })
})

describe('lines deleted before two spills that meet, with a circular formula on the sheet (209231)', () => {
  it('the one that is blocked leaves no cells behind', () => {
    const b = book({ C1: '=A1+C1', H13: '=TRANSPOSE(D5:E7)', E14: '=TRANSPOSE($C:$C)', C13: '3' })
    cmd.deleteRows(b.wb, b.id, 6, 3)
    b.expectValues({ E11: '#SPILL!', F11: null, G11: null, H11: 0, I11: 0, J11: null, N11: null })
  })
})

describe('a name without a sheet, $F$5 (200576)', () => {
  it('reads what is there after lines are inserted or deleted on another sheet that uses it', () => {
    const wb = new Workbook()
    createEngine(wb)
    const id = cmd.addSheet(wb, 'Other').id, sheet = wb.getSheet(id)!
    const set = (a: string, v: string) => cmd.setCellInput(wb, id, R(a).start.row, R(a).start.col, v)
    const expectValues = (at: string, want: unknown[]) => {
      const now = () => want.map((_, i) => sheet.getValue(R(at).start.row + i, 0))
      expect(now()).toEqual(want)
      wb.engine!.rebuild!()
      expect(now()).toEqual(want)
    }
    for (const [a, v] of Object.entries({ C5: '7', F5: '1', F8: '4' })) set(a, v)
    cmd.defineName(wb, { name: 'One', formula: '$F$5' })
    cmd.defineName(wb, { name: 'Two', formula: 'One*2' })
    for (const [a, f] of [['A11', '=One+1'], ['A12', '=Two'], ['A13', '=SUM(One,1)']] as const) set(a, f)
    expectValues('A11', [2, 2, 2])
    cmd.insertCols(wb, id, 1, 3)
    expectValues('A11', [8, 14, 8])
    wb.undo()
    expectValues('A11', [2, 2, 2])
    cmd.deleteRows(wb, id, 0, 3)
    expectValues('A8', [5, 8, 5])
    wb.undo()
    expectValues('A11', [2, 2, 2])
  })
})

describe('references to deleted lines come back with undo (308186)', () => {
  const setup = () => {
    const wb = new Workbook(), main = wb.sheets[0]
    createEngine(wb)
    const data = cmd.addSheet(wb, 'Data')
    const set = (id: string, a: string, v: string) => cmd.setCellInput(wb, id, R(a).start.row, R(a).start.col, v)
    set(data.id, 'F3', '5')
    set(data.id, 'G3', '7')
    const texts = ["SUM(Data!F$3:G3)", 'Data!F3', "INDIRECT(\"Data!F3\")+Data!$F$3"]
    texts.forEach((f, i) => set(main.id, `C${i + 1}`, '=' + f))
    const now = () => texts.map((_, i) => { const c = wb.getSheet(main.id)!.getCell(i, 2); return [c?.formula, c?.value] })
    const before = texts.map((f, i) => [f, [12, 5, 10][i]])
    expect(now()).toEqual(before)
    return { wb, main, data, now, before }
  }
  for (const lines of ['columns', 'rows'] as const) {
    it(`on a sheet that was deleted before the ${lines}`, () => {
      const { wb, main, data, now, before } = setup()
      cmd.deleteSheet(wb, main.id)
      if (lines === 'columns') cmd.deleteCols(wb, data.id, 5, 1)
      else cmd.deleteRows(wb, data.id, 2, 1)
      wb.undo()
      wb.undo()
      expect(now()).toEqual(before)
      wb.engine!.rebuild!()
      expect(now()).toEqual(before)
    })
    it(`in cells that were cleared before the ${lines}`, () => {
      const { wb, main, data, now, before } = setup()
      cmd.clearRange(wb, main.id, R('C1:C3'), 'all')
      if (lines === 'columns') cmd.deleteCols(wb, data.id, 5, 1)
      else cmd.deleteRows(wb, data.id, 2, 1)
      wb.undo()
      wb.undo()
      expect(now()).toEqual(before)
      wb.redo()
      wb.redo()
      wb.undo()
      wb.undo()
      expect(now()).toEqual(before)
    })
  }
})

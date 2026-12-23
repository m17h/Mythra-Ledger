import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { book, type TestBook } from '../engine/testutil'
import { parseAddress, parseRange, type RangeAddress } from '../model/address'

const R = (a: string): RangeAddress => parseRange(a)!
const A = (a: string) => parseAddress(a)!
const at = (a: string, value: number | string) => ({ ...A(a), value })

/** The workbook of scripts/excel/make-whatif.ps1, whose numbers Excel gave. */
function profit(): TestBook & { id: string } {
  const b = book({ A1: 'Units', B1: 100, A2: 'Price', B2: 5, A3: 'Cost', B3: 300, A4: 'Profit', B4: '=B1*B2-B3' })
  cmd.defineName(b.wb, { name: 'Profit', formula: 'Sheet1!$B$4' })
  const id = b.sheetId
  cmd.addScenario(b.wb, id, { name: 'Best case', cells: [at('B1', 150), at('B2', 6)], comment: 'Made by the fixture' })
  cmd.addScenario(b.wb, id, { name: 'Worst case', cells: [at('B1', 60), at('B2', 4.5)], comment: 'Second one', locked: false, hidden: true })
  cmd.addScenario(b.wb, id, { name: 'Costs', cells: [at('B3', 250)] })
  return { ...b, id }
}
const names = (b: { wb: TestBook['wb']; id: string }) => (b.wb.getSheet(b.id)!.props.scenarios ?? []).map((s) => s.name)

describe('scenarios', () => {
  it('add, edit, show, delete, each one undo step', () => {
    const b = profit()
    cmd.showScenario(b.wb, b.id, 'best CASE')
    expect(b.get('B4')).toBe(600)
    b.wb.undo()
    expect(b.get('B4')).toBe(200)
    cmd.editScenario(b.wb, b.id, 'Costs', { name: 'Cheap', cells: [at('B3', 1)] })
    cmd.showScenario(b.wb, b.id, 'Cheap')
    expect(b.get('B4')).toBe(499)
    cmd.deleteScenario(b.wb, b.id, 'Worst case')
    expect(names(b)).toEqual(['Best case', 'Cheap'])
    b.wb.undo(); b.wb.undo(); b.wb.undo()
    expect(names(b)).toEqual(['Best case', 'Worst case', 'Costs'])
    b.wb.redo()
    expect(names(b)).toEqual(['Best case', 'Worst case', 'Cheap'])
  })

  it('refuses what cannot be', () => {
    const b = profit()
    expect(() => cmd.addScenario(b.wb, b.id, { name: ' COSTS ', cells: [at('B1', 1)] })).toThrow('already used')
    expect(() => cmd.addScenario(b.wb, b.id, { name: '', cells: [at('B1', 1)] })).toThrow('Type a name')
    expect(() => cmd.addScenario(b.wb, b.id, { name: 'x', cells: [] })).toThrow('at least one')
    expect(() => cmd.changingCells([R('A1:A33')])).toThrow('at most 32')
    expect(() => cmd.showScenario(b.wb, b.id, 'none')).toThrow('no scenario')
    b.wb.setSheetProp(b.id, 'protection', { enabled: true })
    expect(() => cmd.deleteScenario(b.wb, b.id, 'Costs')).toThrow('protected')
    expect(() => cmd.showScenario(b.wb, b.id, 'Costs')).toThrow('locked')
    cmd.deleteScenario(b.wb, b.id, 'Worst case') // not locked
    expect(names(b)).toEqual(['Best case', 'Costs'])
  })

  it('typed values are read like in a cell; a formula becomes its result', () => {
    const b = profit()
    expect(cmd.scenarioValue(b.wb, b.id, '12%')).toBe(0.12)
    expect(cmd.scenarioValue(b.wb, b.id, '=B1*2')).toBe(200)
    expect(cmd.scenarioValue(b.wb, b.id, 'text')).toBe('text')
  })

  it('follows edits of the sheet', () => {
    const b = profit()
    const cells = (i: number) => cmd.cellsText(b.wb.getSheet(b.id)!.props.scenarios![i].cells)
    cmd.insertRows(b.wb, b.id, 1, 2)
    expect([cells(0), cells(2)]).toEqual(['B1,B4', 'B5'])
    cmd.moveRange(b.wb, b.id, R('B4'), b.id, A('E9'))
    expect(cells(0)).toBe('B1,E9')
    cmd.deleteCols(b.wb, b.id, 1, 1)
    expect(names(b)).toEqual(['Best case', 'Worst case'])
    expect(cells(0)).toBe('D9')
    b.wb.undo(); b.wb.undo(); b.wb.undo()
    expect([cells(0), cells(2)]).toEqual(['B1:B2', 'B3'])
    const copy = cmd.duplicateSheet(b.wb, b.id)
    expect(copy.props.scenarios).toEqual(b.wb.getSheet(b.id)!.props.scenarios)
  })

  it('merges those of another sheet', () => {
    const b = profit()
    const other = cmd.addSheet(b.wb, 'Other').id
    cmd.addScenario(b.wb, other, { name: 'Costs', cells: [at('B3', 5)] })
    expect(cmd.mergeScenarios(b.wb, other, b.id)).toBe(3)
    expect(names({ wb: b.wb, id: other })).toEqual(['Costs', 'Best case', 'Worst case', 'Costs (2)'])
    expect(cmd.mergeScenarios(b.wb, b.id, other)).toBe(2)
    expect(() => cmd.mergeScenarios(b.wb, b.id, b.id)).toThrow('another sheet')
  })

  it("the summary has the layout and numbers of Excel's, and changes nothing", () => {
    const b = profit()
    const id = cmd.scenarioSummary(b.wb, b.id, [R('B4')])
    const s = b.wb.getSheet(id)!
    expect(s.name).toBe('Scenario Summary')
    const v = (r: string) => { const x = R(r); return Array.from({ length: x.end.row - x.start.row + 1 }, (_, i) => Array.from({ length: x.end.col - x.start.col + 1 }, (_, j) => s.getValue(x.start.row + i, x.start.col + j))) }
    expect(v('B2:G4')).toEqual([['Scenario Summary', null, null, null, null, null], [null, null, 'Current Values:', 'Best case', 'Worst case', 'Costs'], [null, null, null, 'Made by the fixture', 'Second one', '']])
    expect(v('B5:G10')).toEqual([
      ['Changing Cells:', null, null, null, null, null], [null, '$B$1', 100, 150, 60, 100], [null, '$B$2', 5, 6, 4.5, 5], [null, '$B$3', 300, 300, 300, 250],
      ['Result Cells:', null, null, null, null, null], [null, 'Profit', 200, 600, -30, 250]])
    expect(s.getValue(12, 1)).toBe('scenario are highlighted in gray.')
    expect(s.hiddenRows.has(3)).toBe(true)
    expect(s.props.rowGroups.map((g) => [g.start, g.end, !!g.collapsed])).toEqual([[3, 3, true], [5, 7, false], [9, 9, false]])
    expect(s.props.colGroups.map((g) => [g.start, g.end])).toEqual([[3, 6]])
    expect(b.get('Sheet1!B1')).toBe(100)
    b.wb.undo()
    expect(b.wb.sheets.length).toBe(1)
    b.wb.redo()
    expect(cmd.scenarioSummary(b.wb, b.id, [])).toBeTruthy()
    expect(b.wb.sheets.map((x) => x.name)).toContain('Scenario Summary 2')
  })

  it('the PivotTable report has every combination, as in Excel', () => {
    const b = profit()
    const { sheetId, pivot } = cmd.scenarioPivot(b.wb, b.id, [R('B4')])
    const data = b.wb.getSheet(pivot.source.sheetId)!
    expect([0, 1, 2].map((r) => [0, 1, 2].map((c) => data.getValue(r, c)))).toEqual([['$B$1:$B$2', '$B$3', 'Profit'], ['Best case', 'Costs', 650], ['Worst case', 'Costs', 20]])
    const out = b.wb.getSheet(sheetId)!
    const text = [...out.cells.values()].map((c) => c.value)
    expect(text).toEqual(expect.arrayContaining(['Best case', 650, 'Worst case', 20]))
    b.wb.undo()
    expect(b.wb.sheets.length).toBe(1)
  })
})

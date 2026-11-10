/** Cross-cutting recalculation scenarios (graph + spills + names + structure). */
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { book, err } from './testutil'

describe('recalculation scenarios', () => {
  it('whole-column aggregates see spilled values, including on first spill', () => {
    const t = book({ A1: '=SUM(B:B)', C1: 3 })
    t.set('B5', '=SEQUENCE(C1)')
    expect(t.get('A1')).toBe(6)
    t.set('C1', 4)
    expect(t.get('A1')).toBe(10)
  })

  it('cross-sheet dependents of a growing spill are updated', () => {
    const t = book({ 'Data!A1': '=SEQUENCE(Data!B1)', 'Data!B1': 2, A1: '=Data!A4' }, ['Data'])
    expect(t.get('A1')).toBe(0)
    t.set('Data!B1', 5)
    expect(t.get('A1')).toBe(4)
  })

  it('OFFSET dynamic ranges follow appended data', () => {
    const t = book({ A1: 1, A2: 2, B1: '=SUM(OFFSET(A1,0,0,COUNT(A:A),1))' })
    expect(t.get('B1')).toBe(3)
    t.set('A3', 10)
    expect(t.get('B1')).toBe(13)
  })

  it('INDIRECT into another sheet updates when the target changes', () => {
    const t = book({ 'Other!C3': 5, A1: '=INDIRECT("Other!C3")*2' }, ['Other'])
    expect(t.get('A1')).toBe(10)
    t.set('Other!C3', 7)
    expect(t.get('A1')).toBe(14)
  })

  it('named ranges recalc on data changes and on redefinition (with undo)', () => {
    const t = book({ A1: 1, A2: 2, B1: 10, C1: '=SUM(Data)' })
    t.wb.setNames([{ name: 'Data', formula: 'Sheet1!$A$1:$A$2' }])
    expect(t.get('C1')).toBe(3)
    t.set('A2', 5)
    expect(t.get('C1')).toBe(6)
    t.wb.setNames([{ name: 'Data', formula: 'Sheet1!$B$1' }])
    expect(t.get('C1')).toBe(10)
    t.wb.undo()
    expect(t.get('C1')).toBe(6)
  })

  it('second spill into an occupied spill area is blocked', () => {
    const t = book({ A1: '=SEQUENCE(3)' })
    t.set('B2', '=SEQUENCE(1,2)') // fine: B2:C2
    expect(t.get('C2')).toBe(2)
    t.set('A3', null)
    t.set('B1', '=SEQUENCE(3)') // B1:B3 overlaps the formula in B2
    expect(t.get('B1')).toEqual(err('#SPILL!'))
    t.set('B2', null)
    expect(t.range('B1:B3')).toEqual([[1], [2], [3]])
  })

  it('circular references across sheets are detected', () => {
    const t = book({ A1: '=Two!A1+1', 'Two!A1': '=Sheet1!A1*2' }, ['Two'])
    expect(t.get('A1')).toBe(0)
    expect(t.eng.getCircularReferences()).toHaveLength(2)
  })

  it('deleting a 3D endpoint sheet shrinks the reference', () => {
    const t = book({ 'Jan!A1': 1, 'Feb!A1': 2, 'Mar!A1': 3, A1: '=SUM(Jan:Mar!A1)' }, ['Jan', 'Feb', 'Mar'])
    cmd.deleteSheet(t.wb, t.sheet('Mar'))
    expect(t.wb.sheets[0].getCell(0, 0)!.formula).toBe('SUM(Jan:Feb!A1)')
    expect(t.get('A1')).toBe(3)
  })

  it('inserting rows inside a referenced range keeps sums and spills right', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', C1: '=SEQUENCE(2)', D1: '=C1#*10' })
    cmd.insertRows(t.wb, t.sheetId, 1, 1)
    t.set('A2', 100)
    expect(t.get('B1')).toBe(106)
    expect(t.range('D1:D2')).toEqual([[10], [20]])
    cmd.deleteRows(t.wb, t.sheetId, 1, 1) // remove the inserted row again
    expect(t.wb.sheets[0].getCell(0, 1)!.formula).toBe('SUM(A1:A3)')
    expect(t.get('B1')).toBe(6)
  })

  it('paste translates formulas and recalculates', () => {
    const t = book({ A1: 1, A2: 2, B1: '=A1*10' })
    const clip = cmd.snapshotRange(t.wb, t.sheetId, { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } })
    cmd.pasteRange(t.wb, t.sheetId, { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }, clip)
    expect(t.wb.sheets[0].getCell(1, 1)!.formula).toBe('A2*10')
    expect(t.get('B2')).toBe(20)
  })

  it('sorting a range with formulas keeps results consistent', () => {
    const t = book()
    t.fill('A1', [[3], [1], [2]])
    t.set('B1', '=A1*2')
    t.set('B2', '=A2*2')
    t.set('B3', '=A3*2')
    cmd.sortRange(t.wb, t.sheetId, { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }, [{ col: 0 }])
    expect(t.range('A1:B3')).toEqual([[1, 2], [2, 4], [3, 6]])
  })

  it('switching calc mode back to automatic recalculates everything', () => {
    const t = book({ A1: 1, B1: '=A1+1' })
    t.wb.setWorkbookProps({ ...t.wb.props, calcMode: 'manual' })
    t.set('A1', 9)
    expect(t.get('B1')).toBe(2)
    t.wb.setWorkbookProps({ ...t.wb.props, calcMode: 'automatic' })
    expect(t.get('B1')).toBe(10)
  })

  it('clearing a range removes values and recalculates dependents', () => {
    const t = book({ A1: 1, A2: 2, B1: '=SUM(A1:A2)' })
    cmd.clearRange(t.wb, t.sheetId, { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } })
    expect(t.get('B1')).toBe(0)
  })
})

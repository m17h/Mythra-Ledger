import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { registerActions, guessSumRange } from './actions'
import { run } from './registry'
import { beginEdit, commitEdit, pointMove, pointAt, autoCloseParens, canPoint } from '../editing/session'
import { moveActive, selectCell, selectRange, selectAll } from './nav'

registerActions()

function fresh(): Workbook {
  const wb = new Workbook()
  useDoc.getState().setWorkbook(wb)
  useUi.setState({ editing: null, dialog: null, clip: null })
  return wb
}

describe('UI commands (headless)', () => {
  let wb: Workbook
  beforeEach(() => {
    wb = fresh()
  })

  it('toggles bold on the selection as one undo step', () => {
    selectRange(parseRange('A1:B2')!)
    run('format.bold')
    const s = wb.sheets[0]
    expect(wb.styles.get(s.getCell(1, 1)!.styleId).font?.bold).toBe(true)
    run('format.bold')
    expect(wb.styles.get(s.styleIdAt(1, 1)).font?.bold).toBeUndefined()
    run('edit.undo')
    expect(wb.styles.get(s.styleIdAt(1, 1)).font?.bold).toBe(true)
  })

  it('edits a cell through the session and moves down', async () => {
    selectCell({ row: 0, col: 0 })
    beginEdit({ text: '42', mode: 'enter' })
    expect(useUi.getState().editing?.text).toBe('42')
    await commitEdit('down')
    expect(wb.sheets[0].getValue(0, 0)).toBe(42)
    expect(useDoc.getState().selection.active).toEqual({ row: 1, col: 0 })
    expect(useUi.getState().editing).toBeNull()
  })

  it('supports point mode with arrows and clicks', async () => {
    selectCell({ row: 2, col: 2 })
    beginEdit({ text: '=', mode: 'enter' })
    expect(canPoint()).toBe(true)
    pointMove(-1, 0, false)
    expect(useUi.getState().editing?.text).toBe('=C2')
    pointMove(-1, 0, true)
    expect(useUi.getState().editing?.text).toBe('=C1:C2')
    const e = useUi.getState().editing!
    useUi.getState().patchEditing({ text: e.text + '+', selStart: e.text.length + 1, selEnd: e.text.length + 1, point: null })
    pointAt({ row: 0, col: 0 }, false)
    expect(useUi.getState().editing?.text).toBe('=C1:C2+A1')
    await commitEdit(null)
    expect(wb.sheets[0].getCell(2, 2)?.formula).toBe('C1:C2+A1')
  })

  it('auto-closes parentheses', () => {
    expect(autoCloseParens('=SUM(A1,MAX(B1')).toBe('=SUM(A1,MAX(B1))')
    expect(autoCloseParens('="(" & A1')).toBe('="(" & A1')
  })

  it('fills the selection with Ctrl+Enter', async () => {
    selectRange(parseRange('A1:B3')!)
    beginEdit({ text: 'x', mode: 'enter' })
    await commitEdit(null, { fill: true })
    expect(wb.sheets[0].getValue(2, 1)).toBe('x')
  })

  it('guesses AutoSum ranges', () => {
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1], [2], [3]])
    expect(guessSumRange(s, { row: 3, col: 0 })).toEqual(parseRange('A1:A3'))
    cmd.setRangeInputs(wb, s.id, { row: 5, col: 0 }, [[1, 2, 3]])
    expect(guessSumRange(s, { row: 5, col: 3 })).toEqual(parseRange('A6:C6'))
    // multi-cell autosum writes totals below
    selectRange(parseRange('A1:A3')!)
    run('formulas.autosum', 'SUM')
    expect(s.getCell(3, 0)?.formula).toBe('SUM(A1:A3)')
  })

  it('inserts and deletes rows for the selection', () => {
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a'], ['b']])
    selectCell({ row: 1, col: 0 })
    run('insert.rowsAbove')
    expect(s.getValue(2, 0)).toBe('b')
    run('delete.rows')
    expect(s.getValue(1, 0)).toBe('b')
  })

  it('sorts the current region with header detection and toggles filters', () => {
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Name', 'Qty'], ['b', 2], ['a', 3], ['c', 1]])
    selectCell({ row: 2, col: 1 })
    run('data.sortDesc')
    expect([1, 2, 3].map((r) => s.getValue(r, 1))).toEqual([3, 2, 1])
    expect(s.getValue(0, 0)).toBe('Name')
    run('data.filter')
    expect(s.props.autoFilter?.range).toEqual(parseRange('A1:B4'))
    run('data.filter')
    expect(s.props.autoFilter).toBeUndefined()
  })

  it('navigates with ctrl+arrows and select all', () => {
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2, 3]])
    selectCell({ row: 0, col: 0 })
    moveActive(0, 1, { jump: true })
    expect(useDoc.getState().selection.active).toEqual({ row: 0, col: 2 })
    moveActive(0, -1, { jump: true, extend: true })
    expect(useDoc.getState().selection.ranges[0]).toEqual(parseRange('A1:C1'))
    selectCell({ row: 0, col: 1 })
    selectAll()
    expect(useDoc.getState().selection.ranges[0]).toEqual(parseRange('A1:C1'))
    selectAll()
    expect(useDoc.getState().selection.ranges[0].end.row).toBe(1_048_575)
  })

  it('remembers selection per sheet', () => {
    selectCell({ row: 5, col: 5 })
    const first = useDoc.getState().activeSheetId
    run('insert.sheet')
    expect(useDoc.getState().activeSheetId).not.toBe(first)
    expect(useDoc.getState().selection.active).toEqual({ row: 0, col: 0 })
    useDoc.getState().setActiveSheet(first)
    expect(useDoc.getState().selection.active).toEqual({ row: 5, col: 5 })
  })

  it('applies number format helpers', () => {
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, '3.14')
    selectCell({ row: 0, col: 0 })
    run('format.incDecimal')
    expect(wb.styles.get(s.styleIdAt(0, 0)).numberFormat).toBe('0.000')
    run('format.percent')
    expect(wb.styles.get(s.styleIdAt(0, 0)).numberFormat).toBe('0%')
  })
})
